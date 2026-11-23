---
title: Excel Formulas in the Browser with WebAssembly
description: 'Run the Formulon engine as WebAssembly in browsers, workers, and Node with @libraz/formulon: entry points, threads, memory limits, and bundler setup.'
---

# Excel Formulas in the Browser with WebAssembly

`@libraz/formulon` runs the engine as WebAssembly in browsers, workers, and Node.

## Install and first call

```sh
yarn add @libraz/formulon@{{ DOCS_VERSION }}
```

```js run
import createFormulon from '@libraz/formulon'

const formulon = await createFormulon()
console.log(formulon.evaluateFormula('=SUM(1,2,3)')) // 6
```

`evaluateFormula` returns a plain JavaScript value (`null`, a number, a boolean, a string, an `ExcelError`, or a 2-D array); `evaluateTypedFormula` returns the tagged `Value` instead.

The package is ESM-only and needs Node 22 or newer outside the browser. `createFormulon()` is async and loads `formulon.wasm`; call it once per worker or process and keep the returned `Formulon` object, which is frozen and holds `Workbook`, `evaluateFormula`, the function-catalog and locale helpers, and the value tables. The result has no teardown: its memory and workers are released with the JS realm, so dispose workbooks individually.

## Choose an entry point

The package ships two entry points with the same API. `@libraz/formulon` is the default single-threaded build. It uses ordinary memory and loads in a browser without cross-origin isolation. `@libraz/formulon/threads` is the optional pthread build for parallel recalculation; it loads `formulon_threads.wasm`, starts a worker pool, and in a browser needs `SharedArrayBuffer`, which requires [cross-origin isolation](#cross-origin-isolation). The default `formulon-cell` loader uses the serial entry.

```js run [JavaScript]
import createFormulon from '@libraz/formulon/threads'

const threaded = await createFormulon()
console.log(threaded.evaluateFormula('=SUM(1,2,3)')) // 6
```

::: warning Hosting matters
Browser success depends on server headers, worker format, and bundler behavior. Verify the deployed environment, not only local development.
:::

::: info Glossary: pthread workers
Only the `@libraz/formulon/threads` entry is built with `-pthread`. Its recalc scheduler spawns Web Workers via Emscripten, and each worker uses `SharedArrayBuffer` to share the WASM heap. The default `@libraz/formulon` entry is single-threaded.
:::

<DiagramFlow
  :steps="[
    { label: 'Page load', note: 'Isolation headers come from this response' },
    { label: 'Choose an entry', note: '@libraz/formulon or its /threads entry' },
    { label: 'Create the module', note: 'Default: serial. /threads: worker pool' },
    { label: 'Workbook.load()', note: 'Bytes in; call dispose() when done' }
  ]"
  label="Browser startup: the page load supplies the headers, you choose the default or threads entry, the module starts serially or with a worker pool, and Workbook.load() takes the workbook bytes"
  caption="Only the /threads entry needs cross-origin isolation; the default entry runs without cross-origin isolation."
/>

## Cross-origin isolation {#cross-origin-isolation}

Browsers expose `SharedArrayBuffer` only to a cross-origin isolated page, which is a page whose response carries both of these headers:

```http
Cross-Origin-Opener-Policy: same-origin
Cross-Origin-Embedder-Policy: require-corp
```

Two things need the isolation: the `@libraz/formulon/threads` entry, whose pthread pool shares the WASM heap through `SharedArrayBuffer`, and any other pthread-backed integration. The default `@libraz/formulon` entry, Node, and Python do not.

Without the headers, the `/threads` factory cannot create its pool and its promise rejects. The raw WASM loader has no fallback, so code that calls a pthread-backed factory directly must handle the rejection.

`formulon-cell` can opt into a stub engine with `Workbook.createDefault({ engine: 'stub' })` for tests and demos; that behavior belongs to `formulon-cell`, see [formulon-cell](/cell/) for its setup.

Every sub-resource the page loads must also be allowed under `require-corp` (same origin, or served with a `Cross-Origin-Resource-Policy` header). Check `crossOriginIsolated` in the page console to confirm the headers took effect.

## Parallel recalculation

`Workbook.recalc()` is the serial, caller-thread API. `Workbook.recalcParallel(threadCount)` is synchronous and returns a `ParallelRecalcStats`; it throws `FormulonError` on failure. On the default entry it evaluates serially and reports `workerThreadsStarted === 0`; on `@libraz/formulon/threads` it starts up to `threadCount` workers (`0` for automatic detection, at most 8) and returns after they have joined. [WASM API](/api/wasm#method-notes) lists the accepted values.

```js run [JavaScript]
import createFormulon from '@libraz/formulon'

const formulon = await createFormulon()
using wb = formulon.Workbook.createDefault()
const ws = wb.sheet(0)
ws.setValues('A1', [[1], [2], [3]])
ws.setFormula('B1', '=SUM(A1:A3)')
ws.setFormula('B2', '=B1*2')
const stats = wb.recalcParallel(0) // the default entry evaluates serially
console.log(stats.workerThreadsStarted, stats.cellsEvaluated) // 0 2
```

In a browser the threads entry needs ES module workers and [cross-origin isolation](#cross-origin-isolation). The scheduler may use fewer workers than requested; `workerThreadsStarted` and `workerThreadsUsed` report how many it started and used.

## Keep bytes explicit

Pass workbook bytes in and receive workbook bytes out. That keeps the UI layer, upload layer, and persistence layer separate from calculation. `Workbook.load` accepts a `Uint8Array`, any other typed array or `ArrayBufferView`, and an `ArrayBuffer`. A `Blob` or `File` is not bytes yet and throws `TypeError`; read it first with `await blob.arrayBuffer()` and pass the result.

Always call `wb.dispose()` when done. WASM `Workbook` handles wrap native memory; garbage collection reclaims them only as a best-effort fallback. After `dispose()`, `wb.disposed` is `true` and every other call, including calls on the workbook's `Sheet` handles, throws `FormulonError` with `StatusCode.BindingInvalidHandle`.

```js run
import { readFile } from 'node:fs/promises'
import createFormulon from '@libraz/formulon'

const formulon = await createFormulon()
const wb = formulon.Workbook.load(await readFile('input.xlsx'))
try {
  const output = wb.save()
  console.log(output instanceof Uint8Array) // true
} finally {
  wb.dispose()
}
```

`Workbook.load` throws `FormulonError` on bad input, and `save()` and `recalc()` throw on failure, so no status check follows a call. In the default `CalcMode.Auto`, a read and `save()` compute dirty cells first; `recalc()` is the explicit "compute now". Where the runtime supports explicit resource management, `using wb = formulon.Workbook.load(bytes)` replaces the try / finally.

::: tip Lifetime patterns
Wrap the try / finally in a helper (`withWorkbook(bytes, fn)`) so every call site is consistent. Forgetting `dispose()` leaves the memory inside the WASM heap until the garbage collector happens to reclaim the handle, which is best-effort and may never happen before the page reloads.
:::

## Memory limits

The WASM build parses worksheet XML with a DOM parser, one worksheet at a time, so peak parse memory follows the largest worksheet XML part rather than the whole package, and the working set must fit in the 32-bit WASM address space.

`wb.getMemoryUsage()` returns an estimate of the bytes the workbook holds, which is the figure to watch against that ceiling. The Python wheel also runs the engine as WebAssembly and has the same limit; see [Threads and memory](/runtimes/python#threads-and-memory) for what that means for a long-running process.

The native CLI switches to a streaming parser above 256 KiB of worksheet XML. Every surface first inflates each worksheet part into memory whole (the zip reader caps this at 100 MiB per entry and 256 MiB per load), so streaming saves the DOM tree but not that buffer.

## Watch the size budget

The WASM build has a strict size budget. Avoid adding dependencies to browser-facing paths unless they are necessary and measured. The actual numbers live in [Size budgets](/development/size-budgets).

## Bundler requirements

For Vite, configure ES module workers when importing `@libraz/formulon/threads`. This is a Vite build configuration rather than a program, so the docs check its types instead of running it:

```js no-run [JavaScript]
// vite.config.js
export default {
  worker: { format: 'es' },
  optimizeDeps: { exclude: ['@libraz/formulon'] },
  build: {
    target: 'es2022',
    rollupOptions: { external: [/^node:/] }
  }
}
```

The default `@libraz/formulon` entry does not require ES module workers or cross-origin isolation. When the threads entry is enabled, serve the page with the headers in [Cross-origin isolation](#cross-origin-isolation). The default `formulon-cell` loader is serial; see [Bundler setup](/cell/bundler) and [Troubleshooting](/start/troubleshooting) when an integration explicitly uses pthread workers.

## Read next

- [WASM API](/api/wasm) — the surface details.
- [Workbook lifecycle](/workbook/lifecycle) — the open / edit / recalc / save loop.
- [Browser workbook upload scenario](/scenarios/browser-upload) — end-to-end browser example.
