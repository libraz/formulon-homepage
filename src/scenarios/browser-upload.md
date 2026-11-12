---
description: 'Recalculate a user-uploaded .xlsx in the browser with WebAssembly so the file never reaches a server: load, edit inputs, recalc, and save.'
---

# Browser Workbook Upload

Use this pattern when a user uploads an `.xlsx`, your app recalculates it locally, and the browser returns values or a modified workbook — without ever sending the file to a server.

::: warning Browser hosting requirement
The default `@libraz/formulon` WASM entry is single-threaded and does not require cross-origin isolation. The optional `@libraz/formulon/threads` entry does; see [Cross-origin isolation](/runtimes/wasm#cross-origin-isolation), [Bundler setup](/cell/bundler) and [Troubleshooting](/start/troubleshooting).
:::

::: info Glossary: ArrayBuffer / Uint8Array
The browser represents file bytes with an `ArrayBuffer`, which a `Uint8Array` can read. `Workbook.load()` accepts an `ArrayBuffer`, a typed array or any other `ArrayBufferView`, so the result of `await blob.arrayBuffer()` (a `File` is a `Blob`) goes in as it is. A `Blob` itself is rejected with `TypeError`. Keep that buffer available until loading finishes; transferring it to another worker detaches it from the sender.
:::

## Flow

<DiagramFlow
  :steps="[
    { label: 'User selects .xlsx', note: 'The file stays in the browser' },
    { label: 'Read ArrayBuffer', note: 'await file.arrayBuffer()' },
    { label: 'formulon.Workbook.load', note: 'Throws FormulonError for a bad file' },
    { label: 'Mutate inputs', note: 'Write the input cells' },
    { label: 'Read or save', note: 'Both recalculate dirty cells first' }
  ]"
  label="Browser upload flow: the user selects an .xlsx, the page reads its ArrayBuffer, loads it, mutates inputs, then reads values or saves bytes, which recalculates dirty cells"
  caption="The file is recalculated in the browser, so nothing is uploaded to a server."
/>

## Minimal implementation

```js no-run
import createFormulon from '@libraz/formulon'

const formulon = await createFormulon()

/** @param {File} file */
export async function recalcUpload(file) {
  const wb = formulon.Workbook.load(await file.arrayBuffer())

  try {
    // Reading and saving recalculate dirty cells first.
    const cell = wb.sheet(0).getValue('A1')
    return { cell, bytes: wb.save() }
  } finally {
    wb.dispose()
  }
}
```

The `try / finally` is the important shape — `wb.dispose()` releases WASM heap memory even when the helper or application throws during a read or save. A file that is not a workbook makes `Workbook.load()` throw `FormulonError` before there is anything to release.

The panel below is that function with a file picker and a live sheet attached. Choosing a workbook reads it with `File.arrayBuffer()`, hands the bytes to `Workbook.load()`, renders the recalculated result in an embedded `formulon-cell` grid, and offers the saved bytes as a download. A file that is not a workbook stops at `Workbook.load()` and shows the error message, the first row of the [error table](#error-surfaces) below.

<RecalcDemo />

## Running the engine off the main thread

Large workbooks can stall UI rendering during recalc. Move the engine into a dedicated worker:

```js no-run
// worker.js
import createFormulon from '@libraz/formulon'

const formulon = await createFormulon()

self.onmessage = (event) => {
  try {
    const wb = formulon.Workbook.load(event.data)
    try {
      const saved = wb.save()
      self.postMessage({ ok: true, bytes: saved }, { transfer: [saved.buffer] })
    } finally {
      wb.dispose()
    }
  } catch (e) {
    self.postMessage({ ok: false, message: e instanceof Error ? e.message : String(e) })
  }
}
```

```js no-run
// main.js
const worker = new Worker(new URL('./worker.js', import.meta.url), { type: 'module' })
worker.onmessage = (/** @type {MessageEvent} */ event) => updateUi(event.data)

/** @param {File} file */
export async function recalcInWorker(file) {
  const buffer = await file.arrayBuffer()
  worker.postMessage(buffer, [buffer])
}

/** @param {{ ok: boolean }} result */
function updateUi(result) {
  document.title = result.ok ? 'Recalculated' : 'Failed'
}
```

Listing a buffer in the transfer list moves it to the receiver instead of copying it; the sender's buffer is detached and cannot be used afterward. Read the buffer once and pass the same reference as both the payload and the transfer list. A second `file.arrayBuffer()` call creates a different buffer, and whichever one is not in the transfer list is copied.

<DiagramFlow
  :steps="[
    { label: 'Read ArrayBuffer', note: 'Main thread, read once' },
    { label: 'Transfer to worker', note: 'postMessage(buffer, [buffer])' },
    { label: 'Load and save', note: 'The worker owns the buffer now', tone: 'alt' },
    { label: 'Transfer back', note: 'postMessage(bytes, [bytes.buffer])', tone: 'alt' },
    { label: 'Result ready', note: 'Main thread owns the output bytes' }
  ]"
  label="Main thread reads the ArrayBuffer, transfers ownership to the worker via postMessage with a transfer list, the worker loads and saves the workbook (recalculating on the way) and transfers the result buffer back, and the main thread regains ownership of the output bytes"
  caption="A transferred buffer is moved, not copied, so the sender cannot use it afterward."
/>

## Error surfaces

| Failure | Where it shows up | How to handle |
| --- | --- | --- |
| File is not a valid `.xlsx` | `Workbook.load()` throws `FormulonError` (`e.code`, `e.message`) | Show "this file is not a supported Excel workbook" |
| Cell-level Excel error | the read value is an `ExcelError` (`cell instanceof formulon.ExcelError`) | Render `String(cell)`, for example `#DIV/0!`; the upload itself succeeded |
| Save failed | `wb.save()` throws `FormulonError` | Surface the message; keep the original bytes available |
| Stub engine active (only when using `formulon-cell`'s `Workbook.createDefault({ engine: 'stub' })`) | `workbook.engine` is `'stub'` | Warn the user that calculations are disabled |

## UX checklist

- Validate file type and size client-side before loading.
- Show unsupported-function failures as workbook compatibility issues, not as upload failures.
- Keep the original `File` / `ArrayBuffer` until the recalculated output is stored somewhere durable, so a failed save does not lose the upload.
- Run the calculation in a worker if the UI must stay responsive.
- If you import `@libraz/formulon/threads`, set up [cross-origin isolation](/runtimes/wasm#cross-origin-isolation) and handle a browser without `SharedArrayBuffer`.

## Fit check

This scenario works best when all data can remain local and users value privacy or offline behavior. If the workbook is very large or calculation must be centralized, evaluate Native Node or Python server-side paths instead.

## Read next

- [WASM Integration](/runtimes/wasm) — hosting and bundler requirements.
- [Workbook lifecycle](/workbook/lifecycle) — the engine flow behind this scenario.
- [formulon-cell](/cell/) — spreadsheet UI kit built on the same engine.
