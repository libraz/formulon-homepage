---
description: 'Fix common Formulon problems: SharedArrayBuffer errors, Vite node: import warnings, invalid workbook loads, Python WASM errors, and mismatches with Excel.'
---

# Troubleshooting

This page covers common integration failures.

<DiagramLayers
  :layers="[
    {
      title: 'Browser and bundler',
      nodes: [
        { label: 'SharedArrayBuffer missing', note: 'Add COOP / COEP headers for /threads' },
        { label: 'Bundler warns about node:*', note: 'Mark node: external, skip optimizeDeps' }
      ]
    },
    {
      title: 'Workbook results',
      nodes: [
        { label: 'Workbook.load throws', note: 'Catch FormulonError, read code and message' },
        { label: '#DIV/0! or #VALUE! in a cell', note: 'Excel errors are values; check the kind' }
      ]
    },
    {
      title: 'Python and CLI',
      nodes: [
        { label: 'Python cannot find WASM', note: 'Install wheel or run make python-package' },
        { label: 'CLI result differs from Excel', note: 'Check profile, volatile functions, stubs' }
      ]
    }
  ]"
  label="Troubleshooting quick reference, grouped into browser and bundler symptoms, workbook result symptoms, and Python and CLI symptoms, each with its first fix"
  caption="A cell showing #DIV/0! is a result, not a host failure; host failures arrive as exceptions or non-zero exits."
/>

## Browser says SharedArrayBuffer is unavailable

The default `@libraz/formulon` entry is single-threaded and does not need `SharedArrayBuffer`. This error applies when the application explicitly loads `@libraz/formulon/threads` or another pthread-backed integration. Serve that page with cross-origin isolation headers:

```http
Cross-Origin-Opener-Policy: same-origin
Cross-Origin-Embedder-Policy: require-corp
```

::: tip Vite preview is not your production host
Check the headers in the actual deployed environment. A local dev server passing does not prove the CDN or app server is configured correctly.
:::

## Vite warns about `node:` imports

The WASM package contains a Node branch for Node runtime support, and the threads entry also contains a `node:worker_threads` branch. Browser bundlers may warn about `node:module` or `node:worker_threads`. In Vite, exclude the package from optimizeDeps and mark `node:` imports external.

```ts
import { defineConfig } from 'vite'

export default defineConfig({
  optimizeDeps: { exclude: ['@libraz/formulon'] },
  build: {
    target: 'es2022',
    rollupOptions: { external: [/^node:/] }
  }
})
```

## Workbook load throws

`Workbook.load(bytes)` throws `FormulonError` on bad input. Empty input fails with `StatusCode.InvalidArgument`; a file that is not a ZIP archive fails with `StatusCode.IoZipCorrupt`, and the message comes from the ZIP reader. `context` carries structured `key=value` detail.

```ts
import createFormulon, { FormulonError } from '@libraz/formulon'

const formulon = await createFormulon()
try {
  const wb = formulon.Workbook.load(bytes)
  wb.dispose()
} catch (e) {
  if (!(e instanceof FormulonError)) throw e
  console.error(e.code, e.message, e.context)
}
```

Python's `Workbook.load(data)` raises `FormulonError` the same way (`InvalidArgumentError` for empty input), and also accepts a path or a binary stream.

## Formula returns an Excel error

Excel errors are values. `#DIV/0!`, `#VALUE!`, and `#NAME?` do not mean the host API failed. Check `value.kind` for `ValueKind.Error` and read `value.errorCode` (`error_code` in Python); `ErrorDisplayName[code]` (Python `error_code.display_name`) turns the code into text such as `#DIV/0!`, with no workbook needed.

The CLI follows the same rule for malformed `eval` syntax: `formulon eval '=SUM('` prints `#NAME?` to stdout and exits `0`. Check stdout when a script must reject malformed formula text; a non-zero exit is reserved for usage, IO, or engine failures.

Workbook mutation has a separate parse boundary. `setFormula()` rejects malformed text by throwing `FormulonError` with `StatusCode.ParserUnexpectedToken` (Python `PARSER_UNEXPECTED_TOKEN`) and leaves the existing formula and cached value unchanged. A malformed formula already stored in an XLSX or XLSB file can still be loaded; after `recalc()` its cell value is `#NAME?`. This lets a file round-trip while exposing the bad formula to a compatibility check.

## A validation unexpectedly rejects blank cells

`allowBlank` defaults to `false` when omitted on WASM and Native Node, matching Python. Set `allowBlank: true` (or Python's `allow_blank=True`) when the validation should accept an empty cell.

## Python cannot load the WASM runtime

Install the published wheel so pip can resolve a compatible `wasmtime` wheel, or run the staging command from the repository root:

```sh
make python-package
```

The source-tree import expects the staged C-ABI WASM module at `packages/python/formulon/_wasm/formulon_capi.wasm`. To use a module built elsewhere, set `FORMULON_WASM_PATH` to its path; the bundled location is checked first.

## CLI result differs from Excel

Check these first:

- whether the function is an unavailable service stub — registered, but intentionally returning an Excel error, such as `PY` or CUBE connection functions,
- whether the workbook depends on locale behavior outside the selected profile (the default is `win-365-en_US`),
- whether the CLI or host applied the intended full profile id (locale translation uses the profile id, not a numeric locale code),
- whether volatile functions are involved,
- whether the workbook structure is preserved but not evaluated.

Create a minimal formula case and compare it with [Formula coverage](/compatibility/formula-coverage) and [Oracle testing](/compatibility/oracle-testing).
