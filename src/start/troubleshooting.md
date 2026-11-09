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
        { label: 'SharedArrayBuffer missing', note: 'Isolate the page for /threads' },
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

The default `@libraz/formulon` entry is single-threaded and does not need `SharedArrayBuffer`. This error applies when the application explicitly loads `@libraz/formulon/threads` or another pthread-backed integration. Serve that page cross-origin isolated; [Cross-origin isolation](/runtimes/wasm#cross-origin-isolation) lists the headers.

::: tip Vite preview is not your production host
Check the headers in the actual deployed environment. A local dev server passing does not prove the CDN or app server is configured correctly.
:::

## Vite warns about `node:` imports

The WASM package contains a Node branch for Node runtime support, and the threads entry also contains a `node:worker_threads` branch. Browser bundlers may warn about `node:module` or `node:worker_threads`. In Vite, add `@libraz/formulon` to `optimizeDeps.exclude` and mark `node:` imports external with `build.rollupOptions.external: [/^node:/]`. The complete configuration for Vite, webpack and esbuild is in [Bundler requirements](/runtimes/wasm#bundler-requirements).

## Workbook load throws

`Workbook.load(bytes)` throws `FormulonError` on bad input. Empty input fails with `StatusCode.InvalidArgument`; a file that is not a ZIP archive fails with `StatusCode.IoZipCorrupt`, and the message comes from the ZIP reader. `context` carries structured `key=value` detail.

```js run
import createFormulon from '@libraz/formulon'

const formulon = await createFormulon()
try {
  formulon.Workbook.load(new Uint8Array([1, 2, 3]))
} catch (e) {
  if (!(e instanceof formulon.FormulonError)) throw e
  console.log(e.code === formulon.StatusCode.IoZipCorrupt) // true
}
```

Python's `Workbook.load(data)` raises `FormulonError` the same way (`InvalidArgumentError` for empty input), and also accepts a path or a binary stream.

```python run
import formulon

try:
    formulon.Workbook.load(b"\x01\x02\x03")
except formulon.FormulonError as e:
    print(e.code.name)  # IO_ZIP_CORRUPT
```

## Formula returns an Excel error

Excel errors are values. `#DIV/0!`, `#VALUE!`, and `#NAME?` do not mean the host API failed. A read gives an `ExcelError` (check with `instanceof`, or `getTypedValue` and `ValueKind.Error`); `String(value)` (Python `str(value)`) is the text such as `#DIV/0!`, and `ErrorDisplayName[code]` (Python `error_code.display_name`) converts a bare code with no workbook.

Formula text that does not parse is a host failure, not a `#NAME?`. `setFormula()` and a string starting with `=` given to `setValue()` throw `FormulonError` (Python `FormulaSyntaxError`) with a parser status from 1000 to 1014, leave the existing formula and cached value unchanged, and report the position in `parseError` (`start`, `end`, `line`, `column`). `#NAME?` is for a well-formed formula that names something unknown. The CLI follows the same rule: `formulon eval '=SUM('` exits `65` and prints `formulon: eval: <message> at <line>:<column>` on stderr, while `formulon eval '=1/0'` prints `#DIV/0!` and exits `0`. Exit `64` is a usage error such as a missing formula.

A malformed formula already stored in an XLSX or XLSB file can still be loaded; its cell value is `#NAME?` once it is read. This lets a file round-trip while exposing the bad formula to a compatibility check.

## A read returns `null` or an old value

In the default `Auto` mode a read computes dirty cells first, so a formula cell is never stale. Under `CalcMode.Manual` a read returns the cached value, which is `null` for a formula written since the last calculation and the old result for a cell whose precedent changed. Call `recalc()` or switch back with `setCalcMode(CalcMode.Auto)`. [Recalculate a workbook](/start/recalculate#when-a-calculation-happens) lists the three behaviors.

## A validation unexpectedly rejects blank cells

`allowBlank` defaults to `true` on WASM, Native Node and Python, as in Excel's dialog, so a rule that rejects an empty cell was written with `allowBlank: false` (Python `allow_blank=False`), here or in the file it came from. Set `allowBlank: true` (or Python's `allow_blank=True`) when the validation should accept an empty cell.

## Python cannot load the WASM runtime

Install the published wheel so pip can resolve a compatible `wasmtime` wheel, or run the staging command from the repository root:

```sh
make python-package
```

Python 3.10 or later is required. The source-tree import expects the staged C-ABI WASM module at `packages/python/formulon/_wasm/formulon_capi.wasm`. To use a module built elsewhere, set `FORMULON_WASM_PATH` to its path; the bundled location is checked first.

The process runs one WASM instance: calls are serialized, memory the instance grew is not returned, and the address space is 32-bit. A trap makes every open workbook unusable, so start a new process. For parallel work, give each `multiprocessing` worker its own workbooks.

## CLI result differs from Excel

Check these first:

- whether the function is an unavailable service stub — registered, but intentionally returning an Excel error, such as `PY` or CUBE connection functions,
- whether the workbook depends on locale behavior outside the selected profile (the default is `win-365-en_US`),
- whether the CLI or host applied the intended full profile id (locale translation uses the profile id, not a numeric locale code),
- whether volatile functions are involved,
- whether the values you compare are the ones stored in the file or the recalculated ones: `dump` shows stored values unless `--view values` is given, and `recalc` always recomputes,
- whether the workbook structure is preserved but not evaluated.

Create a minimal formula case and compare it with [Formula coverage](/compatibility/formula-coverage) and [Oracle testing](/compatibility/oracle-testing).
