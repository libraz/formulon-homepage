---
outline: [2, 3]
description: 'Answers on running Formulon without Excel: function and locale coverage, .xlsx support, runtime choice, data privacy, MCP, and licensing.'
---

<script setup>
import { MCP_TOOL_COUNT } from '@/data/facts'
</script>

# FAQ

## Engine and Compatibility

### Does Formulon require Excel?

Not at runtime. Formulon does not automate Excel, COM, or a Microsoft runtime when it loads workbooks, evaluates formulas, recalculates, or saves files.

Excel is used during development and verification to capture *oracle data*: reference values returned by the real product. Windows Excel bridge coverage for pivot tables and print pagination is a test track, not a production dependency.

### Which Excel profile is the default?

The default profile is `win-365-en_US`, modelled on Excel 365 for Windows with the US English locale. There are 28 profiles across 14 locales on Mac and Windows. See [Locale profiles](/compatibility/locale-profiles) for the full list and the measured or estimated status of each.

### How many Excel functions can it run?

Formulon recognizes **{{ FUNCTION_COUNT }}** Excel function names. **{{ FUNCTION_IMPLEMENTED }}** are real implementations, including {{ FUNCTION_ENV_BOUND }} environment-bound functions (`CELL`, `INFO`), and {{ FUNCTION_STUBS }} are unavailable service stubs.

The unavailable stubs include `COPILOT`, `PY`, `IMAGE`, `RTD`, `STOCKHISTORY`, `WEBSERVICE`, `TRANSLATE`, `DETECTLANGUAGE`, and the CUBE functions. These names are recognized so failures are deterministic. See [Formula coverage](/compatibility/formula-coverage).

### Can it execute `COPILOT`, `PY`, `STOCKHISTORY`, or `WEBSERVICE`?

No. Those functions require Microsoft 365 cloud services, the hosted Python runtime, market data services, HTTP I/O, or OLAP connections outside Formulon.

Formulon recognizes the names so workbooks fail in a predictable, Excel-shaped way instead of falling through as unknown parser names. It does not embed or proxy those external services.

### Can I add my own functions?

Yes. A program registers a [host function](/tasks/host-functions) on a workbook from JavaScript, Python or C, and formulas call it by name. It can answer synchronously, asynchronously or as a stream, and it also answers the add-in calls (`_xll.NAME(...)`) and linked-workbook calls a file may hold. A host function cannot take the name of a built-in function, so it does not replace `WEBSERVICE` or the other service stubs.

### Do results exactly match Excel?

Formulon checks behavior against Excel oracle data per profile, such as `win-365-ja_JP`. That is not a blanket guarantee for every workbook. Locale behavior, volatile functions, external-service dependencies, file structures, and undocumented Excel details can still produce differences.

<DiagramFlow
  :steps="[
    { label: 'Excel', note: 'The reference implementation', tone: 'alt' },
    { label: 'Oracle data', note: 'Observed Excel behavior, captured', tone: 'alt' },
    { label: 'Profile', note: 'Named set, such as win-365-ja_JP' },
    { label: 'divergence.yaml', note: 'Accepted differences, with reasons' },
    { label: 'Formulon output', note: 'Checked against the oracle data' }
  ]"
  label="How an Excel profile is built and checked: Excel behavior is captured as oracle data, organized under a profile, with accepted differences recorded in divergence.yaml, and Formulon output is checked against it"
  caption="Every accepted difference from Excel is recorded with a reason, not left as an unexplained mismatch."
/>

Real Excel is the reference. Its observed behavior is captured as oracle data, organized under a named profile such as `win-365-ja_JP`, and any accepted difference from that reference is recorded in `divergence.yaml` with a reason and last-verified Excel build — rather than left as an unexplained mismatch in Formulon's output. See [Oracle testing](/compatibility/oracle-testing) for the full pipeline.

For business-critical workbooks, pin the Formulon version and profile, and keep representative workbook fixtures.

### Is this trying to clone all of Excel?

No. Formulon is a headless calculation and workbook-processing engine. It intentionally does not clone Excel's desktop UI, chart renderer, VBA runtime, Power Query engine, external-data refresh pipeline, or legacy `.xls` stack.

The goal is narrower: load modern workbook files, evaluate local spreadsheet formulas, preserve workbook structures where practical, and expose the same core through WASM, Python, CLI, Native Node, and MCP.

### Why not just use Excel, an office suite, a formula library, or a cloud spreadsheet API?

Use those when they fit. Excel is the right answer when you need the real application, VBA, Power Query, live connections, or final visual review. A desktop office suite can be a good batch conversion tool. A formula-only library is enough when you need formulas but not `.xlsx` round trips. Cloud spreadsheet APIs are useful when the workbook already lives in that product.

Formulon exists for a different slot: applications that need local, embeddable `.xlsx` calculation and workbook mutation without automating a desktop app or sending workbook data to a hosted spreadsheet service.

### Isn't Excel compatibility basically impossible?

Unqualified Excel compatibility is too broad to be useful. Formulon avoids that claim. It targets named profiles, records observed Excel results as oracle data, and documents accepted divergences.

That still leaves hard cases: volatile functions, undocumented coercions, locale-sensitive formatting, floating-point edges, external services, and file features that are preserved but not semantically evaluated. Compatibility should be validated against the actual workbook set you plan to run.

### Which locales are measured, and which are estimated?

The formula oracle is captured on Mac Excel 365 in all 14 supported locales, each gating CI; `mac-365-ja_JP` is the primary. `win-365-ja_JP` is measured on Windows and is the primary of the pivot/print workbook oracle captured through the Windows COM bridge. The other 13 Windows profiles are estimated from the Mac capture plus known host differences. Locale affects separators, boolean and error text, date parsing, text formatting, code pages, function-name display and [text comparison](/compatibility/text-collation).

## Files and Workbook Features

### Which file formats are supported?

WASM, Python, Native Node, CLI, and MCP can load `.xlsx` and `.xlsb`. Loaders detect the format from the file contents. The output format is chosen per surface:

- `save(format)` (Python: `save(format=...)`) takes a `WorkbookFormat` to select the output format explicitly; the default for bytes is XLSX.
- Python `save(path)` and CLI `recalc -o` take the format from a `.xlsx` or `.xlsb` extension and refuse any other extension unless a format is given (`format=` in Python, `--format xlsx|xlsb` in the CLI).
- MCP accepts only `.xlsx` or `.xlsb` output paths and selects the corresponding format.

For `.xlsb` (MS-XLSB), support varies by feature: some parts are modeled and written, some are preserved without interpretation, and some are deferred or omitted. Unsupported formulas may be downgraded to cached literals. Check the [file format matrix](/compatibility/file-format-support) for the current details; `wb.saveWithDiagnostics()` / `wb.save_with_diagnostics()` reports deferred or dropped data through `deferredFeatureCount` and related counters.

PivotTables and their caches in an XLSB file are read into the model like those of an XLSX file; an XLSB save leaves out, and reports, a PivotTable with a feature the engine does not write to XLSB yet.

External references accept book names and paths, such as `[Book1.xlsx]Sheet1!A1`, and survive XLSX and XLSB saves with their link parts. Evaluation uses available cached external values; it does not fetch the linked file.

Phonetic annotations preserve the span of each run.

Macro-enabled OOXML packages such as `.xlsm` / `.xltm` have tests for preserving `vbaProject.bin` byte-for-byte, but VBA is never executed. Legacy `.xls` / BIFF is out of scope.

### Does it execute VBA?

No. VBA projects can be preserved through a read / write round-trip, but macros are never executed. Workbooks that rely on macro-side state may differ from Excel.

### Does it support Power Query, DAX, or live external connections?

No. Power Query, DAX, live external connections, Web / OData / OLAP refresh, and similar data-refresh systems are outside Formulon. Refresh data upstream, then pass the resulting `.xlsx` to Formulon.

### What about pivot tables?

Pivot cache and PivotTable structure preservation, pivot operations, layout inspection, worksheet-source access, and cache-index item filtering are available across the C API, Node addon, WASM, and Python bindings. XLSB pivots are read and edited like XLSX pivots. See [PivotTables](/workbook/pivots).

`cache.refresh()` rebuilds a pivot cache from a worksheet range, defined name or table in the same workbook. Formulon does not rerun external data connections; that remains Excel's job.

### Are print settings and page breaks preserved?

`.xlsx` page setup, margins, header/footer, print options, printer settings, and page-break metadata are part of the round-trip surface. WASM, Native Node, Python, and the C ABI can author the modeled print settings through typed setters as well as read them back. `ws.getPagination()` (Python: `ws.get_pagination()`) resolves inclusive print areas and page breaks.

Formulon is not a print-preview UI or PDF renderer. Final page rendering belongs to Excel or another rendering layer.

### Does Formulon include a spreadsheet UI?

The Formulon engine is headless. Grid rendering and interactive spreadsheet UI are not part of the core engine.

[`@libraz/formulon-cell`](/cell/) is a browser spreadsheet UI kit with React and Vue adapters. See its guides for [embedding](/cell/embedding), [options](/cell/options), and [modals](/cell/modals).

### Can I change the language without rebuilding the sheet?

Yes. Cell provides seven built-in UI dictionaries and `instance.update({ locale })` switches the mounted UI and its Excel profile together. The [language switching demo](/cell/language-switching) shows the stored and displayed formulas on the same workbook. Engine hosts can convert formula text for all supported profiles through [the formula language APIs](/workbook/language).

### Can I safely run arbitrary `.xlsx` files from users?

Do not treat arbitrary spreadsheet files as harmless. Formulon does not execute VBA, Power Query, external connections, or HTTP-backed formula functions, which removes several common execution paths. It still parses complex ZIP/XML workbook data and may read or write files depending on the surface you use.

For untrusted uploads, restrict process and filesystem permissions and set file-size and time limits. In browsers, a worker separates parsing and recalculation from the UI thread. Pin the package version and validate updates against representative files.

### Are charts, shapes, images, and formatting recalculated?

The Formulon calculation engine reads, writes, or preserves many workbook structures, but preservation is not the same as rendering or semantic evaluation. The engine does not render charts, draw shapes, produce print-perfect PDFs, or execute image-fetching behavior from `IMAGE`. For an in-browser spreadsheet UI with chart rendering, see [formulon-cell](/cell/).

Use Excel or another rendering layer when you need Excel's own visual output. Use Formulon for calculation and workbook mutation.

## Runtimes and Packages

### Why is the core C++17?

C++17 lets the project build the same calculation source for Emscripten / WASM, npm, PyPI, CLI, and native embedding. Building the core requires a C++17 toolchain.

The implementation uses a C ABI, explicit error values, controlled inlining, and WASM size budgets to manage the bindings and generated artifacts. Its conventions include C++17, `Expected<T, Error>`, exceptions and RTTI disabled in the core, and Google-style formatting.

### Why not Rust?

Rust would be a reasonable language for parts of this problem, and the memory-safety argument is real. Formulon is built around existing C / C++ infrastructure: OOXML parsing, ZIP handling, regular expressions, numeric conversion, C ABI packaging, Emscripten, and native embedding. Using C++ keeps that stack direct instead of adding FFI layers around libraries such as miniz, pugixml, PCRE2, and double-conversion.

The main compatibility risk is also not only memory safety. The hard part is Excel behavior: coercion rules, error propagation, locale handling, dates, dynamic arrays, OOXML round-trips, and oracle drift. Rust can help with many implementation risks, but it does not remove the spreadsheet-specification work. Formulon's C++17 conventions, C ABI boundary, formatter, and oracle / CTest gates are what the project is built around. This is not a recommendation that new spreadsheet engines be written in C++.

### Which runtime should I pick?

Pick by deployment target:

| Use case | Recommended surface |
| --- | --- |
| Browser calculation | `@libraz/formulon` (WASM) |
| Browser or no-native-addon Node.js | `@libraz/formulon` (WASM) |
| Native Node execution from a source checkout | `@libraz/formulon-native` (built from `packages/npm-native`) |
| Python batches or notebooks | `formulon` on PyPI |
| Shell or CI jobs | CLI from GitHub Releases |
| AI-agent workbook editing | `@libraz/formulon-mcp` |

See [Choose a surface](/start/choose-runtime).

### Does the Python wheel require Cython, NumPy, or pybind11?

No. The `formulon` wheel is `py3-none-any` and ships `formulon_capi.wasm` plus a pure-Python wrapper. `wasmtime` is the runtime dependency. Python 3.10 or newer is required.

### Does Native Node expose the full WASM API?

Yes. The source-tree Native Node package under `packages/npm-native` exposes the same `Workbook` and `Sheet` methods as WASM, with the same arguments, return values, and `FormulonError` failures: the four static factories (`createDefault` / `createEmpty` / `createForProfile` / `load`), table authoring, AutoFilter XML, cell styles, and the rest. Its declarations are generated from the WASM package's, so a shared record or method cannot differ.

Both packages have `getMemoryUsage()`, an estimated footprint covering cells, shared strings, passthrough parts, and workbook metadata; on Native Node, calling it also refreshes V8 external-memory reporting. Both packages release a workbook with `dispose()` (or a `using` declaration); garbage collection remains a fallback on Native Node. Calling `dispose()` while a method of the same workbook is running, for example from a callback, throws `FormulonError` with `StatusCode.GraphRecalcReentrant` and leaves the handle intact.

Choose Native Node when you build or stage the source-tree package and can deploy a platform-specific `.node` binary. It is useful for native threads and fewer heap copies on `Workbook.load` / `save`. Choose WASM for browsers or Node deployments that cannot ship native addons.

### How do WASM and Native Node report invalid JavaScript arguments?

Both packages check every positional argument before any engine call.

- A missing required argument, a wrong primitive type or nested field type, a callback that is not a function, and a primitive or `null` where an object is declared raise `TypeError`.
- A non-finite, fractional, or out-of-range integer raises `RangeError`.
- A negative position is `IndexOutOfRange` and a negative coordinate or quantity is `InvalidArgument`.
- Neither package substitutes defaults for a missing required argument. The checks cover nested records and run before the workbook mutation.
- A well-formed argument that the engine rejects throws `FormulonError`, for example with `StatusCode.InvalidArgument` (2).
- A 64-bit cursor or offset argument is limited to `Number.MAX_SAFE_INTEGER`; omitted or nullish optional fields keep their declared defaults.

- `Workbook.load` accepts a `Uint8Array`, another typed array, an `ArrayBufferView` or an `ArrayBuffer`; the image APIs require a `Uint8Array`. A Node `Buffer` qualifies because it is a `Uint8Array`; a string or a `Blob` does not (read a `Blob` with `await blob.arrayBuffer()`).
- A string argument or field, nested ones included, takes a JavaScript string only; a buffer or typed array there is a `TypeError`.
- These binding-input failures are separate from `FormulonError` and from Excel cell-error values. See the [error model](/compatibility/errors).

### Does it work offline?

Local calculation works offline. WASM, Python, Native Node, and CLI process the formula or workbook bytes locally.

Service-backed functions such as `WEBSERVICE`, `STOCKHISTORY`, `TRANSLATE`, and `COPILOT` do not execute in Formulon, online or offline.

### Is workbook data sent anywhere?

The core engine processes workbook bytes locally. The WASM, Python, Native Node, and CLI surfaces do not need a Formulon-hosted service for calculation.

Your host application can still send files elsewhere if you build it that way. MCP deployments also depend on the client and filesystem permissions you grant to the agent.

### Do browser deployments need COOP / COEP?

Only the pthread-backed WASM path does. The default `@libraz/formulon` entry uses ordinary memory and runs in a browser without cross-origin isolation; `@libraz/formulon/threads` needs `SharedArrayBuffer`, and its factory rejects without it. The headers and the full list of what needs them are in [Cross-origin isolation](/runtimes/wasm#cross-origin-isolation). For the UI kit, follow the [formulon-cell bundler guide](/cell/bundler); engine initialization failures should be handled with `onError` or `try`/`catch`.

### Are Vite warnings about `node:module` or `node:worker_threads` a problem?

Usually no. The `@libraz/formulon` WASM factory contains a Node runtime branch, and the threads entry also contains a `node:worker_threads` branch, so browser bundlers can warn that Node modules were externalized. Those branches are dead code in browsers.

If the build fails rather than only warning, use ES module workers and an `es2022` or newer build target. See [Troubleshooting](/start/troubleshooting).

## Use Cases

### What is Formulon good for?

It fits systems that treat Excel workbooks as part of an application or workflow: browser quote tools, server-side report calculation, CI checks for workbook result drift, Python batch jobs, and AI-agent workbook editing.

It is not a desktop Excel replacement, a VBA runtime, a Power Query / DAX engine, or a live external-data refresh platform. See [Scenarios](/scenarios/).

### Is it fast?

There is no single honest benchmark number for spreadsheets. Runtime depends on workbook shape, formula mix, dynamic arrays, shared formulas, file size, and whether you are measuring parse time, recalculation, save time, or host-language overhead.

The practical claim is architectural: the runtimes share one native C++ core, and WASM / Python / CLI / Native Node are packaging surfaces around that core. Benchmark your representative workbooks before making latency or cost commitments. Memory is the other limit: the WASM runtimes have a 32-bit address space, and a Python process shares one engine instance that does not return memory. See [Memory limits](/runtimes/wasm#memory-limits) and [Threads and memory](/runtimes/python#threads-and-memory).

### Is Formulon production-ready?

It is pre-1.0. The local formula engine is broad, but APIs and packaging may still change. For business-critical use, pin the Formulon version, pin the target profile, and keep representative workbook fixtures.

The strongest production fit is controlled workbooks in server jobs, CI, internal tools, and embedded calculation. Do not treat it as a universal drop-in replacement for arbitrary Excel files.

### What breaks most often in real integrations?

The common failures are not usually simple arithmetic. They are unsupported external data refresh, accidental reliance on macros, locale-specific parsing, volatile functions, hidden workbook state, unsupported file structures, and assuming that preserved visual objects were rendered or recomputed.

Start with a small set of representative workbooks, dump the formulas, compare outputs against the target Excel profile, and keep those files in CI.

### Do I need to call `recalc()` before reading a value?

No. Under the default `CalcMode.Auto`, `getValue`, `getValues`, `getDisplayText` (Python `get_value`, `get_values`, `get_display_text`) and `save()` compute the cells an edit left dirty before they answer, so a read after a write sees the new value.

`recalc()` remains the call for "compute dirty cells now": to surface a recalculation failure at a known point, to run `recalcParallel`, or after switching to `CalcMode.Manual` to batch edits.

Under `CalcMode.Manual` a read returns the cached value, and `null` (Python `None`) when there is none. `wb.hasDirtyCells()` (Python `has_dirty_cells()`) tells whether edits are still waiting. See [Recalculation](/workbook/recalculation).

### How do I read the values stored in the file without recomputing?

Loading a file marks its formulas dirty, so the first read or `save()` recomputes them. To read the cached values the file carries, call `wb.setCalcMode(CalcMode.Manual)` (Python `set_calc_mode(CalcMode.MANUAL)`) right after loading, and add `wb.setCalcOnSave(false)` to save them unchanged. Volatile functions such as `NOW` and `RAND` recompute when something changes or `recalc()` runs, not on every read.

### Why does a read return a number and not a `Value`?

Reads return native values: `null`, a number, a boolean, a string, an `ExcelError` for an Excel error such as `#DIV/0!`, or a 2-D array (Python: `None`, `float`, `bool`, `str`, `ExcelError`, list of rows). Python numbers are `float` because every Excel number is a double.

When the exact Excel type matters, for example to tell a blank cell from an empty string, use the tagged reads: `getTypedValue`, `getTypedValues`, `evaluateTypedFormula` (Python `get_typed_value` and the same family). `toNative(value)` converts a `Value` you already hold.

### How do I enter untrusted text into a cell?

Use `ws.setText(cell, text)` (Python `ws.set_text(cell, text)`), which always stores text.

A string that starts with `=` passed to `setValue`, `setValues` or `ws[...] = ...` is a formula, entered through the same path as `setFormula`, so a cell value taken from a form field or a CSV can become a formula if it starts with `=`. A formula that does not parse throws `FormulonError` (Python `FormulaSyntaxError`) with the position in `parseError`; a leading `+`, `-` or `@`, and a fullwidth `＝`, are not formulas.

### Is this legally tied to Microsoft Excel?

No Microsoft runtime, service, SDK, or product license is required by Formulon at runtime. Excel is used as a reference implementation during development to capture oracle data.

Excel is Microsoft's product and trademark. Formulon is an independent Apache-2.0 project and does not claim to be Microsoft Excel or a Microsoft-sponsored implementation.

## AI / MCP

### What is `formulon-mcp`?

`@libraz/formulon-mcp` is a stdio MCP server exposing Formulon workbook operations to AI agents. It provides {{ MCP_TOOL_COUNT }} tools for opening `.xlsx` or `.xlsb` files, inspecting workbook structure, editing cells and sheets, building and styling documents, configuring printing, recalculating, and saving. [Image operations](/mcp/drawings#images) retrieve, insert, and remove pictures; previews render supported pictures and report drawing and page metadata. Node.js 22 or newer is required.

```sh
npx -y @libraz/formulon-mcp
```

See [MCP](/mcp/).

### Can agents execute arbitrary code through it?

The tools do not expose a shell or a general-purpose code evaluator. The MCP server validates inputs and identifies each open workbook by `sessionId`. The low-level `formulon_workbook_call` tool only calls methods that the installed engine declares on the workbook, its handles and its module, and it refuses saving, disposal, raw bytes and callbacks ([What is callable](/mcp/advanced#what-is-allowlisted)). A session ID identifies a workbook; it is not an authorization boundary.

The MCP server can still read and write files, so production use should control the client permissions, working directory, and allowed file scope.

## License

### How is Formulon licensed?

`formulon`, `formulon-cell`, and `formulon-mcp` are Apache-2.0. You may use, modify, and redistribute them under the license terms.
