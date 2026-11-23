---
description: 'Compare the Formulon surfaces (C ABI, JavaScript/WASM, Native Node, Python, CLI) by maturity and method differences, and what to do when they disagree.'
---

# Package Surfaces

| Surface | Package | Runtime |
| --- | --- | --- |
| JavaScript / WASM | `@libraz/formulon` | Browser, worker, Node |
| Native Node | `@libraz/formulon-native` | Node.js N-API addon. Not published to npm; build it from a source checkout ([Native Node](/runtimes/node-native)). Release CI builds darwin-arm64, linux-x64, and linux-arm64 |
| Python | `formulon` | `py3-none-any` wheel run by `wasmtime` |
| CLI | `formulon-<version>-<os>-<arch>.tar.gz` on GitHub Releases | Standalone `formulon` binary for darwin-arm64, linux-x64, linux-arm64 |
| C ABI | `src/c_api/formulon_c.h` + `formulon_static` (or shared `formulon`) | Custom hosts, built from source |
| MCP | `@libraz/formulon-mcp` | stdio MCP server for agents |
| Spreadsheet UI | `@libraz/formulon-cell` | Browser spreadsheet UI kit |

All surfaces use the same calculation core. They differ in packaging, host language, memory ownership, and the method differences listed [below](#method-differences).

<DiagramLayers label="C++17 calculation core, then the C ABI, then the WASM, Native Node, Python and CLI surfaces; formulon-cell and formulon-mcp are built on the WASM package" :layers="[
  { title: 'Core', nodes: [{ label: 'C++17 calculation core', note: 'shared by every surface' }] },
  { title: 'C ABI', nodes: [{ label: 'formulon_c.h + core library', note: 'reached directly or transitively' }] },
  { title: 'Surfaces', nodes: [
      { label: '@libraz/formulon', note: 'WASM · browser, worker, Node' },
      { label: '@libraz/formulon-native', note: 'Native Node, built from source' },
      { label: 'formulon (Python)', note: 'py3-none-any wheel on wasmtime' },
      { label: 'formulon (CLI)', note: 'standalone binary' }
    ]
  },
  { title: 'Built on WASM', nodes: [
      { label: 'formulon-cell', note: 'browser spreadsheet UI kit', tone: 'alt' },
      { label: 'formulon-mcp', note: 'stdio MCP server for agents', tone: 'alt' }
    ] }
]" caption="Every surface shares one calculation core; formulon-cell and formulon-mcp build on the WASM package instead of binding the C ABI themselves." />

`formulon-cell` and `formulon-mcp` are built specifically on the WASM package, not directly on the C ABI — they reach the calculation core the same way any browser or Node consumer of `@libraz/formulon` does.

::: info Glossary: surface
A packaging boundary on top of the shared C++17 engine. Every surface speaks to the engine through the C ABI (directly or transitively). Host language, memory ownership, IO style, and documented compatibility boundaries can differ between surfaces; the shared core defines the common formula behavior.
:::

## Surface maturity

| Surface | Maturity | Notes |
| --- | --- | --- |
| WASM | broadest JS API | Generated `formulon.d.ts`; browser, worker, and Node |
| Python | broad workbook API | `wasmtime`-backed wrapper; Python 3.10 or later; `with` block releases the workbook |
| CLI | focused tools | `eval`, `recalc`, `dump`, `paginate` |
| Native Node | WASM method set, native binary | Same API, errors, and value semantics as WASM, plus the rows marked below |
| C ABI | binding contract | Every entry point the other surfaces wrap |
| MCP | agent-facing surface | Built on top of WASM; allowlisted method dispatch |
| `formulon-cell` | UI kit | Embeddable spreadsheet surface with TypeScript, React, and Vue entrypoints |

## Method differences

The three library bindings share the workbook model, the `Workbook` / `Sheet` split, the handle classes (`Table`, `Pivot`, `PivotCache`, `Drawing` with `Picture`, `Chart`, `Shape` and `Slicer`), geometry, themes and styles, typed AutoFilters, tables, validation, comments, images, PivotTables, print settings, and profile helpers. Names are given as `wb.` (`Workbook`), `ws.` (`Sheet`), `formulon.` (module or package object), and a lower-case variable for a handle (`pivot.`, `chart.`, `table.`). These are the rows where they differ:

| Capability | WASM | Native Node | Python |
| --- | --- | --- | --- |
| Release a workbook | `wb.dispose()` or a `using` declaration; throws `FormulonError` with `StatusCode.GraphRecalcReentrant` during an active method call | `wb.dispose()` or a `using` declaration; throws `FormulonError` with `StatusCode.GraphRecalcReentrant` during an active method call | `wb.close()` or a `with` block |
| Memory estimate | `wb.getMemoryUsage()` | `wb.getMemoryUsage()` | `wb.get_memory_usage()` |
| Parallel recalc | `wb.recalcParallel()` and `wb.recalcFullParallel()`; workers only on `@libraz/formulon/threads` | `wb.recalcParallel()` and `wb.recalcFullParallel()` | — |
| Native values from reads | `getValue`, `getValues`, `listCells`, `iterRows`, `evaluateFormula`: `null`, `number`, `boolean`, `string`, `ExcelError`, 2-D array | Same as WASM | `ws[...]`, `get_value`, `get_values`, `list_cells`, `iter_rows`, `evaluate_formula`: `None`, `float`, `bool`, `str`, `ExcelError`, list of rows |
| Tagged values | `getTypedValue`, `getTypedValues`, `evaluateTypedFormula`, `evaluateTypedFormulaArray` | Same as WASM | `get_typed_value`, `get_typed_values`, `evaluate_typed_formula`, `evaluate_typed_formula_array` |
| Read-only evaluation | `ws.evaluateFormula()` (a scalar for a 1×1 result, else a 2-D array), `ws.evaluateFormulaArray()` (always 2-D) | Same as WASM | `ws.evaluate_formula()`, `ws.evaluate_formula_array()` |
| Part-level members | `wb.ooxml.*`, `ws.ooxml.*` | Same as WASM | `wb.ooxml.*`, `ws.ooxml.*` (snake_case) |
| Dates | `ws.setValue(cell, Date)` (local fields), `ws.getDate(cell)`, `wb.setPinnedNow(Date)` | Same as WASM | `date`, `datetime` and `time` accepted by `set_value`; `ws.get_date(cell)`; `wb.set_pinned_now(datetime)` (naive is local, aware raises) |
| Colors | `ColorInput` (`'#RRGGBB'`, `'#AARRGGBB'`, `Color`) in, `Color` out; `ws.getTabColor()` / `setTabColor()` | Same as WASM | Same, `ws.get_tab_color()` / `set_tab_color()` |
| Iterative-progress callback | `wb.setIterativeProgress()` | `wb.setIterativeProgress()` | — |
| Log sink | `formulon.setLogSink()` | `formulon.setLogSink()` | — (`formulon.set_log_min_level()` only) |
| Profile, function-catalog and image helpers | Members of `formulon`: `localizeFormula()`, `getLocaleFacts()`, `compareText()`, `getFunctionMetadata()`, `getImageInfo()`, and the rest | Same as WASM | Module functions: `formulon.localize_formula()`, `formulon.get_locale_facts()`, `formulon.compare_text()`, `formulon.get_function_metadata()`, `formulon.get_image_info()`, and the rest |
| Failure type and codes | `FormulonError`, `code` is `StatusCode.InvalidArgument` | Same as WASM | `FormulonError` with subclasses, `code` is `StatusCode.INVALID_ARGUMENT` |
| Formula syntax error | `FormulonError` with `code` 1000-1014 and `parseError` (`{ code, start, end, line, column }`) | Same as WASM | `FormulaSyntaxError` (a `FormulonError` and `InvalidArgumentError`) with `parse_error` (`code`, `start`, `end`, `line`, `column`) |
| Unreadable file | `FormulonError` with an `Io*` `StatusCode` | Same as WASM | `InvalidFileError` |
| Error display name | `ErrorDisplayName[code]` | `ErrorDisplayName[code]` | `ErrorCode.display_name` |
| Index access to a cell | — (`ws.getValue('A1')`) | — | `ws['A1']`, `ws[row, col]`, `ws['A1:B2']` (list of rows), and the same assignments |
| Native value of a `Value` you hold | `formulon.toNative(value)` | `formulon.toNative(value)` | `formulon.to_native(value)` |
| Sheet lookup helpers | `wb.sheet(key)`, `wb.listSheets()`, `for (const ws of wb)` | Same as WASM | `wb[key]`, `len(wb)`, iteration, `in`, plus `wb.sheet(key)` |
| Loading | `Workbook.load(bytes)`: `Uint8Array`, `ArrayBuffer`, typed array | Same as WASM | `Workbook.load(source)`: bytes, path, binary stream |
| Saving XLSB | `wb.save(WorkbookFormat.Xlsb)` | Same as WASM | `wb.save('out.xlsb')`, or `format=` for another extension |
| Enum names | `formulon.enumName(table, value)` | Same as WASM | `formulon.enum_name(table, value)` |
| Execution model | One module instance per `createFormulon()` | Native addon in the process | One WebAssembly instance per process: calls are serialized, memory is not returned, 32-bit address space, a trap makes every workbook unusable; use `multiprocessing` for parallel work |

Cell arguments take either `(row, col)` or an A1 string in all three bindings, rectangles take `'A1:B2'`, collections are read with `list*`, and a table, pivot, conditional-format rule, or protected range is named by number or by name. Argument contracts are the same across the bindings.

Both JS packages check every positional argument before any engine call: a missing required argument, a wrong type, or a primitive or `null` where an object is declared throws `TypeError`, and neither package substitutes defaults for a required one. A validly shaped call that the engine rejects throws `FormulonError`, with `StatusCode.InvalidArgument` (2) for a bad value.

The `@libraz/formulon-native` TypeScript declarations use the same enum types as `@libraz/formulon` (`PivotAxis`, `PivotAggregation`, `PivotSortOrder`, and the rest), so code written against one package's types compiles against the other's.

Python validates `Value` payloads (`ValueError` or `TypeError`) and range-checks integer arguments (`ValueError`); its `FormulonError` subclasses double as `ValueError`, `KeyError`, and `IndexError`.

The C ABI rejects ill-formed UTF-8 with `FM_STATUS_BINDING_UTF8ENCODING_ERROR` (7002) and range-checks index, count, and outline-level arguments; every binding surfaces those statuses.

A C record starts with `uint32_t struct_size` (set with `FM_STRUCT_INIT`) so it can gain fields at its end, and value types are frozen, so a native client built against an older header keeps working. `FM_CHECK_VERSION()` compares the header with the linked library.

The C ABI also adds `fm_get_last_parse_error` for the position of a formula syntax failure, and its pointer-returning functions state `Lifetime: static`, `transient` or `owned (until <destroy fn>)`.

The CLI exposes a fixed subset: `--threads` for parallel recalc, `--iterative`, `eval` against a workbook (`--in`), `dump --range`, and the subcommands listed on the [CLI reference](/api/cli). A formula that does not parse exits `65`.

## When surfaces disagree

If two surfaces produce different values for the same workbook and the same profile, treat it as a bug or a documented compatibility gap. The repository's `make parity-test` runner evaluates shared fixtures through the CLI, the npm WASM package, and the Python wheel, and reports channels that were not built separately from mismatched values. Other differences are operational, such as native threads, copy costs, and the WASM memory ceiling.

## Read next

- [WASM API](/api/wasm) — JavaScript surface.
- [Python API](/api/python) — top-level wrapper.
- [CLI reference](/api/cli) — command surface.
- [Choose a surface](/start/choose-runtime) — decision guide.
- [Symbol index](/api/index-symbols) — every symbol across the surfaces.
