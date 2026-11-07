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
| Python | broad workbook API | `wasmtime`-backed wrapper; `with` block releases the workbook |
| CLI | focused tools | `eval`, `recalc`, `dump`, `paginate` |
| Native Node | WASM method set, native binary | Same API, errors, and value semantics as WASM, plus the rows marked below |
| C ABI | binding contract | Every entry point the other surfaces wrap |
| MCP | agent-facing surface | Built on top of WASM; allowlisted method dispatch |
| `formulon-cell` | UI kit | Embeddable spreadsheet surface with TypeScript, React, and Vue entrypoints |

## Method differences

The three library bindings share the workbook model, the `Workbook` / `Sheet` split, the handle classes (`Table`, `Pivot`, `PivotCache`, `Drawing` with `Picture`, `Chart`, `Shape` and `Slicer`), geometry, themes and styles, typed AutoFilters, tables, validation, comments, images, PivotTables, print settings, and profile helpers. Names are given as `wb.` (`Workbook`), `ws.` (`Sheet`), `formulon.` (module or package object), and a lower-case variable for a handle (`pivot.`, `chart.`, `table.`). These are the rows where they differ:

| Capability | WASM | Native Node | Python |
| --- | --- | --- | --- |
| Release a workbook | `wb.dispose()` or a `using` declaration; throws `TypeError` during an active method call | `wb.dispose()` or a `using` declaration; throws `TypeError` during an active method call | `wb.close()` or a `with` block |
| Memory estimate | — | `wb.getMemoryUsage()` | `wb.get_memory_usage()` |
| Parallel recalc | `wb.recalcParallel()`; workers only on `@libraz/formulon/threads` | `wb.recalcParallel()` | — |
| Scalar read-only evaluation | `ws.evaluateFormula()` | `ws.evaluateFormula()` | `ws.evaluate_formula()` |
| Iterative-progress callback | `wb.setIterativeProgress()` | `wb.setIterativeProgress()` | — |
| Log sink | `formulon.setLogSink()` | `formulon.setLogSink()` | — (`formulon.set_log_min_level()` only) |
| Profile, function-catalog and image helpers | Members of `formulon`: `localizeFormula()`, `getLocaleFacts()`, `compareText()`, `getFunctionMetadata()`, `getImageInfo()`, and the rest | Same as WASM | Module functions: `formulon.localize_formula()`, `formulon.get_locale_facts()`, `formulon.compare_text()`, `formulon.get_function_metadata()`, `formulon.get_image_info()`, and the rest |
| Failure type and codes | `FormulonError`, `code` is `StatusCode.InvalidArgument` | Same as WASM | `FormulonError` with subclasses, `code` is `StatusCode.INVALID_ARGUMENT` |
| Error display name | `ErrorDisplayName[code]` | `ErrorDisplayName[code]` | `ErrorCode.display_name` |
| Index access to a cell | — (`ws.getValue('A1')`) | — | `ws['A1']`, `ws[row, col]`, and the same assignments |
| Native value of a `Value` | `formulon.toNative(value)` | `formulon.toNative(value)` | `value.to_python()`, `ws['A1']` |
| Sheet lookup helpers | `wb.sheet(key)`, `wb.listSheets()` | Same as WASM | `wb[key]`, `len(wb)`, iteration, `in`, plus `wb.sheet(key)` |

Cell arguments take either `(row, col)` or an A1 string in all three bindings, rectangles take `'A1:B2'`, collections are read with `list*`, and a table, pivot, conditional-format rule, or protected range is named by number or by name. Argument contracts are the same across the bindings. Both JS packages check every positional argument before any engine call: a missing argument, a wrong type, or a primitive or `null` where an object is declared throws `TypeError`, and neither package substitutes defaults. A validly shaped call that the engine rejects throws `FormulonError`, with `StatusCode.InvalidArgument` (2) for a bad value. The `@libraz/formulon-native` TypeScript declarations use the same enum types as `@libraz/formulon` (`PivotAxis`, `PivotAggregation`, `PivotSortOrder`, and the rest), so code written against one package's types compiles against the other's. Python validates `Value` payloads (`ValueError` or `TypeError`) and range-checks integer arguments (`ValueError`); its `FormulonError` subclasses double as `ValueError`, `KeyError`, and `IndexError`. The C ABI rejects ill-formed UTF-8 with `FM_STATUS_BINDING_UTF8ENCODING_ERROR` (7002) and range-checks index, count, and outline-level arguments; every binding surfaces those statuses. Public C records have fixed layouts, so a native client must be recompiled against the header it links.

The CLI exposes a fixed subset: `--threads` for parallel recalc, `--iterative`, and the four subcommands.

## When surfaces disagree

If two surfaces produce different values for the same workbook and the same profile, treat it as a bug or a documented compatibility gap. The repository's `make parity-test` runner evaluates shared fixtures through the CLI, the npm WASM package, and the Python wheel, and reports channels that were not built separately from mismatched values. Other differences are operational, such as native threads, copy costs, and the WASM memory ceiling.

## Read next

- [WASM API](/api/wasm) — JavaScript surface.
- [Python API](/api/python) — top-level wrapper.
- [CLI reference](/api/cli) — command surface.
- [Choose a surface](/start/choose-runtime) — decision guide.
