---
description: 'What the Formulon bindings do and do not do: they translate host types and call the C ABI, while calculation and locale behavior stay in the core.'
---

# Bindings

Bindings expose workbook operations to host environments while keeping calculation in the core. Each binding adapts host types and operations, then calls the C ABI.

::: info Glossary: binding
A thin per-host layer that translates host types (`Uint8Array`, `bytes`, `bytearray`, byte pointer + length) into engine inputs and engine outputs back into host types. Bindings do not implement formula semantics — they shape data and manage lifetimes.
:::

<DiagramLayers
  label="Host types enter through the bindings (WASM, Native Node, Python, CLI, MCP), which all call the C ABI in front of the C++17 core."
  caption="A binding only translates host types and lifetimes; calculation always happens in the core behind the C ABI."
  :layers="[
  { title: 'Host types', nodes: [
    { label: 'Uint8Array / Buffer', note: 'WASM, Native Node' },
    { label: 'bytes / bytearray', note: 'Python' },
    { label: 'Byte pointer + length', note: 'C ABI input' },
    { label: 'JSON inputs', note: 'MCP tools' }
  ] },
  { title: 'Bindings', nodes: [
    { label: 'WASM', note: 'Serial and pthread entries' },
    { label: '@libraz/formulon-native', note: 'Built from source, not on npm' },
    { label: 'Python', note: 'Context manager, bytes' },
    { label: 'CLI', note: 'argv, stdio, exit codes' },
    { label: 'MCP', note: 'JSON in and out, sessions' }
  ] },
  { title: 'Boundary', nodes: [{ label: 'C ABI', note: 'The compatibility boundary' }] },
  { title: 'Core', nodes: [{ label: 'C++17 core', note: 'Parser, evaluator, calc graph, file IO' }] }
]" />

## Responsibilities

- Convert host buffers to workbook bytes accepted by the C ABI.
- Manage workbook handles and lifetimes (`dispose()` in WASM, context manager in Python, `dispose()` plus GC fallback in Native Node, CLI process lifetime, MCP session lifetime).
- Convert spreadsheet values to host values (native numbers, strings, `ExcelError`, dates, colours), keeping the tagged `Value` available so cell errors remain values rather than exceptions.
- Surface calculation and IO errors without losing spreadsheet error values.
- Accept an A1 string or `(row, col)` for every cell argument and `'A1:B2'` for every rectangle, read every collection with one `list*` method, and resolve a table, pivot, rule or protected-range name to its index. These conveniences live in the binding facade; the C ABI keeps numeric indexes.
- Expose the function and structural API documented under [API](/api/) per host.

Locale behavior stays in the core. The C ABI and the JS/Python bindings pass full Excel profile ids (`ProfileId`) for profile selection, function-name translation, formula localization, and locale facts. Human-readable function metadata remains a host concern and is locale-invariant in the engine catalog.

## Non-responsibilities

Bindings should not:

- implement formula semantics (the parser / evaluator lives in the core),
- duplicate workbook parsing (the OOXML / XLSB readers live in the core),
- add profile-specific behavior (profiles are workbook state, set through the C ABI),
- introduce a separate dirty-set, dependency graph, or recalc scheduler (all of those belong to the core).

::: warning Don't reimplement Excel in the binding
If a binding is tempted to special-case a function result or coerce a value differently than the core, the right fix is in the core: add the case to the evaluator, add an oracle golden, and let every binding pick up the change at once. Per-binding patches drift fast.
:::

The npm WASM binding publishes a single-threaded `@libraz/formulon` entry and a pthread `@libraz/formulon/threads` entry. They share the C ABI, workbook API, and TypeScript declarations; only the pthread entry supports worker-based parallel recalculation.

## What this looks like in practice

| Binding | Host idioms it handles | What it never touches |
| --- | --- | --- |
| WASM | `ArrayBuffer` and typed arrays, native value reads, `ExcelError`, `FormulonError` failures, async module factory, serial or pthread entry selection | Function semantics, file parsing, calculation graph |
| Native Node | N-API `Buffer`, native value reads, sync API shape, `dispose()` and `getMemoryUsage()` | Function semantics, file parsing, calculation graph |
| Python | `bytes`, context manager, `FormulonError`, native value reads, `ExcelError`, `FormulaSyntaxError` | Function semantics, file parsing, calculation graph |
| CLI | `argv`, stdin / stdout / stderr, exit codes | Function semantics, file parsing, calculation graph |
| MCP | JSON inputs / outputs, session map, dispatch to the engine methods it declares | Function semantics, file parsing, calculation graph |

## Value contract

Every binding follows the same contract at the value boundary. The JavaScript packages and Python share one shape; the C ABI is the tagged form underneath.

| Topic | JavaScript (WASM, Native Node) | Python | C ABI |
| --- | --- | --- | --- |
| Reads | `getValue`, `getValues`, `evaluateFormula` return `null`, number, boolean, string, `ExcelError` or a 2-D array | `ws["A1"]`, `get_value`, `evaluate_formula` return the same shapes; numbers are `float` | `fm_value_t` with a `kind` |
| Tagged reads | `getTypedValue`, `evaluateTypedFormula` return a `Value` | `get_typed_value`, `evaluate_typed_formula` | the `fm_value_t` itself |
| Excel error | `ExcelError` with `code` and `toString()` | `ExcelError` with `code` and `str()` | `FM_VALUE_KIND_ERROR` with the code ordinal |
| Dates | `setValue(cell, new Date(...))` stores a serial (local components, date1904 honored); `getDate(cell)` reads a `Date` back | `date`, `datetime` and `time` store serials; `get_date` reads a `datetime` back | serial numbers only |
| Colours | input `ColorInput` (`'#RRGGBB'`, `'#AARRGGBB'` or `Color`); output `Color { kind, argb, theme, tint, indexed }` with `argb` as an AARRGGBB number | same shape | `fm_color_t` |
| Part-level members | `wb.ooxml.*`, `ws.ooxml.*` (fonts, fills, borders, number formats, XF indexes, XML fragments) | `wb.ooxml.*`, `ws.ooxml.*` | the part-level functions with numeric indexes |
| Formula that does not parse | `FormulonError` with a parser status and `parseError` | `FormulaSyntaxError` with `parse_error` (a `ParseError`) | a parser status; `fm_get_last_parse_error` |
| Input bytes | `ArrayBuffer` or a typed array | `bytes`-like | byte pointer + length |
| Records | plain objects; extra positional arguments throw `TypeError` | keyword and positional arguments | a record starting with `uint32_t struct_size`, set with `FM_STRUCT_INIT(T)` |

A read recalculates dirty cells first when the calc mode is Auto, so a binding does not call `recalc()` before reading. Under manual calc mode a read returns the cached value. The C ABI read functions therefore can return `FM_STATUS_GRAPH_*` statuses.

`struct_size` lets a record grow without breaking a caller: a size below the first layout returns `FM_STATUS_INVALID_ARGUMENT`, and a larger size is read as far as the library knows the fields. Value types (rectangles, values, colours, style records, chart parts) are frozen. `FM_CHECK_VERSION()` compares the header a program was built against with the library it loaded. Every function that returns a pointer documents its lifetime as `static`, `transient`, or `owned (until <destroy function>)`. The JavaScript and Python bindings fill `struct_size` themselves.

## Read next

- [Architecture](/development/architecture) — the binding layer in context.
- [C++ core](/development/core) — what the bindings are calling into.
- [Surface matrix](/api/surfaces) — what each binding exposes today.
