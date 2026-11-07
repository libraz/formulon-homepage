---
description: 'How Formulon separates spreadsheet error values such as #DIV/0! from host failures, and how to handle each one across its bindings.'
---

# Error Model

Spreadsheet errors are **first-class values**. A formula returning `#DIV/0!` did not crash — it produced an error value, and the host API call that retrieved it succeeded. This separation is preserved across every binding.

::: info Glossary: cell error vs host failure
A *cell error* is a value with `kind = Error`. It travels through the binding as data. A *host failure* means the host operation itself failed (bad bytes, missing handle, IO error, internal engine failure) and is reported through a separate channel — a thrown `FormulonError`, a non-zero exit code, or a non-zero `fm_status_t`.
:::

<DiagramLayers
  label="A host call first either succeeds or fails. A failed call goes to the host failure path; a successful call returns a value whose kind is either Error, a cell error value shown inline, or an ordinary value used directly."
  caption="A cell error is data returned by a successful call; only a failed call is a host failure."
  :layers="[
  { title: 'Host API call', nodes: [{ label: 'ws.getValue / wb.recalc / wb.save', note: 'Returns a result or throws' }] },
  { title: 'Did the call fail?', nodes: [
    { label: 'Yes: host failure', note: 'FormulonError · exit code · fm_status_t', tone: 'alt' },
    { label: 'No: read value.kind', note: 'The call itself succeeded' }
  ] },
  { title: 'value.kind', nodes: [
    { label: 'Error', note: '#DIV/0! · #VALUE! · #REF! · … Show inline' },
    { label: 'Number / Text / Bool / …', note: 'Use the value directly' }
  ] }
]" />

Handle a host failure through its channel, then retry or fix the integration. A cell error is data: show it inline and keep going.

| Error | Meaning |
| --- | --- |
| `#DIV/0!` | Division by zero |
| `#VALUE!` | Wrong type or incompatible value |
| `#REF!` | Invalid reference (deleted sheet, broken range) |
| `#NAME?` | Unknown name or function |
| `#NUM!` | Numeric overflow or invalid numeric domain |
| `#N/A` | Value not available |
| `#NULL!` | Range intersection produced empty range |
| `#SPILL!` | Dynamic-array spill conflict |
| `#CALC!` | Engine could not produce a result |
| `#GETTING_DATA` | Asynchronous external lookup in progress |
| `#FIELD!` | Invalid rich-data-type field reference |
| `#BLOCKED!` | Action blocked by workbook or data-type policy |
| `#CONNECT!` | External data connection failure |
| `#EXTERNAL!` | External function or dependency error |
| `#BUSY!` | Operation currently busy (e.g. a real-time-data provider) |
| `#PYTHON!` | Error raised while evaluating a `PY` cell |
| `#UNKNOWN!` | Unrecognized or unmapped error code |

This is the full, wired `ErrorCode` set (`src/value.h`'s `kErrorTable`). The display names are generated from that table and cover all 17 codes, including names that may be preserved from an input workbook: `ErrorDisplayName[code]` in JavaScript (also a member of `formulon`) and `ErrorCode.display_name` in Python, both usable without a workbook. A code outside the table has no name: `ErrorDisplayName[999]` is `undefined` and Python's `ErrorCode(999)` raises `ValueError`. `#PYTHON!` does not mean Formulon executes Python, and `#GETTING_DATA` does not mean it performs a live network lookup.

Bindings should preserve these values instead of converting them into host exceptions unless the host API is reporting an API misuse or IO failure.

The panel below reads that set out of the running engine and runs both channels next to each other: a formula whose error comes back as a value on a call that succeeded, and a `Workbook.load()` given sixteen bytes of noise, which produces no value at all.

<ErrorsDemo />

## Host failure paths

| Surface | Host failure path |
| --- | --- |
| WASM, Native Node | `FormulonError` thrown by the call; `code` is a `StatusCode`, `message` and `context` describe it |
| Python | `FormulonError` raised by the call; `code` is a `StatusCode`, `message` and `context` describe it |
| CLI | non-zero exit code and diagnostic on stderr |
| C ABI | non-zero `fm_status_t` plus `fm_last_error_message()` / `fm_last_error_context()` |
| MCP | MCP error response with structured payload |

A lookup by natural key that finds nothing and is documented to return `null` (`getDefinedName`, `getComment`, `parseReference`) does not throw. A call that names a table, pivot, conditional-format rule, protected range or drawing object that is not there (`removeTable('Missing')`, `removeDrawing(id)`, `ws.chart(id)`) throws `StatusCode.NotFound`, and a number past the end of a list throws `IndexOutOfRange`.

The Python exceptions are subclasses of `FormulonError`, chosen by `code`. Each subclass also derives from a builtin, so a generic `except` clause catches the matching failure:

| Exception | Raised for | Also a |
| --- | --- | --- |
| `InvalidArgumentError` | `StatusCode.INVALID_ARGUMENT` | `ValueError` |
| `NotFoundError` | `NOT_FOUND`, `EVAL_LAMBDA_NOT_FOUND`, `PIVOT_FIELD_NOT_FOUND` | `KeyError` |
| `IndexOutOfRangeError` | `SHEET_INDEX_OUT_OF_RANGE`, `INDEX_OUT_OF_RANGE` | `IndexError` |
| `WorkbookClosedError` | `BINDING_INVALID_HANDLE`, any use after `close()` | `ValueError` |

Every other status raises `FormulonError` itself, for example `PARSER_UNEXPECTED_TOKEN` from `set_formula` or `IO_ZIP_CORRUPT` from `Workbook.load`. `str(e)` is the message followed by `[context]` when the context is not empty. In JavaScript, `FormulonError` is a single class: compare `e.code` with `StatusCode.*`, and use `formulon.getStatusName(code)` for the name.

## Binding argument validation

The WASM and Native Node JavaScript bindings check every positional argument before any engine call, identically on both packages. A missing required argument, a value of the wrong type, and a primitive or `null` where an object is declared raise `TypeError`; a non-finite, fractional, or out-of-range integer raises `RangeError`. Neither package substitutes `0`, `""`, `false`, or an empty object for a missing argument. The checks cover nested records as well and run before a workbook mutation. Positional 64-bit cursor and offset arguments are limited to `Number.MAX_SAFE_INTEGER`; omitted or nullish optional fields keep their declared defaults. A string field holding a lone UTF-16 surrogate is stored with U+FFFD in its place.

A callback argument that is not a function, such as the one given to `setIterativeProgress`, raises `TypeError`. An argument of the right type that the engine rejects, such as an outline level above 7, throws `FormulonError` with `StatusCode.InvalidArgument` (2) on both JavaScript packages. Python raises `ValueError` for an integer that is fractional or out of range, and `Value` raises `ValueError` or `TypeError` when its payload does not match its kind.

Byte inputs such as `Workbook.load` and image APIs require a `Uint8Array`. A Node `Buffer` qualifies because it is a `Uint8Array`; a string does not. Nested string fields accept a JavaScript string or a one-byte buffer, including a `Buffer` on Native Node. A rejected binding input (`TypeError`, `RangeError`) is separate from a `FormulonError` and from Excel cell-error values.

## Statuses returned by argument and structure checks

These are the `code` of the thrown `FormulonError`, written as `StatusCode` members. Python spells them in upper snake case (`StatusCode.INVALID_ARGUMENT`).

| Status | Returned when |
| --- | --- |
| `InvalidArgument` (2) | A count or outline level (above 7) is out of range, the only visible sheet would be hidden, an A1 address passed to a sheet handle carries a sheet name, spans more than one cell, or is not an address, a block read exceeds 4,194,304 cells, or a conditional-format rule is added with an id the sheet already uses. |
| `IndexOutOfRange` (5054) | An index into a collection, such as an `xf_index` outside the cell-XF table, is past its end. |
| `SheetIndexOutOfRange` (5050) | A sheet index is past the last sheet. |
| `CannotRemoveLastSheet` (5052) | The only sheet would be removed. |
| `PreconditionFailed` (9) | A row or column insert or delete cuts through a data table, a legacy array block, or a PivotTable, or would push one of them or a table past the grid edge; a cell write targets a data table's result range. |
| `InvalidSheetName` (5051) | A sheet name is empty, too long, contains a forbidden character, begins or ends with an apostrophe, or collides with another name under case folding; under `win-*` profiles, `History` in any case. |
| `IoSheetCorrupt` (5012) | A loaded `.xlsx` or `.xlsb` carries a sheet name that begins or ends with an apostrophe. |
| `IoFileTooLarge` (5002) | A size read from a file exceeds its load bound, such as a pivot cache above 2^25 record slots. |
| `GraphRecalcReentrant` (4005) | A `Workbook` method is called from its own iterative progress callback; the JS packages throw it as a `FormulonError` and change nothing. |
| `BindingUtf8EncodingError` (7002) | A C ABI text argument is not well-formed UTF-8. |

## Formula text entry paths

Malformed formula text has different outcomes depending on where it enters the engine. Keep these paths separate when reporting an error:

| Entry path | Result | Workbook mutation |
| --- | --- | --- |
| `ws.setFormula()` / `ws.set_formula()` | Thrown `FormulonError` with `StatusCode.ParserUnexpectedToken` (1000) | The existing cell formula and cached value remain unchanged. |
| Imported workbook containing malformed stored formula text | The stored text is retained; after `recalc()`, the cell evaluates to `#NAME?` | Loading preserves the workbook record so it can be inspected or rewritten. |
| `ws.evaluateFormula()` / `formulon.evaluateFormula()` / `formulon.evaluate_formula()` | A returned `Value` of kind `Error` holding `#NAME?`; the call does not throw | Read-only; no cell or dependency graph is changed. |

A formula that nests more than 65 function calls is refused as Excel refuses it, with the parse diagnostic `NestedFormulaTooDeep`; the setter throws `ParserUnexpectedToken` and the cell keeps its previous formula. Up to 256 grouping parentheses and 1024 unary signs parse and evaluate.

For example, `=SUM(` is rejected by a strict formula setter, which throws `FormulonError` with `StatusCode.ParserUnexpectedToken`. The same malformed text can be retained when it arrives in an imported file, and an ad-hoc evaluation reports the cell error `#NAME?`; neither case should be converted into a generic host exception. The setter failure is a host-side failure because the requested mutation did not happen, while `#NAME?` is a cell value returned by the imported or ad-hoc evaluation path.

The setter, imported-formula, and ad-hoc cases are covered by `tests/c_api/formulon_c_formula_entry_test.cpp` and the evaluator in `src/eval/adhoc_eval.cpp` in the Formulon source tree.

## C ABI value kinds

| Kind | Meaning |
| --- | --- |
| `FM_VAL_BLANK` | Blank cell |
| `FM_VAL_NUMBER` | IEEE-754 double |
| `FM_VAL_BOOL` | Boolean |
| `FM_VAL_TEXT` | UTF-8 workbook-owned text view |
| `FM_VAL_ERROR` | Excel error code ordinal |
| `FM_VAL_ARRAY` | Reserved payload |
| `FM_VAL_REF` | Reserved payload |
| `FM_VAL_LAMBDA` | Reserved payload |

## Handling pattern

A host failure throws, so the `try` covers the call; a cell error comes back as a value, so the branch on `kind` handles it.

::: code-group

```ts [WASM]
import createFormulon, { FormulonError } from '@libraz/formulon'

const formulon = await createFormulon()
const wb = formulon.Workbook.createDefault()
try {
  const ws = wb.sheet(0)
  ws.setFormula('A1', '=1/0')
  wb.recalc()

  const value = ws.getValue('A1')
  if (value.kind === formulon.ValueKind.Error) {
    // cell error: surface it to the user, do not throw.
    console.log(formulon.ErrorDisplayName[value.errorCode]) // #DIV/0!
  } else if (value.kind === formulon.ValueKind.Number) {
    console.log(value.number)
  }
} catch (e) {
  // host failure: the call itself did not complete.
  if (!(e instanceof FormulonError)) throw e
  console.error(formulon.getStatusName(e.code), e.message)
} finally {
  wb.dispose()
}
```

```ts [Native Node]
import createFormulon from './packages/npm-native/dist/index.mjs'

const formulon = await createFormulon()
const wb = formulon.Workbook.createDefault()
try {
  const ws = wb.sheet(0)
  ws.setFormula('A1', '=1/0')
  wb.recalc()

  const value = ws.getValue('A1')
  if (value.kind === formulon.ValueKind.Error) {
    console.log(formulon.ErrorDisplayName[value.errorCode]) // #DIV/0!
  }
} finally {
  wb.dispose()
}
```

```python [Python]
from formulon import FormulonError, ValueKind, Workbook

with Workbook.create_default() as wb:
    ws = wb[0]
    try:
        ws.set_formula("A1", "=1/0")
        wb.recalc()
        v = ws.get_value("A1")
    except FormulonError as e:
        # host failure: the call itself did not complete.
        print(e.code.name, e.message)
    else:
        if v.kind is ValueKind.ERROR:
            # cell error: surface it to the user, do not raise.
            print(v.error_code.display_name)  # #DIV/0!
        elif v.kind is ValueKind.NUMBER:
            print(v.number)
```

:::

## Read next

- [Formula engine](/workbook/formula-engine) — how errors propagate.
- [Troubleshooting](/start/troubleshooting) — common host failures.
