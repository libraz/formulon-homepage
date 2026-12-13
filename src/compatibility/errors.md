---
description: 'How Formulon separates spreadsheet error values such as #DIV/0! from host failures, and how to handle each one across its bindings.'
---

# Error Model

Spreadsheet errors are **first-class values**. A formula returning `#DIV/0!` did not crash — it produced an error value, and the host API call that retrieved it succeeded. This separation is preserved across every binding.

<CellFeatureDemo feature="error-values" />

::: info Glossary: cell error vs host failure
A *cell error* is an `ExcelError` value (a value with `kind = Error` in the tagged form). It travels through the binding as data. A *host failure* means the host operation itself failed (bad bytes, missing handle, IO error, internal engine failure) and is reported through a separate channel — a thrown `FormulonError`, a non-zero exit code, or a non-zero `fm_status_t`.
:::

<DiagramLayers
  label="A host call first either succeeds or fails. A failed call goes to the host failure path; a successful call returns a value whose kind is either Error, a cell error value shown inline, or an ordinary value used directly."
  caption="A cell error is data returned by a successful call; only a failed call is a host failure."
  :layers="[
  { title: 'Host API call', nodes: [{ label: 'ws.getValue / wb.recalc / wb.save', note: 'Returns a result or throws' }] },
  { title: 'Did the call fail?', nodes: [
    { label: 'Yes: host failure', note: 'FormulonError · exit code · fm_status_t', tone: 'alt' },
    { label: 'No: check the value', note: 'The call itself succeeded' }
  ] },
  { title: 'The returned value', nodes: [
    { label: 'ExcelError', note: '#DIV/0! · #VALUE! · #REF! · … Show inline' },
    { label: 'null / number / boolean / string / array', note: 'Use the value directly' }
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
| `#BUSY!` | Operation currently busy (e.g. a real-time-data provider); a cell calling an asynchronous or streaming [host function](/tasks/host-functions) reads it until a recalculation publishes the result |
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
| Python | `FormulonError` (or one of its subclasses) raised by the call; `code` is a `StatusCode`, `message` and `context` describe it |
| CLI | non-zero exit code and diagnostic on stderr |
| C ABI | non-zero `fm_status_t` plus `fm_get_last_error_message()` / `fm_get_last_error_context()` |
| MCP | tool error whose text is `<StatusName>: <message> (<context>)`, followed by a JSON item with `code`, `message` and `context` ([MCP workflow](/mcp/workflow)) |

### Missing and conflicting objects {#missing-and-conflicting-objects}

- A lookup by natural key that finds nothing and is documented to return `null` (`getDefinedName`, `getComment`, `parseReference`) does not throw.
- A call that names a table, pivot, conditional-format rule, protected range or drawing object that is not there (`removeTable('Missing')`, `removeDrawing(id)`, `ws.chart(id)`) throws `StatusCode.NotFound`, and a number past the end of a list throws `IndexOutOfRange`.
- Creating something under a name or id that is already taken throws `StatusCode.AlreadyExists` (Python `AlreadyExistsError`).
- A refusal that depends on the workbook's state throws `StatusCode.PreconditionFailed`; Python raises that as `FormulonError` with `code == StatusCode.PRECONDITION_FAILED`.

### Python exceptions {#python-exceptions}

The Python exceptions are subclasses of `FormulonError`, chosen by `code`. Each subclass also derives from a builtin, so a generic `except` clause catches the matching failure:

| Exception | Raised for | Also a |
| --- | --- | --- |
| `InvalidArgumentError` | `StatusCode.INVALID_ARGUMENT` | `ValueError` |
| `AlreadyExistsError` | `StatusCode.ALREADY_EXISTS` | `ValueError` |
| `NotFoundError` | `StatusCode.NOT_FOUND` | `KeyError` |
| `IndexOutOfRangeError` | `SHEET_INDEX_OUT_OF_RANGE`, `INDEX_OUT_OF_RANGE` | `IndexError` |
| `WorkbookClosedError` | `BINDING_INVALID_HANDLE`, any use after `close()` | `ValueError` |
| `FormulaSyntaxError` | a parser status, 1000 to 1014 (`PARSER_UNEXPECTED_TOKEN` and the rest); not an `InvalidArgumentError` | `ValueError` |
| `InvalidFileError` | the bytes cannot be opened as a workbook package: `IO_ZIP_CORRUPT`, `IO_ZIP_BOMB`, `IO_ZIP_SLIP`, `IO_XML_*`, `IO_RELATIONSHIP_BROKEN`, `IO_CONTENT_TYPE_INVALID`, `IO_SHEET_CORRUPT`, `IO_XLSB_*` record and part corruption; an `IoError` | `ValueError` |
| `IoError` | any other I/O status (5000 to 5999), such as `IO_IMAGE_UNSUPPORTED`, and the save refusals `IO_WRITE_FAILED`, `IO_XLSB_RETAINED_PART_STALE` and `IO_FEATURE_NOT_WRITABLE` | none |
| `EvaluationError`, `FunctionError`, `RecalcError`, `SecurityError`, `BindingError`, `PivotError`, `PrintError` | a status in the range of that name that has no narrower class | none |

- A status without a narrower class raises the class of its range. A status outside every range raises `FormulonError` itself.
- Host code can build one with `FormulonError(code, message="", context="", parse_error=None)`, which returns the same subclass the engine would raise for that `code`.
- `FormulaSyntaxError` is the exception a failed `ws["A1"] = "=SUM("` or `set_formula` raises, and `Workbook.load` raises `InvalidFileError` for a corrupt archive.
- `str(e)` is `[CODE_NAME] message` (for example `[INVALID_ARGUMENT] unknown function`); the structured details are in `e.context`.
- In JavaScript, `FormulonError` is a single class: compare `e.code` with `StatusCode.*`, and use `formulon.enumName(formulon.StatusCode, code)` for the name (`'InvalidArgument'`).

## Binding argument validation

The WASM and Native Node JavaScript bindings check every positional argument before any engine call, identically on both packages.

- A missing required argument, a value of the wrong type, and a primitive, an array or `null` where an object is declared raise `TypeError`, except that a `null` options argument means no options.
- A non-finite, fractional, or out-of-range integer raises `RangeError`.
- A negative or past-the-end position raises `FormulonError` with `StatusCode.IndexOutOfRange` (`StatusCode.SheetIndexOutOfRange` for a sheet index), and a negative coordinate or quantity (a row, a column, a count, a length) raises `StatusCode.InvalidArgument`.
- Neither package substitutes `0`, `""`, `false`, or an empty object for a missing argument.
- The checks cover nested records as well and run before a workbook mutation.
- Positional 64-bit cursor and offset arguments are limited to `Number.MAX_SAFE_INTEGER`; omitted or nullish optional fields keep their declared defaults.
- A string holding a lone UTF-16 surrogate, as an argument or a field, is refused with `StatusCode.BindingUtf8EncodingError` and changes nothing.

### Callbacks and engine rejections {#callbacks-and-engine-rejections}

- A callback argument that is not a function, such as the one given to `setIterativeProgress`, raises `TypeError`.
- An argument of the right type that the engine rejects, such as an outline level above 7, throws `FormulonError` with `StatusCode.InvalidArgument` (2) on both JavaScript packages.
- Python applies the same rule to integers: a `float` or a `bool` where an integer is expected raises `TypeError`; a negative position raises `IndexOutOfRangeError`, a negative coordinate or quantity raises `InvalidArgumentError`, and an integer wider than the parameter raises `ValueError`.
- `Value` raises `ValueError` or `TypeError` when its payload does not match its kind.

### Byte, string and range inputs {#byte-string-range-inputs}

- Byte inputs such as `Workbook.load` and image APIs accept an `ArrayBuffer` or any typed array (a Node `Buffer` is a `Uint8Array`); anything else, a string included, raises `TypeError` naming the method, the parameter and the type received, and a `Blob` is read first with `await blob.arrayBuffer()`.
- A string argument or field, nested ones included, takes a JavaScript string only: an `ArrayBuffer` or a typed array raises `TypeError` (`Sheet.setText text must be a string`).
- A range argument that is neither an A1 string nor a `CellRect` raises `TypeError` in every binding (`Sheet.listShowPhoneticCells range must be a CellRect or an A1 string`).
- A rejected binding input (`TypeError`, `RangeError`) is separate from a `FormulonError` and from Excel cell-error values.

## Statuses returned by argument and structure checks

These are the `code` of the thrown `FormulonError`, written as `StatusCode` members. Python spells them in upper snake case (`StatusCode.INVALID_ARGUMENT`).

| Status | Returned when |
| --- | --- |
| `InvalidArgument` (2) | A count or outline level (above 7) is out of range, a negative row, column, count or length, an A1 address passed to a sheet handle carries a sheet name, spans more than one cell, or is not an address, a conditional-format rule is added with an id the sheet already uses, or a chart series has more points than an Excel column holds. |
| `IndexOutOfRange` (13) | An index into a collection, such as an `xf_index` outside the cell-XF table or a `remapRangeXfs` target, is past its end. |
| `SheetIndexOutOfRange` (10) | A sheet index is past the last sheet. |
| `AlreadyExists` (7) | A sheet, defined name, table, table style, cell style, person, threaded comment, slicer, protected range, pivot cache id, pivot field or pivot item takes a name or id that is already in use. |
| `PreconditionFailed` (9) | The last sheet or the only visible sheet would be removed or hidden, a hidden sheet would become the active one, a table range or a new PivotTable's range overlaps another object, a PivotTable is moved onto another one, a pivot cache that a PivotTable uses would be removed; a row or column insert or delete cuts through a data table, a legacy array block, or a PivotTable, or would push one of them or a table past the grid edge; a cell write targets a data table's result range. |
| `InvalidSheetName` (11) | A sheet name is empty, too long, contains a forbidden character, or begins or ends with an apostrophe; under `win-*` profiles, `History` in any case. |
| `IoSheetCorrupt` (5012) | A loaded `.xlsx` or `.xlsb` carries a sheet name that begins or ends with an apostrophe. |
| `IoFeatureNotWritable` (5028) | An `.xlsb` save meets a feature the XLSB writer cannot write, a save to the other format meets rich-value metadata kept as stored that does not convert while a cell names it, or `setCellPicture` is called on a workbook that keeps its rich values as stored. Nothing is written; the error's `context` names the feature with `kind=` and, for a sheet-scoped one, the sheet with `sheet_index=`. |
| `SecurityResourceLimit` (6005) | An engine ceiling that is not an Excel limit is exceeded: a file over a [load limit](/compatibility/file-format-support#load-limits), such as an oversized part, too many parts or a pivot cache above 2^25 record slots, or a range-formatting call (`setRangeXfIndex`, `remapRangeXfs`, `setHyperlink`, `removeHyperlink`, `clearHyperlinks`) over 134,217,728 cells that is not a whole row or column. The context leads with `part=<name> requested=<n> limit=<n>` (`part=styled_range_cells requested=135266175 limit=134217728` for a styled range); the message is prose. [Engine ceilings](#engine-ceilings) lists the parts. Python raises `SecurityError`. The status 5002 is retired and never reused. |
| `GraphRecalcReentrant` (4005) | A workbook method is called from a callback that runs inside a calculation: an iterative progress callback or a [host function](/tasks/host-functions) callback, where `hasPendingHostCalls()` is the only method allowed. The call changes nothing. The JS packages throw it as a `FormulonError` and Python raises `RecalcError`. In C, an edit made from such a callback is refused with it before anything is applied, in every calculation mode. |
| `BindingUtf8EncodingError` (7002) | A C ABI text argument is not well-formed UTF-8. |

### Engine ceilings {#engine-ceilings}

Every engine ceiling that is not an Excel limit fails with `SecurityResourceLimit` (6005; Python `SecurityError`), and the error context leads with `part=<name> requested=<n> limit=<n>`:

| `part` | Ceiling |
| --- | --- |
| `sheets` | Adding or copying a sheet past 65,535 sheets |
| `styled_range_cells` | A range-formatting call over 134,217,728 cells that is not a whole row or column |
| `values_range` | `getValues` or `getTypedValues` over 4,194,304 cells |
| `ranges` | More than 16,384 ranges in one call; zero ranges is `InvalidArgument` |
| `threads` | A thread count above 8; a negative count is `InvalidArgument` |
| `print_pages` | A page grid over 2^24 pages |
| `pivot_result_cells` | A PivotTable result over its cell limit |
| `image_bytes` | A picture over 32 MiB |
| `location_path` | A workbook location path over 1,024 bytes |
| `sparkline_items` | A sparkline group of more than 65,536 sparklines |
| `array_cells` | A legacy array formula over more than 10,000,000 cells |
| `array_elements` | An `.xlsb` array constant of more than 65,536 elements, on load |
| `gradient_stops` | More than 1,024 gradient stops in a fill, written or loaded; a load fails rather than drop stops |
| `page_setup_xml`, `page_margins_xml`, `print_options_xml`, `header_footer_xml`, `sheet_pr_xml` | A raw print-settings XML fragment over its size limit |
| `zip_parts`, `zip_total_bytes` | A file, or a drawing edit, whose package would exceed the reader's part or size limits |

An array formula or dynamic array past its cell budget fails the same way when a file loads. Excel's own limits stay `InvalidArgument` with the same context keys: `manual_breaks` (more than 1,026 manual page breaks on an axis), `chart_points` (a chart series past an Excel column's rows), `pivot_field_items` (more than 1,048,576 items in a numeric pivot group; a refresh that rebuilds the group fails with `PreconditionFailed`), and a slicer column count past 20,000. The compression-ratio check keeps `IoZipBomb` with the key `zip_entry_ratio`.

## Formula syntax errors

A formula that does not parse is a host failure, not a cell value: the call throws and changes nothing. This holds wherever the formula enters: `setFormula`, a `setValue` / `setValues` / `ws[...] =` string that starts with `=`, `evaluateFormula`, a defined name, a conditional-format or validation formula, a table column formula, a pivot calculated field or item, and `parseReference` on bad text.

| Surface | Thrown | Fields |
| --- | --- | --- |
| JavaScript | `FormulonError` | `code` is a parser status, 1000 to 1014; `parseError` is `{ code, start, end, line, column }` |
| Python | `FormulaSyntaxError` (a `FormulonError` and a `ValueError`) | `code`, and `parse_error`, a `ParseError` with `code`, `start`, `end`, `line`, `column` |
| CLI | exit 65 | `formulon: eval: <message> at <line>:<column>` on stderr |
| C ABI | a parser status | `fm_get_last_parse_error(int32_t* out_present, fm_parse_error_info_t*)` fills the position |

- `parseError.code` is a `ParseErrorCode` (`UnexpectedEof`, `ExpectedCloseParen`, `NestedFormulaTooDeep`, and the rest); `enumName(ParseErrorCode, code)` (Python `enum_name`) gives the name.
- `start` and `end` are UTF-16 offsets into the text you passed, `end` exclusive; `line` and `column` are 1-based.
- A failure that cannot be placed covers the whole text.
- For a record argument, `context` names the field (`field=formula2`).
- In Python `parse_error` is `None` when the engine recorded no position.

`#NAME?` is only for a well-formed formula that names something unknown, such as `=NOSUCH(1)`. A string that is only `=` is a syntax error, and `+`, `-`, `@` and the fullwidth `＝` do not start a formula. Enter untrusted text with `ws.setText(cell, text)` (Python `set_text`), which always stores text.

| Entry path | Result | Workbook mutation |
| --- | --- | --- |
| `ws.setFormula()` / `ws.set_formula()` and a `=` string passed to a value setter | Thrown syntax error | The existing cell formula and cached value remain unchanged. |
| `formulon.evaluateFormula()` / `ws.evaluateFormula()` | Thrown syntax error for malformed text; a well-formed formula naming an unknown function returns `#NAME?` as an `ExcelError` | Read-only; no cell or dependency graph is changed. |
| Imported workbook containing malformed stored formula text | The stored text is retained; the cell evaluates to `#NAME?` | Loading preserves the workbook record so it can be inspected or rewritten. |

A formula that nests more than 65 function calls is refused as Excel refuses it, with the parse error code `NestedFormulaTooDeep`; the cell keeps its previous formula. Up to 256 grouping parentheses and 1024 unary signs parse and evaluate.

For example, `=SUM(` throws with `parseError.code` `UnexpectedEof` at offset 5, while the same text inside an imported file is kept and evaluates to `#NAME?`. A syntax error derived from a file does not throw on load. The thrown case is a host failure because the requested mutation did not happen.

The entry cases are covered by `tests/c_api/formulon_c_formula_entry_test.cpp` and the evaluator in `src/eval/adhoc_eval.cpp` in the Formulon source tree.

## Reading an Excel error

A native read returns an Excel error as an `ExcelError` (JavaScript: a member of the `formulon` object; Python: `from formulon import ExcelError`). It has `code` (an `ErrorCode`) and a string form such as `#DIV/0!` (`toString()`, Python `str()`). `ws.setValue` stores an `ExcelError` back as a cell error. The tagged form (`getTypedValue`, `evaluateTypedFormula`) reports the same error as a `Value` with `kind = Error`.

## C ABI value kinds

| Kind | Meaning |
| --- | --- |
| `FM_VALUE_KIND_BLANK` | Blank cell |
| `FM_VALUE_KIND_NUMBER` | IEEE-754 double |
| `FM_VALUE_KIND_BOOL` | Boolean |
| `FM_VALUE_KIND_TEXT` | UTF-8 workbook-owned text view |
| `FM_VALUE_KIND_ERROR` | Excel error code ordinal |
| `FM_VALUE_KIND_ARRAY` | Reserved payload |
| `FM_VALUE_KIND_REF` | Reserved payload |
| `FM_VALUE_KIND_LAMBDA` | Reserved payload |

## Handling pattern

A host failure throws, so the `try` covers the call; a cell error comes back as an `ExcelError`, so a type check handles it.

```js run
import createFormulon from '@libraz/formulon';
const formulon = await createFormulon();
const wb = formulon.Workbook.createDefault();
try {
  const ws = wb.sheet(0);
  ws.setFormula('A1', '=1/0');
  const value = ws.getValue('A1');
  if (value instanceof formulon.ExcelError) {
    // A cell error is data: show it and keep going.
    console.log(`error value ${value}`); // error value #DIV/0!
  }
  try {
    ws.setFormula('A2', '=SUM(');
  } catch (e) {
    // A host failure throws; a syntax error carries its position.
    if (e.name !== 'FormulonError') throw e;
    console.log(formulon.enumName(formulon.StatusCode, e.code), e.parseError.start); // ParserUnexpectedToken 5
  }
} finally {
  wb.dispose();
}
```

```python run
from formulon import ExcelError, FormulaSyntaxError, Workbook

with Workbook.create_default() as wb:
    ws = wb[0]
    ws["A1"] = "=1/0"
    value = ws["A1"]
    if isinstance(value, ExcelError):
        # A cell error is data: show it and keep going.
        print(f"error value {value}")  # error value #DIV/0!
    try:
        ws["A2"] = "=SUM("
    except FormulaSyntaxError as e:
        # A host failure raises; a syntax error carries its position.
        print(e.code.name, e.parse_error.start)  # PARSER_UNEXPECTED_TOKEN 5
```

## Read next

- [Formula engine](/workbook/formula-engine) — how errors propagate.
- [Troubleshooting](/start/troubleshooting) — common host failures.
