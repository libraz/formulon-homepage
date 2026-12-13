---
description: 'How Formulon evaluates Excel formulas: the function catalog, references and arrays, error values, number formats, and locale-sensitive behavior.'
---

# Formula Engine

The evaluator is designed to match Excel semantics for scalar values, ranges, arrays, errors, references, and locale-sensitive behavior. The function catalog is registered at startup; bindings expose enough of it to evaluate any registered function.

<CellFeatureDemo feature="formulas" />

For example, if `A1` contains the number `10` and `B1` contains `=A1*2`, evaluating `B1` produces the number `20`. The formula text, its result kind, and its cached value are distinct: a formula can return a number, text, a Boolean, an error, or an array. The engine supplies these values to the host; a UI such as [formulon-cell](/cell/) decides how to display the grid.

## What you can do

- Evaluate formulas against scalar values, ranges, arrays, errors and references: [References and arrays](#references-and-arrays).
- Look up the recognized function names by name or by what you want to do: [Function catalog](#function-catalog).
- Get an error as a value rather than a host exception: [Error behavior](#error-behavior).
- Know which entries the formula parser refuses before anything changes: [Entry refusals](#entry-refusals).
- Address cells by zero-based `(row, col)` or by A1 text: [Coordinates](#coordinates).
- Choose a locale profile that controls number, boolean and error text: [Locale-sensitive behavior](#locale-sensitive-behavior).

## How evaluation works

::: info Glossary: tree-walker
The evaluator walks the parsed formula's syntax tree (AST) directly instead of compiling it to bytecode. Every build uses this one evaluator; there is no second fast path that results could drift from.
:::

::: info Glossary: value kind
The discriminator on a tagged cell or formula result. The kinds are `Blank`, `Number`, `Bool`, `Text`, `Error`, `Array`, `Ref`, `Lambda`, and `Picture`. Each binding exposes them as an enum (e.g. WASM `ValueKind.Number`, Python `ValueKind.NUMBER`).

Ordinary reads return native values (`null`, number, boolean, string, `ExcelError` or a 2-D array). `getTypedValue` / `get_typed_value` returns the tagged form for code that must tell a blank from an empty string or read a reference, a lambda or a picture.
:::

<DiagramFlow :steps="[
  { label: 'Formula text', note: '=SUM(A1:A10)' },
  { label: 'Lexer / parser', note: 'produces the syntax tree (AST)' },
  { label: 'Reference resolver', note: 'names · tables · ranges' },
  { label: 'Evaluator', note: 'walks the AST directly' },
  { label: 'Value', note: 'one of eight value kinds' }
]" label="Formula text is parsed into an AST, references are resolved, and the tree-walking evaluator produces a Value" caption="One tree-walking evaluator serves every build, so there is no second fast path for results to drift from." />

## Function catalog

The catalog tracks {{ FUNCTION_COUNT }} Excel function names across math, statistical, logical, text, date/time, lookup, financial, engineering, information, database, web, cube, and recent (LET / LAMBDA / dynamic array) families. That is the recognition catalog, not a claim that every Microsoft 365 service-backed function is locally implemented.

The catalog contains **{{ FUNCTION_IMPLEMENTED }} real implementations, including {{ FUNCTION_ENV_BOUND }} environment-bound functions (`CELL`, `INFO`), plus {{ FUNCTION_STUBS }} unavailable stubs = {{ FUNCTION_COUNT }} recognized names**. See [Formula coverage](/compatibility/formula-coverage) for the category and availability breakdown.

Search the catalog below by name or by what you want to do; the counts come from the running engine.

<FunctionLookupDemo />

## References and arrays

Range-shaped defined names evaluate as arrays, spill-phantom cells are enumerated, 1900/1904 date systems are carried through the evaluator, and whole-row/column and 3-D ranges resolve against the workbook model. Array broadcasting follows the function's Excel rules. To evaluate a formula without writing it into a cell, see [Ad-hoc formula evaluation](/workbook/operations#ad-hoc-formula-evaluation).

### Reference-valued endpoints

Reference-valued expressions can be used where a range endpoint is expected. A defined name or a reference-returning function such as `INDEX`, `OFFSET`, `XLOOKUP`, `IFS`, or `SWITCH` can form an endpoint (`A1:MyName`, `A1:INDEX(...)`, `XLOOKUP(...):B3`), and `ROW` / `COLUMN` accept such dynamic ranges.

`LET`, a lambda call and `@` can form an endpoint too, each read as the reference it returns (`A9:LET(a,A2:A4,a)`), and a formula that is only such a range spills the cells it covers.

An endpoint that is not a reference behaves as follows:

| Endpoint | Result |
| --- | --- |
| A call that returns a value rather than a reference, such as `A9:IFERROR(A2:A4,0)` or `SORT(A2:A4):A9` | Refused on entry with `StatusCode.ParserInvalidReference` (1004); a file that stores one keeps it, and it evaluates to `#VALUE!` |
| A name body that evaluates to a constant, an ordinary expression, or text | `#VALUE!` |
| An undefined name | `#NAME?` |
| An endpoint on another sheet | `#VALUE!` |

Self-book names and functions use `[0]!Name`, `[0]!Fn(args)`, range forms such as `A1:[0]!Rng`, and intersections such as `[0]!Rng A1:A5`.

### External workbook references and cached values

Formula-bar references can name an external workbook by book name or path:

- `=[Book.xlsx]Sheet1!A1`
- `='/Users/x/[Book.xlsx]Sheet1'!A1`
- `=SUM([Book.xlsx]Sheet1:Sheet2!A1)`
- `=Book.xlsx!Name`

The same forms are accepted in cells, defined names, conditional-format formulas, and data-validation formulas.

Entering a reference to a book that is not already in the external-link table appends a link record; later references reuse that record case-insensitively. The storage writer uses the link's index, while formula getters show the book or path spelling.

Loaded index-spelled forms such as `[1]Sheet1!A1`, `[2]!Name`, and `'[1]My Sheet'!A1` resolve against the same external-link cache; formula getters expose the corresponding book or path rather than the storage index.

Counting over an external reference:

| Function | Result |
| --- | --- |
| `COUNTBLANK` over an external cell, range or whole column | Counts every cell the link cache holds no value for; with only `S!A1` cached, `=COUNTBLANK([1]S!A1:A5)` is `4` |
| `COUNTIF` and the other `*IF` functions over an external reference | `#VALUE!` |

A stored book-level `[1]!#REF!` loads as a reference error on a sheet named after the linked file without its extension, cut to 31 characters, as Excel itself saves it. With a link to `ShortBook1.xlsx`, a stored `=COUNTA([1]!#REF!)` is `1` and reads back as `=COUNTA([ShortBook1.xlsx]ShortBook1!#REF!)`. When the link's target is an absolute path such as `/data/ShortBook1.xlsx`, the value is the same and the text carries the path, `=COUNTA('/data/[ShortBook1.xlsx]ShortBook1'!#REF!)`.

A structured reference to a table in another workbook, such as `=Book.xlsx!Sales[#Data]`, is accepted and kept as written, and evaluates to `#REF!`, because a link caches sheet cells and defined names but never a table, as Excel gives with the source closed.

An `.xlsb` file reads and writes the reference as Excel's own token for `#All`, `#Headers`, `#Data`, `#Headers` with `#Data` and `#This Row`, with no column, one column or a column range. A form with `#Totals`, and a `#This Row` reference to anything but one column, saves its cached value.

The file stores the reference in its long form, so `[@v]` is written as `[[#This Row],[v]]`, and formula getters read it back as `Sales[@v]` with its book qualifier, as Excel's formula bar shows it.

External references read cached cells and defined names from the external-link part. Formulon does not open the source workbook, fetch over a network, or refresh external data. XLSX and XLSB preserve the link table and formula on save and reload, while the evaluated result still comes only from the cached values.

A reference to deleted cells in another workbook, `[Book.xlsx]Sheet1!#REF!`, is the same `#REF!` value as the local `Sheet1!#REF!`: `COUNTA` counts it, `SUM` returns `#REF!`, and `ISREF` answers as for the local form. The book stays on the error, shown as its path in the formula bar and stored as its link index, and typing one adds the book as a link, as a cell reference into it does.

### Function values and trimmed references

A bare registered builtin such as `SUM` is a function value. `TYPE(SUM)` returns `128`, and `LET(f,ABS,f(-2))` returns `2`; lexical `LET` bindings and defined names can shadow a builtin. Function values can also flow through `CHOOSE`, `IF`, and `REDUCE` before being called.

A `LET` or `LAMBDA` name, or a defined name, bound to a reference stands for that reference, a one-cell reference included.

| Expression | Result |
| --- | --- |
| `LET(r,A1,ISREF(r))` | `TRUE` |
| `LET(r,A1,MATCH(1,r,0))` | Searches `A1` as a lookup array |
| `MAX(TextCell)`, with `TextCell` naming a cell that holds text | `0` |
| `MIN(TextCell,3)`, with the same name | `3` |
| `MAX` over a name bound to `"text"` | `#VALUE!` |
| `LET(f,A1,f(2))`, calling a `LET` name or `LAMBDA` parameter bound to a reference | `#REF!` |

In an aggregating argument a defined name bound to a cell or range is read as that reference, so text and logical cells behind it are skipped as for the reference written out. A defined name bound to a constant value stays a direct argument.

The reference forms `A1:.A10`, `A1.:A10`, and `A1.:.A10` trim blank rows or columns from the trailing edge, leading edge, or both edges of a range. `TRIMRANGE(...)` has the same reference semantics. These values remain references and follow edits.

Formula-bar spelling is converted to Excel storage and restored when read, including through XLSX/XLSB round-trips:

| Formula-bar form | Excel storage |
| --- | --- |
| Function values | `_xleta.` |
| Trim operators | `_xlfn._TRO_TRAILING`, `_xlfn._TRO_LEADING`, or `_xlfn._TRO_ALL` |

### Array formulas and LAMBDA text

A legacy array (CSE) formula fills a rectangle with one formula. `ws.setArrayFormula({ range, formula })` (Python `set_array_formula(ArrayFormula(range=..., formula=...))`; `range` is a `CellRect` or an A1 range on the sheet) stores it, and the next calculation distributes the result over the block.

`ws.getArrayFormula(cell)` (Python `get_array_formula`) returns the same record for every cell of the block, and `null` (Python `None`) outside any block. A dynamic-array spill is not an array formula; read it through `ws.getSpill()`.

The call is refused when the rectangle:

- partially overlaps another array;
- crosses a merged area, a data table or a PivotTable;
- for more than one cell, crosses a table.

Writing to the top-left cell replaces the whole block, which is how a block is cleared; a write to any other cell of it is refused.

::: code-group

```js run [JavaScript]
import createFormulon from '@libraz/formulon'

const formulon = await createFormulon()
using wb = formulon.Workbook.createDefault()
const ws = wb.sheet(0)
ws.setValues('A1', [[1, 2], [3, 4]])
ws.setArrayFormula({ range: 'D1:E2', formula: '=A1:B2*2' })
console.log(JSON.stringify(ws.getValues('D1:E2'))) // [[2,4],[6,8]]
console.log(ws.getArrayFormula('E2').formula, ws.getArrayFormula('F1')) // =A1:B2*2 null
```

```python run [Python]
from formulon import ArrayFormula, Workbook

with Workbook.create_default() as wb:
    ws = wb[0]
    ws["A1:B2"] = [[1, 2], [3, 4]]
    ws.set_array_formula(ArrayFormula(range="D1:E2", formula="=A1:B2*2"))
    print(ws["D1:E2"])  # [[2.0, 4.0], [6.0, 8.0]]
    print(ws.get_array_formula("E2").formula, ws.get_array_formula("F1"))  # =A1:B2*2 None
```

:::

`ws.getLambdaText(cell)` (Python `get_lambda_text`) renders a lambda value held by a cell as `=LAMBDA(p1,p2,body)` text, and returns `null` (Python `None`) when the cell is absent or holds anything else.

A `LAMBDA` parameter written `[b]`, an optional one, is stored as Excel stores it: `_xlop.b` where it is declared and `_xlpm.b` where it is used, in cell formulas and defined names of an `.xlsx` file. An `.xlsb` file declares it through a hidden name. Both forms load as `[b]` and save back in the same form.

### Formula edge cases

The evaluator follows the current Excel-compatible behavior for several easily confused text and blank states:

- `TRIM` collapses a run of trimmable spaces but preserves the character that started the run; an ideographic space (U+3000) is not rewritten as U+0020.
- `ISOMITTED` returns `TRUE` for an empty argument slot, including a leading, middle, or trailing omission in a `LAMBDA` call.
- A zero-length string is text, not a blank cell. `CELL("type", ...)` returns `"l"` for it, wildcard `COUNTIF(range, "*")` includes it, and `COUNTIF(range, "=")` uses the blank-cell probe that it does not satisfy.

`USDOLLAR` and `DOLLAR` both return text but have different compatibility rules.

- `USDOLLAR` uses the profile's explicit US-dollar style when one is defined; otherwise it falls back to that locale's `DOLLAR` currency style.
- `DOLLAR` always follows the active locale's currency format and default decimals.

For example, under `win-365-ja_JP`, `DOLLAR(1234.5)` uses the yen presentation with zero default decimals, while the profile's explicit `USDOLLAR` style remains `$1,234.50`; a profile without a US-dollar override follows its locale currency instead.

A negative value rounded to display zero keeps its sign, such as `USDOLLAR(-0.001, 2)` → `($0.00)` and `DOLLAR(-0.001, 2)` → `¥-0.00`.

### Aggregate references and row visibility

`SUBTOTAL` and `AGGREGATE` inspect the formula stored in each referenced cell. A cell is excluded when its own formula contains `SUBTOTAL` or `AGGREGATE`.

- The check descends into `LET` and `LAMBDA` bodies and into inactive `IF` branches.
- Every cell of a spilled or CSE array follows its qualifying anchor.
- A defined-name alias, `INDIRECT`, or a plain reference to that cell does not create a nested call.

This nested-formula rule applies to every `SUBTOTAL` function number and to `AGGREGATE` options 0–3, including its array forms 14–19; `AGGREGATE` options 4–7 retain nested cells.

Hidden rows are handled by function number:

| Function numbers | Hidden rows |
| --- | --- |
| `SUBTOTAL` 1–11 | Count as filtered only when an AutoFilter on the sheet or one of its tables has a criterion; once a criterion exists, every hidden row on that sheet is skipped |
| `SUBTOTAL` 101–111 | Always skipped |

If all referenced cells are excluded, `SUBTOTAL` returns its empty-set result rather than `#VALUE!`.

A reference returned by a call such as `OFFSET`, `INDIRECT` or `INDEX`, or a range built on one (`A1:OFFSET(...)`), follows the same hidden-row and nested-cell rules as a typed range.

### Number formats and date/time values

Number-format validation follows Excel's section rules:

- There are at most four sections.
- Conditions are allowed only in the first two.
- `@` cannot be mixed with numeric or date tokens.
- An unterminated quote, bracket, escape, `_`, or `*` is rejected.

Conditional sections use Excel's implicit positive and negative sign arms; when no arm accepts a numeric value, `TEXT` returns `#VALUE!` and display text is `########`. A numeric value selected by a text-only section is rendered with `General`.

`TEXT` and display formatting use continued-fraction search for fractions, including fixed and zero-prefixed denominators, and apply `%` before fraction conversion. Scientific formats support engineering grouping, while commas before the decimal point scale the value.

Whole-number fraction padding, `[DBNum1]` with `General`, serial 0 as `1900/1/0`, negative 1904 dates and times, and the 1904 upper serial bound follow Excel.

Date fields are rendered from one rounded second, with a carry into the next day at midnight.

After truncation, `TIME` limits each hour, minute, and second component to 32767 before day wrapping; a larger component returns `#NUM!`. Non-finite or out-of-range date/time inputs also return `#NUM!`.

### Nesting limits

Formula text follows Excel's entry limits:

| Nesting | Limit |
| --- | --- |
| Grouping parentheses | 256 deep (a call's own parentheses do not count) |
| A run of unary signs such as `---1` | 1024 |
| Function calls | 65 deep, the outermost call plus 64 nested ones, whatever operators or parentheses sit between them |

A formula past any limit is refused whole with `StatusCode.ParserExcessiveNesting` (`ParseErrorCode.NestedFormulaTooDeep`), as Excel refuses it, rather than being truncated.

### Qualified built-in calls

Formula entry rejects sheet- or workbook-qualified calls to built-in functions, such as `Sheet1!SUM(...)` or `[0]!LET(...)`, with `ParseErrorCode.EntryQualifiedBuiltin`. The rejection applies at every entry point, including cells, conditional formats, defined names, and validation formulas. Qualified calls to user-defined functions remain allowed.

A call qualified with a linked workbook, typed as `Book.xlsx!NAME(...)` or `'C:\dir\Book.xlsx'!NAME(...)` and stored in the file as `[1]!NAME(...)` with the link's index, and an add-in call written `_xll.NAME(...)` are both answered by a [host function](/tasks/host-functions) registered as `NAME`. Without one they read `#NAME?`. A call qualified with a sheet, such as `Sheet1!NAME(...)`, reads `#NAME?` even when a host function of that name is registered.

### Future functions stored without their prefix

An xlsx file stores a function added after Excel 2007 with its `_xlfn.` prefix, as in `_xlfn.XLOOKUP(...)`.

A stored formula that spells such a function bare, as in `XLOOKUP(...)` in any case, is read as a call to a user-defined function of that name, as Excel 365 reads it. It evaluates to `#NAME?`, the formula bar shows `=@XLOOKUP(...)`, and a save writes `_xludf.XLOOKUP(...)`. This holds for cell formulas, defined names, conditional formats and validation formulas.

`ANCHORARRAY` is the exception and is read as the built-in function. `ECMA.CEILING`, `ISO.CEILING`, `NETWORKDAYS.INTL` and `WORKDAY.INTL` are stored bare in `.xlsx`, as Excel stores them, and read as the built-in functions. Typing `XLOOKUP(...)` at formula entry calls the built-in function as usual.

Code that writes `.xlsx` files itself should store these functions with the `_xlfn.` prefix, and with `_xlfn._xlws.` or `_xlpm.` where Excel uses them, as Excel does.

### Entry refusals

Formula entry refuses text that Excel does not accept as typed, before anything changes. `parseError.code` names the reason:

| `ParseErrorCode` | Refused text |
| --- | --- |
| `EntryWrongArity` | a built-in function called with an argument count it does not accept |
| `EntryReferenceRequired` | a value given to a parameter that takes only a reference |
| `EntryQualifiedBuiltin` | a built-in function name with a sheet or workbook qualifier |
| `EntryRefusedWhitespace` | a tab, a carriage return, or a space between a function name and its `(` |
| `EntryParamShapedName` | `_xlpm.` before a name shaped like a cell reference |
| `EntryDoubleEquals` | a second leading `=`, as in `==A1` |
| `EntryBomNotSupported` | a leading byte-order mark |
| `EntryAnchorArrayCall` | `ANCHORARRAY(...)` or `_xlfn.ANCHORARRAY(...)` typed as a call; write the `#` spill operator, as in `B1#`. A stored formula that holds the call still loads and evaluates |

## Error behavior

Excel errors are values, not host-language exceptions. The table below lists common values; [Error model](/compatibility/errors) contains the complete `ErrorCode` set:

| Excel error | Meaning |
| --- | --- |
| `#DIV/0!` | Division by zero or empty divisor |
| `#VALUE!` | Type mismatch in operands or arguments |
| `#REF!` | Reference no longer resolvable (deleted sheet, broken range) |
| `#NAME?` | Unrecognized function or defined name |
| `#NUM!` | Numeric overflow or invalid numeric input |
| `#N/A` | Value not available, typically from `MATCH` / `VLOOKUP` style functions |
| `#NULL!` | Intersection produced an empty range |
| `#SPILL!` | Dynamic array could not spill (collision or out-of-bounds) |
| `#CALC!` | Engine could not produce a result (recursion, unfinished evaluation) |
| `#GETTING_DATA` | Excel's asynchronous lookup placeholder; Formulon does not fetch external data |

::: tip Cell error vs host error
A formula returning `#DIV/0!` is not an API failure. The host call succeeded; it produced an error *value*.

`ws.getValue('B4')` returns an `ExcelError` whose `code` is an `ErrorCode` and whose `toString()` is `'#DIV/0!'` (Python: an `ExcelError` with the same shape, `str()` gives the literal); `getTypedValue` returns `{ kind: ValueKind.Error, errorCode }`.

Host-side failures (bad bytes, missing handle, IO error) throw `FormulonError` (or exit non-zero in the CLI) instead.
:::

A formula that does not parse is a host failure, not an error value. `setFormula`, and `setValue` with a string that starts with `=`, throw `FormulonError` whose `code` is a parser status (1000–1014) and whose `parseError` is `{ code, start, end, line, column }`: `code` is a `ParseErrorCode`, and `start` and `end` are UTF-16 offsets into the text passed in.

Python raises `FormulaSyntaxError`, a `FormulonError` and `ValueError` but not an `InvalidArgumentError`, with `parse_error`, a `ParseError` of the same `code`, `start`, `end`, `line` and `column`.

`#NAME?` is only for a well-formed formula that names something unknown. The command line exits with status 65 on a syntax error.

::: code-group

```js run [JavaScript]
import createFormulon, { ErrorCode, ExcelError, ParseErrorCode } from '@libraz/formulon'

const formulon = await createFormulon()
using wb = formulon.Workbook.createDefault()
const ws = wb.sheet(0)
ws.setValues('A1', [[1], [0]])

ws.setFormula('B1', '=A1/A2')
const value = ws.getValue('B1')
console.log(value instanceof ExcelError, value instanceof ExcelError && value.code === ErrorCode.Div0, String(value)) // true true #DIV/0!

try {
  ws.setFormula('B2', '=SUM(')
} catch (e) {
  console.log(e.name, e.parseError.code === ParseErrorCode.UnexpectedEof, e.parseError.column) // FormulonError true 6
}
```

```python run [Python]
from formulon import ErrorCode, ExcelError, FormulaSyntaxError, ParseErrorCode, Workbook

with Workbook.create_default() as wb:
    ws = wb[0]
    ws["A1:A2"] = [[1], [0]]

    ws["B1"] = "=A1/A2"
    value = ws["B1"]
    print(isinstance(value, ExcelError), value.code == ErrorCode.DIV0, str(value))  # True True #DIV/0!

    try:
        ws["B2"] = "=SUM("
    except FormulaSyntaxError as e:
        print(e.parse_error.code == ParseErrorCode.UNEXPECTED_EOF, e.parse_error.column)  # True 6
```

:::

<ErrorsDemo />

## Coordinates

Bindings use zero-based numeric coordinates, written `(row, col)` on a `Sheet` handle, to avoid locale-specific address parsing:

| Excel address | Sheet handle | `(row, col)` |
| --- | --- | --- |
| `Sheet1!A1` | `wb.sheet(0)` | `(0, 0)` |
| `Sheet1!B4` | `wb.sheet(0)` | `(3, 1)` |
| `Sheet2!C10` | `wb.sheet(1)` | `(9, 2)` |

A1 text is accepted where a CLI argument, formula string, MCP tool input, or a cell or rectangle argument of a `Sheet` method (`ws.getValue('B4')`, `ws.setValue('B4', value)`, `ws.getValues('A1:B2')`) expects it. A cell argument takes one cell of that sheet; a sheet-qualified or multi-cell string is `InvalidArgument`.

## Locale-sensitive behavior

The active profile controls number, boolean and error text and parsing, `TEXT` format letters and names, text matching and coercion, `CODE` / `CHAR` and double-byte code pages, R1C1 letters, `CELL` codes, `FORMULATEXT` function names and separators, `GROUPBY` / `PIVOTBY` labels, and PivotTable labels and layout defaults. Formulas are always entered with English function names and the stored separators; CLI output is locale-invariant.

The default profile is `win-365-en_US`. There are 28 profile IDs across 14 locales, in the form `mac-365-<locale>` and `win-365-<locale>` for `ja_JP`, `en_US`, `de_DE`, `fr_FR`, `zh_CN`, `ko_KR`, `th_TH`, `es_ES`, `es_MX`, `pt_BR`, `ru_RU`, `zh_TW`, `it_IT`, and `nl_NL`.

Every `mac-*` profile and `win-365-ja_JP` is measured against Excel; the other `win-*` profiles are estimated from the Mac measurements. Mac profiles use their measured Excel text collation for comparisons, sorting, lookups, grouping, and AutoFilters, while Windows profiles use the Windows word sort measured on Windows Excel 365 ja-JP.

The profile is not saved in the workbook, so apply it again after loading. See [Locale profiles](/compatibility/locale-profiles) and [Text collation](/compatibility/text-collation).

## Read next

- [Recalculation](/workbook/recalculation) — how the engine schedules formula evaluation.
- [Sheets, cells and structure](/workbook/operations#ad-hoc-formula-evaluation) — ad-hoc formula evaluation without mutating a cell.
- [Formula coverage](/compatibility/formula-coverage) — registered functions by family.
- [Error model](/compatibility/errors) — error values vs host failures in depth.
