---
description: 'Structural edits in the WASM, Native Node and Python APIs: sheets, cells, rows and columns, range reads, cell shifts, and ad-hoc formula evaluation.'
---

# Sheets, cells and structure

The `Workbook` and `Sheet` handles expose structural edits in addition to cell mutation and recalculation. WASM, Native Node, and Python expose broad APIs through the same C ABI; the CLI focuses on recalculation and inspection rather than fine-grained edits.

<CellFeatureDemo feature="structure" />

## What you can do

- Add, rename, copy, move, hide and colour sheets: [Sheets](#sheets).
- Read and write cell values, dates and formulas, and read back error values: [Cells](#cells).
- Read formulas and the cells of a range, or list and stream them: [Inspect a range](#inspect-a-range).
- Insert and delete rows and columns, with the formulas that point at them rewritten: [Structure](#structure).
- Insert and delete part of a row or column and shift the rest of it: [Insert and delete cells](#cells-shift).
- Evaluate a formula without writing it into a cell: [Ad-hoc formula evaluation](#ad-hoc-formula-evaluation).

## Handles and errors

Whole-workbook operations (sheets, names, tables, styles, settings) are called on `wb`. Everything that targets one sheet is called on its `Sheet` handle `ws = wb.sheet(key)`.

A failed call throws `FormulonError` whose `code` is the `StatusCode` named below. Python spells the members `StatusCode.INVALID_SHEET_NAME` and so on.

::: info Glossary: zero-based coordinates
Binding addresses are `(row, col)` on a `Sheet` handle, with all indices starting at 0. `Sheet1!A1` is `(0, 0)` on `wb.sheet(0)`. The numeric form avoids locale-specific address parsing and matches the C ABI.

Every method that takes a cell also accepts one A1 string of that sheet in place of the pair (`ws.setValue('A1', 42)`), and a method that takes a rectangle accepts `'A1:B2'`. A sheet-qualified or multi-cell string where one cell is expected throws `StatusCode.InvalidArgument`.
:::

## Sheets

::: code-group

```js run [JavaScript]
import createFormulon, { StatusCode } from '@libraz/formulon'

const formulon = await createFormulon()
using wb = formulon.Workbook.createDefault()
wb.addSheet('Inputs')
wb.sheet(0).rename('Model')
wb.sheet(1).move(0)
console.log(wb.listSheets().map((s) => s.name)) // [ 'Inputs', 'Model' ]
wb.removeSheet('Inputs')
console.log(wb.listSheets().map((s) => s.name)) // [ 'Model' ]
try {
  wb.addSheet('MODEL') // names compare case-insensitively
} catch (e) {
  console.log(formulon.enumName(StatusCode, e.code)) // AlreadyExists
}
```

```python run [Python]
from formulon import AlreadyExistsError, Workbook

with Workbook.create_default() as wb:
    wb.add_sheet("Inputs")
    wb[0].rename("Model")
    wb[1].move(0)
    print([s.name for s in wb.list_sheets()])  # ['Inputs', 'Model']
    wb.remove_sheet("Inputs")
    print([s.name for s in wb.list_sheets()])  # ['Model']
    try:
        wb.add_sheet("MODEL")  # names compare case-insensitively
    except AlreadyExistsError as e:
        print(e.code.name)  # ALREADY_EXISTS
```

:::

### Sheet names

`addSheet()` without a name (Python `add_sheet()`) names the sheet after the profile's first sheet, with the smallest free number from 2 (`Sheet2`, `Tabelle2`), ignoring case.

`addSheet` and `sheet.rename` refuse a name as follows:

| Condition | Result |
| --- | --- |
| Empty, longer than 31 UTF-16 units, contains one of `: \ / ? * [ ]`, or begins or ends with an apostrophe | `StatusCode.InvalidSheetName` |
| Matches another sheet's name case-insensitively | `StatusCode.AlreadyExists` (Python `AlreadyExistsError`) |

The `win-*` Excel profiles, including the default, also refuse `History` in any case. The Mac profiles accept it, as Mac Excel does.

An `.xlsx` or `.xlsb` file that carries a name with a leading or trailing apostrophe fails to load with `StatusCode.IoSheetCorrupt`, because Excel refuses to open it.

### Active sheet

`wb.activeSheet()` returns the `Sheet` handle of the sheet the workbook opens on, and `wb.setActiveSheet(sheet)` changes it. Python uses `active_sheet()` and `set_active_sheet(sheet)`.

The active sheet follows sheet inserts, removals, and moves, and setting it also moves `tabSelected` to that sheet. Hiding or removing the active sheet activates the next visible sheet to the right, else the nearest visible one on the left.

A workbook without `<bookViews>` reports its first sheet as active, as Excel activates it. A load applies Excel's open rule:

- A hidden active sheet is unhidden (only that sheet).
- A very hidden active sheet passes activation to the first visible sheet.
- An active sheet that is not selected becomes the only selected tab.

| Condition | Result |
| --- | --- |
| A hidden or very hidden sheet | Rejected with `StatusCode.PreconditionFailed` |
| Hiding or removing the only visible sheet, or removing the only sheet | `StatusCode.PreconditionFailed`, workbook unchanged |

### Sheets added to an Excel-profile workbook

A sheet added to a workbook created from an Excel profile takes the first sheet's row metrics, page margins, and `phoneticPr`. They are fixed at creation, so a later profile change (`wb.setProfileId()` / `wb.set_profile_id()`) does not change what added sheets receive. Plain and loaded workbooks add bare sheets.

### Copying, placing and moving

`wb.copySheet(source, { insertBefore, newName })` duplicates a sheet and returns the new `Sheet`. Python is `copy_sheet('Data', insert_before=None, new_name='Data copy')`.

`insertBefore` is a sheet, a name or a position (a `SheetRef`), and the copy goes before it. Left out, `null` or the sheet count, it appends the copy after the last sheet.

`addSheet(name?, { insertBefore? })` places a new sheet the same way, and `Sheet.move(insertBefore)` moves one. In a move, `insertBefore` is read in the list as it is before the move, `null` appends, and a move before itself or before the next sheet changes nothing.

`wb` is iterable over its sheets (`for (const ws of wb)`, `for ws in wb`).

### Tab colour

`ws.getTabColor()` returns the tab colour as a `Color`, or `null` when there is none. `ws.setTabColor(color)` takes a `'#RRGGBB'` string or a `Color` (`null` removes it). Python spells them `get_tab_color()` and `set_tab_color()`.

### Visibility

Sheet visibility is a three-state value. JavaScript uses `SheetVisibility.Visible`, `Hidden`, and `VeryHidden` with `ws.setVisibility(visibility)`; Python uses `ws.set_visibility(visibility)`. `ws.getVisibility()` / `get_visibility()` reports it, and the view record has no `visibility` key.

| Condition | Result |
| --- | --- |
| A value outside the enum | `StatusCode.InvalidArgument` |
| Hiding the only visible sheet | `StatusCode.PreconditionFailed` |

## Cells

Set values on the `Sheet` handle and read them back. Each example owns its workbook for the duration of the block.

::: code-group

```js run [JavaScript]
import createFormulon from '@libraz/formulon'

const formulon = await createFormulon()
using wb = formulon.Workbook.createDefault()
const ws = wb.sheet(0)
ws.setNumber('A1', 10)
ws.setBool('B1', true)
ws.setText('C1', 'sku-001')
ws.setFormula('D1', '=SUM(A1:A10)')
ws.setBlank('E1')
ws.setValue('F1', '=A1*2') // a string that starts with "=" is a formula
ws.setValue('G1', new Date(2026, 7, 19))
console.log(ws.getValue('D1')) // 10
console.log(ws.getValue('C1')) // sku-001
console.log(ws.getValue('F1')) // 20
console.log(ws.getDate('G1').toDateString()) // Wed Aug 19 2026
console.log(ws.getTypedValue('G1')) // { kind: 1, number: 46253 }
```

```python run [Python]
import datetime

from formulon import Workbook

with Workbook.create_default() as wb:
    ws = wb[0]
    ws.set_number("A1", 10)
    ws.set_bool("B1", True)
    ws.set_text("C1", "sku-001")
    ws.set_formula("D1", "=SUM(A1:A10)")
    ws.set_blank("E1")
    ws["F1"] = "=A1*2"  # a string that starts with "=" is a formula
    ws["G1"] = datetime.date(2026, 8, 19)
    print(ws["D1"])  # 10.0
    print(ws["C1"])  # sku-001
    print(ws["F1"])  # 20.0
    print(ws.get_date("G1"))  # 2026-08-19 00:00:00
    print(ws.get_typed_value("G1"))  # Value(NUMBER, 46253.0)
```

:::

### Reading values

A read returns a native value:

- `null` (Python `None`) for a blank cell
- a number (Python `float`)
- a boolean
- a string
- an `ExcelError`
- a 2-D array

`getTypedValue` / `get_typed_value` returns the tagged `Value` with its `kind`, which is the form to use when the kind matters, for example to tell a blank cell from an empty string.

In Auto calc mode the read computes dirty cells first, so no `recalc()` call sits between an edit and the read; see [Recalculation](/workbook/recalculation).

### Writing values

`ws.setValue(cell, value)` (`ws["A1"] = value` in Python) stores a number, string, boolean, `null` or `Date` (Python `date`, `datetime`, `time`) through the matching typed setter.

A string starting with `=` is a formula, entered through the same path as `setFormula` and failing the same way. `'='` alone is a syntax error. Strings starting with `+`, `-`, `@` or the fullwidth `＝` are text.

Pass untrusted text to `ws.setText(cell, text)` / `set_text`, which always stores text.

### Dates

A `Date` or Python date is stored as a serial under the workbook's date system (`getDate1904()`). A cell whose format is General also gets a date format:

| Value | Format |
| --- | --- |
| A date at midnight | Built-in id 14 |
| A date-time | Built-in id 22 |
| A Python `time` | `h:mm:ss` (id 21) |

Ids 14 and 22 take the profile's pattern: `m/d/yy` and `m/d/yy h:mm` under en-US, `yyyy/m/d` and `yyyy/m/d h:mm` under ja-JP. A cell that already has a number format keeps it.

JavaScript reads a `Date` through its local getters (`getFullYear()` to `getSeconds()`, milliseconds dropped), as Python reads a naive `datetime`.

`ws.getDate(cell)` / `get_date` returns a `Date` (Python `datetime`) whose local wall-clock fields equal the serial's calendar fields, so `ws.setValue(cell, ws.getDate(cell))` stores the same value back. A local time that does not exist, inside a daylight-saving gap, resolves as the `Date` constructor does; a time that exists is never shifted. It returns `null` for an empty cell and throws `InvalidArgument` for a cell that is not a number.

### Setting formulas

::: tip Setting a formula does not compute it
`setFormula()` only mutates the model; the cell is dirty until the next read computes it.

`wb.hasDirtyCells()` (Python `has_dirty_cells()`) says whether any cell is dirty. Under Manual calc mode the cell reads `null` until `recalc()`.
:::

### Error values

`ws.setError(cell, errorCode)` (Python `set_error`) stores an Excel error literal such as `#N/A` as the cell's value. The `ErrorCode` is required, because an omitted code is rejected rather than written as `#NULL!`. A read returns an `ExcelError`.

## Inspect a range

### Reading formulas

`ws.getFormula(row, col)` (or `ws.getFormula('B3')`) returns the formula in Excel's stored-entry spelling, not the original input text. For example:

- `1.50` reads back as `1.5`.
- A unary `+` on a number literal (`+5`) reads back as `5`.
- Excel-dropped whitespace is removed.
- Legacy (non-dynamic-array) formulas include Excel's implied `@`.

The `@` goes where Excel stores it:

- Never inside an array argument such as those of `LOOKUP` and `INDEX`.
- In front of an `INDEX` over an operator expression (`=@INDEX(A1:A5*2,3)`).
- Not on an array constant, or an operator over array constants, where its argument accepts an array, such as inside `SUM`. So `SUM(COUNTIFS(r1,{">","="}&0,r2,{"<","<"}&0))` counts each criteria pair and adds them.
- At the top level an array constant is still intersected, and `={1,2}+1` reads back as `=@{1,2}+1`.

This normalization also applies to defined names, conditional-format formulas, and data-validation formulas. A leading `=` is always included.

`ws.getFormulaR1C1(row, col)` parses the stored formula and formats it relative to the cell, also with a leading `=`. Both return the string, or `null` when no formula is stored. Python uses `get_formula()` and `get_formula_r1c1()` and returns the string or `None`.

### Formula validation on entry

Public formula setters reject a malformed non-empty formula before mutating the workbook. Cell formulas, defined names, conditional-format formulas, and data-validation formulas throw `FormulonError` with a parser status (1000–1014; `StatusCode.ParserUnexpectedToken` for most failures) and a `parseError` of `{ code, start, end, line, column }`, where `code` is a `ParseErrorCode` and `start` / `end` are UTF-16 offsets into the text passed in.

Python raises `FormulaSyntaxError`, a `FormulonError` and `ValueError` but not an `InvalidArgumentError`, with `parse_error`, a `ParseError` of the same `code`, `start`, `end`, `line` and `column`.

Entry also rejects tabs, carriage returns, and whitespace between a built-in function name and `(`. Other rejections:

| Input | Result |
| --- | --- |
| A nonzero number literal outside Excel's numeric range, such as `1E308` or `1E-310` | `StatusCode.ParserInvalidNumber`, instead of entering calculation as `#NUM!` or `0` |
| A reference into another workbook whose sheet name, or either end of whose span, runs past 31 UTF-16 units, such as `=[Src.xlsx]` followed by a 32-character sheet name and `!A1` | `StatusCode.ParserInvalidReference`; a loaded formula keeps such a name as the file stores it |
| `wb.parseReference(text)` (Python `parse_reference`) on text that is not a reference | `StatusCode.ParserInvalidReference`, instead of returning `null` |

A malformed formula that was already stored in an input file is preserved verbatim for round-trip, evaluates to `#NAME?`, and makes `getFormulaR1C1()` throw `StatusCode.ParserUnexpectedToken`. Formula setters never create that state. `#NAME?` otherwise means a well-formed formula that names something unknown.

### Reading cells in a range

`ws.getCellsInRange(range?, cursor, limit)` returns `{ cells, nextCursor }` in row-major order. The range is a `CellRect` or `'A1:B2'`, and defaults to the used range. Each entry has `row`, `col`, `formula`, and the current `value`, a native value. The inclusive `range` has `firstRow`, `firstCol`, `lastRow`, and `lastCol`.

Omit the cursor for the first page, then pass back `nextCursor` until it is `null`. Omitted or zero `limit` means at most 65,536 entries.

Populated cells include formulas, non-blank values, and spill phantoms; styled blanks are not included. In Auto calc mode the enumeration computes dirty cells first.

Python's `ws.get_cells_in_range(range, cursor=None, limit=None)` takes a `CellRect` or an A1 string and returns a `CellsInRange` with `cells` and `next_cursor`; completion is `None`.

Treat cursors as continuation tokens, not page numbers. JavaScript cursors must be non-negative safe integers.

`ws.getMergesInRange(range)` / `get_merges_in_range()` lists merges intersecting a rectangle.

### External links

`wb.listExternalLinks()` / `wb.list_external_links()` enumerate the external-link records in `bookNumber` order. `bookNumber` (Python `book_number`) is the 1-based `n` of `[n]` in formula text. The C layer exposes `fm_workbook_get_external_link_count` and `fm_workbook_get_external_link_at`.

A loaded workbook numbers its links by first use, as Excel does on open:

1. Defined names first.
2. The cell formulas of the active sheet (the first workbook view's active tab, or the first sheet when there is none).
3. Those of the other sheets in tab order, row by row.
4. Links nothing uses come last.

The numbers can therefore differ from the file's part names, and a save writes each link part at the path of its own number. A link named where the engine cannot renumber it, such as a conditional-format or validation formula, keeps its number, as does every lower one.

Entering a bracket- or path-spelled reference to an unregistered external book from a cell, defined name, conditional-format rule, or data-validation rule appends a record without renumbering existing links. A book already present in any letter case is reused.

### Listing and streaming cells

`ws.listCells(range?)` returns every cell that holds a value or a formula, over the used range or one range (a `CellRect` or `'A1:B2'`), in row-major order, as `RangeCell[]`: formula cells, non-blank values, and spill phantoms. Each `RangeCell` has `row`, `col`, `formula`, `value` (native) and `kind` (the `ValueKind` of the value). Python's `list_cells()` returns `RangeCell` records.

Cells that are blank, whether written with `setBlank` or only styled, are not listed. Unlike `getCellsInRange`, `listCells` has no cursor or limit, and it is the only enumeration of the sheet's cells; there is no count-and-index pair.

`ws.getValues(range?)` / `get_values(range=None)` reads a block as a dense array instead (see [A1 addresses and block access](/api/wasm#a1)); `ws.setValues(a1, values)` writes one.

`ws.getUsedRange()` / `get_used_range()` returns the `CellRect` that bounds the populated cells, or `null` (`None`) for an empty sheet.

`ws.iterRows(range?)` / `iter_rows(range=None)` iterates the used range, or one range, one row at a time as arrays of native values, without building the whole grid: `for (const row of ws.iterRows('A1:C100'))`.

The block reads `getValues`, `getTypedValues`, `getCellsInRange`, `iterRows` and `listCells` share one default: an omitted or `null` range is the used range, and a sheet with no used range yields no rows, no cells and an empty page (`getValues` returns `[]`).

To choose among the readers:

| Reader | Use it to |
| --- | --- |
| `getValues` | Get a dense grid with a slot for every position, blanks included |
| `getTypedValues(range?)` / `get_typed_values(range=None)` | Get `getValues` with tagged `Value` elements |
| `listCells` | Enumerate only the cells that hold something |
| `iterRows` | Stream rows without holding the grid |
| `getCellsInRange` | Page through a large range with a cursor and a limit |

## Structure

Row and column insert / delete operations rewrite affected formulas automatically:

::: code-group

```js run [JavaScript]
import createFormulon from '@libraz/formulon'

const formulon = await createFormulon()
using wb = formulon.Workbook.createDefault()
const ws = wb.sheet(0)
ws.setValues('A1', [[1], [2], [3]])
ws.setFormula('D1', '=SUM(A1:A3)')
ws.insertRows(1, 2) // first row, last row: two rows
console.log(ws.getFormula('D1'), ws.getValue('D1')) // =SUM(A1:A5) 6
ws.deleteColumns(0, 0) // first column, last column: one column
console.log(ws.getFormula('C1')) // =SUM(#REF!)
```

```python run [Python]
from formulon import Workbook

with Workbook.create_default() as wb:
    ws = wb[0]
    ws["A1:A3"] = [[1], [2], [3]]
    ws["D1"] = "=SUM(A1:A3)"
    ws.insert_rows(1, 2)  # first row, last row: two rows
    print(ws.get_formula("D1"), ws["D1"])  # =SUM(A1:A5) 6.0
    ws.delete_columns(0, 0)  # first column, last column: one column
    print(ws.get_formula("C1"))  # =SUM(#REF!)
```

:::

References that move with the inserted or deleted range are shifted, including `$`-anchored references; this structural rewrite differs from copying a formula. Surviving ranges shrink or expand as appropriate.

A reference that ends up inside deleted space cannot be shifted anywhere, and collapses to `#REF!` rather than quietly pointing at whatever moved up into its place. Per-cell formats inherited by inserted rows or columns can materialize style-only cells.

An insert or delete that cuts through a data table, a legacy array block, or a PivotTable, or that would push one of them or a table past the grid edge, fails with `StatusCode.PreconditionFailed` and leaves the workbook unchanged, as Excel refuses it. Deleting the whole block removes it instead.

The panel below runs these calls against a live sheet. Selecting a cell moves the target row or column with it, and both formula lists are read back out of the workbook either side of the call — so what you see is the formula text the engine holds, including the ones it rewrote and the ones it broke.

<StructureDemo />

### Inheritance and moved records

An inserted row inherits the row style, custom height, per-cell formats, and any sparklines hosted on the row above. An inserted column inherits the width, column style, per-cell formats, and any sparklines hosted on the column to its left. Hidden state and outline level are not inherited. An insert at the first row or column has no preceding neighbour and inherits nothing.

Structural edits also move the ranges kept verbatim for a lossless save:

- `x14` conditional-format and validation blocks
- sparkline groups
- protected ranges
- scenarios
- sort state
- cell watches
- ignored-error ranges
- web-publish ranges

A row or column insert or delete also moves form controls and embedded OLE objects as Excel does, in `.xlsx` and `.xlsb`: the worksheet's control and object anchors, their drawing-part anchors and the legacy VML shape move together.

An object that moves and sizes with cells moves each corner. One that only moves shifts with the cells before it and keeps its size in rows and columns. A delete that covers every row, or every column, of an object that moves and sizes with cells removes it, with its VML shape and the parts only it used.

### Insert and delete cells {#cells-shift}

`ws.insertCells(range, shift)` and `ws.deleteCells(range, shift)` (Python `insert_cells`, `delete_cells`) shift part of a sheet instead of whole rows or columns. `range` is a `CellRect` or an A1 range, and `shift` is a `CellShift`: `Down` or `Right` to insert, `Up` or `Left` to delete (`ws.insertCells('B2:C3', CellShift.Down)`; Python `CellShift.DOWN`).

An insert opens blank cells over `range` and moves the cells of the band from the range's edge to the end of the grid, by the height or width of `range`. The band is the columns of `range` for `Down` and its rows for `Right`. A delete removes the cells and pulls the rest of the band into the gap.

A range that covers every column behaves as `insertRows` or `deleteRows`, and one that covers every row as `insertColumns` or `deleteColumns`.

#### References

A reference follows the move only when its extent across the band lies wholly inside the band:

- Past the edge, it moves.
- Across the edge, it stretches (an insert) or shrinks (a delete).
- A reference that crosses the band, a whole-column reference and a whole-row reference keep their address.
- A reference wholly inside deleted cells becomes `#REF!`.

#### Conditional-format and validation ranges

A conditional-format or validation range that crosses the moving region splits around the part that moves, and the moved part joins each piece it forms one rectangle with, as Excel saves the range. With a rule on `B2:D4`, inserting `C3` leaves these ranges, here in reading order:

| Shift | Resulting ranges |
| --- | --- |
| `Right` | `B2:D2 B3:E3 B4:D4` |
| `Down` | `B2:D2 B3:B4 C3:C5 D3:D4` |

<SheetFigure figure="cf-split-right" />

<SheetFigure figure="cf-split-down" />

The order the ranges are stored in follows Excel's and depends on the rule kind. A range that only moved joins the same way.

An insert on the edge of a range covers the inserted cells when the rule's ranges cover every cell next to them on the side they move away from (the cells above them for `Down`, to their left for `Right`), so ranges that together tile a rectangle treat an insert inside it as one range would.

#### Other content

Notes and threaded comments move with their cells, a merge inside the region moves, and a merge that crosses it is unmerged. Inserted cells take the format of the cell above (`Down`) or to the left (`Right`). Row and column layout, page breaks, drawing anchors and the sheet view do not move.

#### Failures

| Condition | Result |
| --- | --- |
| `Up` or `Left` for an insert, `Down` or `Right` for a delete | `StatusCode.InvalidArgument` |
| A shift outside the enum | `StatusCode.InvalidArgument` |
| A whole-column range with `Down` (a whole-row range with `Right`) | `StatusCode.InvalidArgument` |
| The region meets a table, a multi-cell array formula or a data table that extends beyond the band | `StatusCode.PreconditionFailed`, workbook unchanged |
| The region straddles a PivotTable | `StatusCode.PreconditionFailed`, workbook unchanged |
| An insert would push a cell holding a value or formula off the grid | `StatusCode.PreconditionFailed`, workbook unchanged |

## Tables and AutoFilter {#tables-and-autofilter}

Tables are covered on their own page: see [Tables and AutoFilter](/workbook/tables-autofilter).

## Ad-hoc formula evaluation {#ad-hoc-formula-evaluation}

Ad-hoc evaluation answers "what would this formula return at this cell?" without writing it anywhere:

::: code-group

```js run [JavaScript]
import createFormulon from '@libraz/formulon'

const formulon = await createFormulon()
using wb = formulon.Workbook.createDefault()
const ws = wb.sheet(0)
ws.setValues('A1', [[1, 2]])
console.log(ws.evaluateFormula('C1', '=A1+B1')) // 3
console.log(ws.evaluateFormula('C1', '=SEQUENCE(2)')) // [ [ 1 ], [ 2 ] ]
console.log(ws.evaluateFormulaArray('C1', '=A1+B1')) // [ [ 3 ] ]
console.log(ws.evaluateTypedFormula('C1', '=A1+B1')) // { kind: 1, number: 3 }
console.log(formulon.evaluateFormula('=SEQUENCE(1,2)')) // [ [ 1, 2 ] ]
```

```python run [Python]
import formulon
from formulon import Workbook

with Workbook.create_default() as wb:
    ws = wb[0]
    ws["A1:B1"] = [[1, 2]]
    print(ws.evaluate_formula("C1", "=A1+B1"))  # 3.0
    print(ws.evaluate_formula("C1", "=SEQUENCE(2)"))  # [[1.0], [2.0]]
    print(ws.evaluate_formula_array("C1", "=A1+B1"))  # [[3.0]]
    print(ws.evaluate_typed_formula("C1", "=A1+B1"))  # Value(NUMBER, 3.0)
    print(formulon.evaluate_formula("=SEQUENCE(1,2)"))  # [[1.0, 2.0]]
```

:::

The call does not mutate the workbook or join the dependency graph, so nothing it evaluates becomes dirty on a later edit.

### Return shapes

`ws.evaluateFormula(cell, formula)` returns a native value: the scalar when the result is a single value (a 1x1 array too), and a 2-D array of native values otherwise, so `=SEQUENCE(3)` returns three rows. `ws.evaluateFormulaArray()` / `evaluate_formula_array()` always returns a 2-D array, and `evaluateTypedFormula` / `evaluateTypedFormulaArray` return tagged `Value`s.

A formula that reads its own anchor cell reads that cell's current value in every calculation mode, as Excel's Evaluate does, and is not a self-cycle. A formula that does not parse throws `FormulonError` with `parseError`, as `setFormula` does. Written into a real cell, the same formula spills normally; see [Dynamic arrays](/workbook/dynamic-arrays).

The module-level `formulon.evaluateFormula(formula)` (Python `formulon.evaluate_formula(formula)`) evaluates against a fresh one-sheet workbook instead of a sheet of yours.

### Conditional-format predicates

`ws.evaluateCfFormula(row, col, anchorRow, anchorCol, formula)` (Python `evaluate_cf_formula()`) evaluates a conditional-format predicate under the same read-only rule. It also shifts relative references from the rule's anchor and applies Excel's predicate coercion, so the result matches what a real rule would evaluate to at that cell. Both return a `boolean`.

| Result of the predicate | Coerced to |
| --- | --- |
| Error, blank, text, or numeric zero | `false` |
| Any other number | `true` |

Try it in the panel below: type a formula to see its value and kind, or switch to the workbook tab to evaluate against a small seeded sheet. A formula such as `=1/0` comes back as an error value, not an exception.

<FormulaEvalDemo />

The normal edit path and the ad-hoc path answer different questions. The first commits a value you can read again later; the second is a disposable "what if" query:

<DiagramFlow :steps="[
  { label: 'setFormula()', note: 'writes the formula into the cell' },
  { label: 'getValue()', note: 'computes dirty cells, then reads the value' }
]" label="Normal edit path: setFormula, getValue" caption="The normal path commits a value you can read again later; the ad-hoc path does not." />

<DiagramFlow :steps="[
  { label: 'ws.evaluateFormula()', note: 'no mutation · no dependency-graph entry' },
  { label: 'Native result', note: 'a scalar, or a 2-D array' }
]" label="Ad-hoc path: evaluateFormula, read-only, native result" caption="The ad-hoc path is a disposable what-if query: nothing it evaluates becomes dirty on a later edit." />

::: tip Discovering what is implemented
`formulon.listFunctionNames()` (WASM / Native Node), `formulon.list_function_names()` (Python), and `formulon_function_lookup` (MCP) enumerate registered functions at runtime. Use them to verify a target Excel version's surface rather than reading the static docs.

For a function picker, `formulon.mergeFunctionMetadata()` (on the `Formulon` object of both npm packages) / `formulon.merge_function_metadata()` (Python) overlays host-supplied localized descriptions on the engine's metadata, in locale-override, entry-default, then engine-value precedence.
:::

## Read next

- [Names, merges, hyperlinks and outlines](/workbook/names-links) — defined names, merges, hyperlinks, outline levels, and sheet protection.
- [Styles and workbook settings](/workbook/styles) — cell formats, named cell styles, workbook settings, and protection.
- [Recalculation](/workbook/recalculation) — when edits become visible values.
- [Comments and notes](/workbook/comments) — threaded comments, persons and notes.
- [Images and drawings](/workbook/images) — drawing objects, picture anchors and pictures in cells.
- [Shapes](/workbook/shapes) — shapes, text boxes and connectors.
- [Slicers](/workbook/slicers) — table slicers.
- [Sparklines](/workbook/sparklines) — sparkline groups.
- [Surface matrix](/api/surfaces) — what each binding exposes.
- [`Table` handle](/api/wasm#table-handle) ([Python](/api/python#table-handle)) — `insertRows`, `insertColumns` and the other table members.
- [Compatibility / Errors](/compatibility/errors) — what edits to expect on malformed input.
