---
description: 'Structural workbook edits in the WASM, Native Node, and Python APIs: sheets, cells, rows, columns, names, merges, tables, styles, and print settings.'
---

# Workbook Operations

The `Workbook` and `Sheet` handles expose structural edits in addition to cell mutation and recalculation. WASM, Native Node, and Python expose broad APIs through the same C ABI; the CLI focuses on recalculation and inspection rather than fine-grained edits. Whole-workbook operations (sheets, names, tables, styles, settings) are called on `wb`; everything that targets one sheet is called on its `Sheet` handle `ws = wb.sheet(key)`. A failed call throws `FormulonError` whose `code` is the `StatusCode` named below; Python spells the members `StatusCode.INVALID_SHEET_NAME` and so on.

::: info Glossary: zero-based coordinates
Binding addresses are `(row, col)` on a `Sheet` handle, with all indices starting at 0. `Sheet1!A1` is `(0, 0)` on `wb.sheet(0)`. The numeric form avoids locale-specific address parsing and matches the C ABI. Every method that takes a cell also accepts one A1 string of that sheet in place of the pair (`ws.setValue('A1', 42)`), and a method that takes a rectangle accepts `'A1:B2'`. A sheet-qualified or multi-cell string where one cell is expected throws `StatusCode.InvalidArgument`.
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

`addSheet()` without a name (Python `add_sheet()`) names the sheet after the profile's first sheet, with the smallest free number from 2 (`Sheet2`, `Tabelle2`), ignoring case. `addSheet` and `sheet.rename` refuse a name that is empty, longer than 31 UTF-16 units, contains one of `: \ / ? * [ ]`, or begins or ends with an apostrophe with `StatusCode.InvalidSheetName`. A name that matches another sheet's name case-insensitively throws `StatusCode.AlreadyExists` (Python `AlreadyExistsError`). The `win-*` Excel profiles, including the default, also refuse `History` in any case; the Mac profiles accept it, as Mac Excel does. An `.xlsx` or `.xlsb` file that carries a name with a leading or trailing apostrophe fails to load with `StatusCode.IoSheetCorrupt`, because Excel refuses to open it.

`wb.activeSheet()` returns the `Sheet` handle of the sheet the workbook opens on, and `wb.setActiveSheet(sheet)` changes it; Python uses `active_sheet()` and `set_active_sheet(sheet)`. The active sheet follows sheet inserts, removals, and moves, and setting it also moves `tabSelected` to that sheet. A workbook without `<bookViews>` reports its first sheet as active, as Excel activates it, and a load applies Excel's open rule: a hidden active sheet is unhidden (only that sheet), a very hidden one passes activation to the first visible sheet, and an active sheet that is not selected becomes the only selected tab. A hidden or very hidden sheet is rejected with `StatusCode.PreconditionFailed`. Hiding or removing the active sheet activates the next visible sheet to the right, else the nearest visible one on the left. Hiding or removing the only visible sheet fails with `StatusCode.PreconditionFailed` and leaves the workbook unchanged, and so does removing the only sheet.

A sheet added to a workbook created from an Excel profile takes the first sheet's row metrics, page margins, and `phoneticPr`. They are fixed at creation, so a later profile change (`wb.setProfileId()` / `wb.set_profile_id()`) does not change what added sheets receive. Plain and loaded workbooks add bare sheets.

`wb.copySheet(source, { insertBefore, newName })` duplicates a sheet and returns the new `Sheet`. `insertBefore` is a sheet, a name or a position (a `SheetRef`) and the copy goes before it; left out, `null` or the sheet count it appends the copy after the last sheet. Python is `copy_sheet('Data', insert_before=None, new_name='Data copy')`. `addSheet(name?, { insertBefore? })` places a new sheet the same way, and `Sheet.move(insertBefore)` moves one: `insertBefore` is read in the list as it is before the move, `null` appends, and a move before itself or before the next sheet changes nothing. `ws.getTabColor()` returns the tab colour as a `Color`, or `null` when there is none, and `ws.setTabColor(color)` takes a `'#RRGGBB'` string or a `Color` (`null` removes it); Python spells them `get_tab_color()` and `set_tab_color()`. `wb` is iterable over its sheets (`for (const ws of wb)`, `for ws in wb`).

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

A read returns a native value: `null` (Python `None`) for a blank cell, a number (Python `float`), a boolean, a string, an `ExcelError`, or a 2-D array. `getTypedValue` / `get_typed_value` returns the tagged `Value` with its `kind`, which is the form to use when the kind matters, for example to tell a blank cell from an empty string. In Auto calc mode the read computes dirty cells first, so no `recalc()` call sits between an edit and the read; see [Recalculation](/workbook/recalculation).

`ws.setValue(cell, value)` (`ws["A1"] = value` in Python) stores a number, string, boolean, `null` or `Date` (Python `date`, `datetime`, `time`) through the matching typed setter. A string starting with `=` is a formula, entered through the same path as `setFormula` and failing the same way; `'='` alone is a syntax error, and strings starting with `+`, `-`, `@` or the fullwidth `＝` are text. Pass untrusted text to `ws.setText(cell, text)` / `set_text`, which always stores text.

A `Date` or Python date is stored as a serial under the workbook's date system (`getDate1904()`). A cell whose format is General also gets a date format: built-in id 14 for a date at midnight, id 22 for a date-time, and `h:mm:ss` (id 21) for a Python `time`. Ids 14 and 22 take the profile's pattern: `m/d/yy` and `m/d/yy h:mm` under en-US, `yyyy/m/d` and `yyyy/m/d h:mm` under ja-JP. A cell that already has a number format keeps it. JavaScript reads a `Date` through its local getters (`getFullYear()` to `getSeconds()`, milliseconds dropped), as Python reads a naive `datetime`. `ws.getDate(cell)` / `get_date` returns a `Date` (Python `datetime`) whose local wall-clock fields equal the serial's calendar fields, so `ws.setValue(cell, ws.getDate(cell))` stores the same value back. A local time that does not exist, inside a daylight-saving gap, resolves as the `Date` constructor does; a time that exists is never shifted. It returns `null` for an empty cell and throws `InvalidArgument` for a cell that is not a number.

::: tip Setting a formula does not compute it
`setFormula()` only mutates the model; the cell is dirty until the next read computes it. `wb.hasDirtyCells()` (Python `has_dirty_cells()`) says whether any cell is dirty. Under Manual calc mode the cell reads `null` until `recalc()`.
:::

`ws.setError(cell, errorCode)` (Python `set_error`) stores an Excel error literal such as `#N/A` as the cell's value. The `ErrorCode` is required, because an omitted code is rejected rather than written as `#NULL!`. A read returns an `ExcelError`.

## Inspect a range

`ws.getFormula(row, col)` (or `ws.getFormula('B3')`) returns the formula in Excel's stored-entry spelling, not the original input text. For example, `1.50` reads back as `1.5`, a unary `+` on a number literal (`+5`) as `5`, and Excel-dropped whitespace is removed; legacy (non-dynamic-array) formulas include Excel's implied `@`. The `@` goes where Excel stores it: never inside an array argument such as those of `LOOKUP` and `INDEX`, and in front of an `INDEX` over an operator expression (`=@INDEX(A1:A5*2,3)`). This normalization also applies to defined names, conditional-format formulas, and data-validation formulas. A leading `=` is always included. `ws.getFormulaR1C1(row, col)` parses the stored formula and formats it relative to the cell, also with a leading `=`. Both return the string, or `null` when no formula is stored. Python uses `get_formula()` and `get_formula_r1c1()` and returns the string or `None`.

Public formula setters reject a malformed non-empty formula before mutating the workbook. Cell formulas, defined names, conditional-format formulas, and data-validation formulas throw `FormulonError` with a parser status (1000–1014; `StatusCode.ParserUnexpectedToken` for most failures) and a `parseError` of `{ code, start, end, line, column }`, where `code` is a `ParseErrorCode` and `start` / `end` are UTF-16 offsets into the text passed in. Python raises `FormulaSyntaxError`, a `FormulonError` and `ValueError` but not an `InvalidArgumentError`, with `parse_error`, a `ParseError` of the same `code`, `start`, `end`, `line` and `column`. Entry also rejects tabs, carriage returns, and whitespace between a built-in function name and `(`. Nonzero number literals outside Excel's numeric range, such as `1E308` or `1E-310`, throw `StatusCode.ParserInvalidNumber` instead of entering calculation as `#NUM!` or `0`. `wb.parseReference(text)` (Python `parse_reference`) throws `StatusCode.ParserInvalidReference` on text that is not a reference instead of returning `null`. A malformed formula that was already stored in an input file is preserved verbatim for round-trip, evaluates to `#NAME?`, and makes `getFormulaR1C1()` throw `StatusCode.ParserUnexpectedToken`; formula setters never create that state. `#NAME?` otherwise means a well-formed formula that names something unknown.

`ws.getCellsInRange(range?, cursor, limit)` (the range is a `CellRect` or `'A1:B2'`, and defaults to the used range) returns `{ cells, nextCursor }` in row-major order. Each entry has `row`, `col`, `formula`, and the current `value`, a native value. The inclusive `range` has `firstRow`, `firstCol`, `lastRow`, and `lastCol`. Omit the cursor for the first page, then pass back `nextCursor` until it is `null`. Omitted or zero `limit` means at most 65,536 entries. Populated cells include formulas, non-blank values, and spill phantoms; styled blanks are not included. In Auto calc mode the enumeration computes dirty cells first.

Python's `ws.get_cells_in_range(range, cursor=None, limit=None)` takes a `CellRect` or an A1 string and returns a `CellsInRange` with `cells` and `next_cursor`; completion is `None`. Treat cursors as continuation tokens, not page numbers. JavaScript cursors must be non-negative safe integers. `ws.getMergesInRange(range)` / `get_merges_in_range()` lists merges intersecting a rectangle.

`wb.listExternalLinks()` / `wb.list_external_links()` enumerate the external-link records in document order; each carries `bookNumber` (Python `book_number`), the 1-based `n` of `[n]` in formula text; the C layer exposes `fm_workbook_get_external_link_count` and `fm_workbook_get_external_link_at`. Entering a bracket- or path-spelled reference to an unregistered external book from a cell, defined name, conditional-format rule, or data-validation rule appends a record without renumbering existing links. A book already present in any letter case is reused.

`ws.listCells(range?)` returns every cell that holds a value or a formula, over the used range or one range (a `CellRect` or `'A1:B2'`), in row-major order, as `RangeCell[]`: formula cells, non-blank values, and spill phantoms. Each `RangeCell` has `row`, `col`, `formula`, `value` (native) and `kind` (the `ValueKind` of the value). Cells that are blank, whether written with `setBlank` or only styled, are not listed. Python's `list_cells()` returns `RangeCell` records. Unlike `getCellsInRange`, it has no cursor or limit, and it is the only enumeration of the sheet's cells; there is no count-and-index pair. `ws.getValues(range?)` / `get_values(range=None)` reads a block as a dense array instead (see [A1 addresses and block access](/api/wasm#a1)); `ws.setValues(a1, values)` writes one.

`ws.getUsedRange()` / `get_used_range()` returns the `CellRect` that bounds the populated cells, or `null` (`None`) for an empty sheet. `ws.iterRows(range?)` / `iter_rows(range=None)` iterates the used range, or one range, one row at a time as arrays of native values, without building the whole grid: `for (const row of ws.iterRows('A1:C100'))`.

The block reads `getValues`, `getTypedValues`, `getCellsInRange`, `iterRows` and `listCells` share one default: an omitted or `null` range is the used range, and a sheet with no used range yields no rows, no cells and an empty page (`getValues` returns `[]`).

To choose among the readers: use `getValues` when you want a dense grid with a slot for every position, blanks included; use `listCells` to enumerate only the cells that hold something; use `iterRows` to stream rows without holding the grid, and use `getCellsInRange` to page through a large range with a cursor and a limit. `getTypedValues(range?)` / `get_typed_values(range=None)` is `getValues` with tagged `Value` elements.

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

References that move with the inserted or deleted range are shifted, including `$`-anchored references; this structural rewrite differs from copying a formula. Surviving ranges shrink or expand as appropriate. A reference that ends up inside deleted space cannot be shifted anywhere, and collapses to `#REF!` rather than quietly pointing at whatever moved up into its place. Per-cell formats inherited by inserted rows or columns can materialize style-only cells.

An insert or delete that cuts through a data table, a legacy array block, or a PivotTable, or that would push one of them or a table past the grid edge, fails with `StatusCode.PreconditionFailed` and leaves the workbook unchanged, as Excel refuses it. Deleting the whole block removes it instead.

The panel below runs these calls against a live sheet. Selecting a cell moves the target row or column with it, and both formula lists are read back out of the workbook either side of the call — so what you see is the formula text the engine holds, including the ones it rewrote and the ones it broke.

<StructureDemo />

An inserted row inherits the row style, custom height, per-cell formats, and any sparklines hosted on the row above. An inserted column inherits the width, column style, per-cell formats, and any sparklines hosted on the column to its left. Hidden state and outline level are not inherited; an insert at the first row or column has no preceding neighbour and inherits nothing. Structural edits also move the ranges kept verbatim for a lossless save: `x14` conditional-format and validation blocks, sparkline groups, protected ranges, scenarios, sort state, cell watches, ignored-error ranges, and web-publish ranges. A row or column insert or delete also moves form controls and embedded OLE objects as Excel does, in `.xlsx` and `.xlsb`: the worksheet's control and object anchors, their drawing-part anchors and the legacy VML shape move together. An object that moves and sizes with cells moves each corner; one that only moves shifts with the cells before it and keeps its size in rows and columns. A delete that covers every row, or every column, of an object that moves and sizes with cells removes it, with its VML shape and the parts only it used.

### Insert and delete cells {#cells-shift}

`ws.insertCells(range, shift)` and `ws.deleteCells(range, shift)` (Python `insert_cells`, `delete_cells`) shift part of a sheet instead of whole rows or columns. `range` is a `CellRect` or an A1 range, and `shift` is a `CellShift`: `Down` or `Right` to insert, `Up` or `Left` to delete (`ws.insertCells('B2:C3', CellShift.Down)`; Python `CellShift.DOWN`). An insert opens blank cells over `range` and moves the cells of the band, the columns of `range` for `Down` and its rows for `Right`, from the range's edge to the end of the grid by the height or width of `range`. A delete removes the cells and pulls the rest of the band into the gap. A range that covers every column behaves as `insertRows` or `deleteRows`, and one that covers every row as `insertColumns` or `deleteColumns`.

A reference follows the move only when its extent across the band lies wholly inside the band: past the edge it moves, across the edge it stretches (an insert) or shrinks (a delete), and a reference that crosses the band, a whole-column reference and a whole-row reference keep their address. A reference wholly inside deleted cells becomes `#REF!`. Conditional-format and validation ranges that cross the moving region split into one range per part, notes and threaded comments move with their cells, a merge inside the region moves, and a merge that crosses it is unmerged. Inserted cells take the format of the cell above (`Down`) or to the left (`Right`). Row and column layout, page breaks, drawing anchors and the sheet view do not move.

`Up` or `Left` for an insert, `Down` or `Right` for a delete, a shift outside the enum, and a whole-column range with `Down` (a whole-row range with `Right`) throw `StatusCode.InvalidArgument`. The call throws `StatusCode.PreconditionFailed` and leaves the workbook unchanged when the region meets a table, a multi-cell array formula or a data table that extends beyond the band, when it straddles a PivotTable, or when an insert would push a cell holding a value or formula off the grid.

## Names, merges, hyperlinks, and outlines

::: code-group

```js run [JavaScript]
import createFormulon from '@libraz/formulon'

const formulon = await createFormulon()
using wb = formulon.Workbook.createDefault()
const ws = wb.sheet(0)
ws.setValues('A1', [[10], [20], [30]])
wb.setDefinedName({ name: 'Sales', formula: 'Sheet1!$A$1:$A$3' }) // workbook scope
wb.setDefinedName({ name: 'Rate', formula: '0.1', scope: 0 }) // local to sheet 0
ws.setFormula('B1', '=SUM(Sales)*(1+Rate)')
ws.addMerge('A5:C5')
ws.setHyperlink({ target: 'https://formulon.libraz.net', display: 'Docs', range: 'A6' })
ws.setHyperlink({ target: null, display: 'Back to top', location: 'Sheet1!A1', range: 'A7' })
ws.setRowHidden(2, 2, true) // first row, last row
ws.setColumnOutline(3, 5, 1) // first column, last column, level
console.log(ws.getValue('B1')) // 66
```

```python run [Python]
from formulon import DefinedNameInput, HyperlinkInput, Workbook

with Workbook.create_default() as wb:
    ws = wb[0]
    ws["A1:A3"] = [[10], [20], [30]]
    wb.set_defined_name(DefinedNameInput("Sales", "Sheet1!$A$1:$A$3"))  # workbook scope
    wb.set_defined_name(DefinedNameInput("Rate", "0.1", scope=0))  # local to sheet 0
    ws["B1"] = "=SUM(Sales)*(1+Rate)"
    ws.add_merge("A5:C5")
    ws.set_hyperlink(HyperlinkInput(range="A6", target="https://formulon.libraz.net", display="Docs"))
    ws.set_hyperlink(HyperlinkInput(range="A7", target=None, display="Back to top", location="Sheet1!A1"))
    ws.set_row_hidden(2, 2, True)
    ws.set_column_outline(3, 5, 1)
    print(ws["B1"])  # 66.0
```

:::

- `wb.setDefinedName({ name, formula, scope, comment, hidden })` writes one name. `scope` is a `SheetRef` (an index, a name, or a `Sheet`) for a name local to that sheet; an omitted or `null` `scope` is workbook scope. A defined-name formula is accepted with or without a leading `=` and read back with it; a formula that starts with `==` is rejected with `StatusCode.ParserUnexpectedToken`, and an empty formula with `StatusCode.InvalidArgument` (remove a name with `wb.removeDefinedName(name, scope?)`). `wb.listDefinedNames()` enumerates names with their `scope` (`null` for workbook scope, otherwise the index of the sheet the name is local to), and `wb.getDefinedName(name, scope?)` returns one or `null`; `scope` takes the same values as on `setDefinedName`. Python uses `set_defined_name(DefinedNameInput(...))`, `list_defined_names()`, and `get_defined_name(name, scope=None)`.
- `comment` and `hidden` are part of the same record. Names compare by Unicode simple case folding, so `Budget` and `BUDGET` are the same name, and a formula's `=ä` resolves a name `Ä`; every named collection (tables, table and cell styles, protected ranges, pivots, slicers and people included) follows the same rule. Writing a name that already exists in that scope replaces it as a whole, so an omitted `comment` or `hidden` returns to its default (no comment, visible); pass the attributes again when only the formula changes.
- `ws.listMerges()` lists every merge on a sheet. `ws.removeMerge(range)` removes each merge that overlaps the range (`'A1:B2'` also works) and throws `StatusCode.NotFound` when none does, and `ws.clearMerges()` removes all of them.
- `ws.setHyperlink(link)` (Python `set_hyperlink`) sets the hyperlink covering exactly `link.range`, which is required. A link on that same range is replaced in place; any other is appended, so overlapping links coexist, as in Excel. A hyperlink takes a URL as `target`, or a `null` `target` and an A1 `location` for a destination inside the workbook. `ws.listHyperlinks()` reads them back in the order they were added (file order after a load), each with its `range` and a `null` `target` for an in-workbook link, and `ws.getHyperlink(cell)` reads the earliest-added link that covers the cell. `ws.removeHyperlink(range)` removes every link that intersects the range, each one whole, and throws `StatusCode.NotFound` when none does; `ws.clearHyperlinks()` removes them all (`clear*` does nothing when there is nothing to clear). `ws.removeHyperlinkAt(index)` removes one link and `ws.insertHyperlinkAt(index, link)` puts one in at a position (Python `remove_hyperlink`, `remove_hyperlink_at`, `insert_hyperlink_at`); `index` is the position in the order `listHyperlinks()` returns. [Hyperlink ranges](#hyperlink-ranges) covers the cell style and the stored target.
- `ws.setRowHidden()` / `setColumnHidden()` and `setRowOutline()` / `setColumnOutline()` take an inclusive span `(first, last, ...)` and change layout only. The outline level runs from 0 to 7, the deepest Excel stores; a higher level fails with `StatusCode.InvalidArgument`. Ordinary formulas still read hidden rows, as `SUM` does above; `SUBTOTAL` 101–111 skips them.
- `ws.setRowCollapsed()` / `setColumnCollapsed()` (Python: `set_row_collapsed()` / `set_column_collapsed()`) set the `collapsed` flag on the row or column that summarises an outline group, and `ws.listRowOverrides()` / `ws.listColumnOverrides()` report it. `<sheetFormatPr outlineLevelRow outlineLevelCol>` is derived from the deepest row and column levels on every save, XLSX and XLSB, so Excel shows the outline gutter's symbols.
- `ws.getSheetProtection()` returns the `<sheetProtection>` record, or `null` when the sheet is unprotected. `ws.setSheetProtection(input)` replaces the record as a whole and `ws.setSheetProtection(null)` removes protection; `ws.updateSheetProtection(patch)` changes only the keys it names. The `allow*` flags start from Excel's defaults: selecting locked and unlocked cells is allowed and everything else is not, so `ws.setSheetProtection({ allowFormatCells: true })` protects the sheet and also lets users format cells. The engine stores the flags and does not enforce locks.

Python uses the snake_case form of each name.

## Layout, styles, and metadata

`Workbook.createDefault()` (and `fm_workbook_create_default`) starts with Excel's minimum style table: font, border, and cell-style index `0`, plus fill index `0` (`none`) and `1` (`gray125`). The first non-duplicate `wb.ooxml.addFont()` or `wb.ooxml.addBorder()` then returns `1`, and the first new `wb.ooxml.addFill()` returns `2`. `createForProfile()` may already have a phonetic font at index `1` for a CJK locale, so always use the returned index instead of assuming a new style table starts empty.

`ws.updateCellFormat(range, patch)` is the high-level way to format cells: one call merges a number format, font, fill, border, alignment and protection patch into every cell of the range, and `ws.getCellFormat(cell)` reads the resulting `CellFormat`. An omitted key keeps its value, and `null` (Python `None`) clears a nullable key. A whole-column (`"D:D"`), whole-row (`"3:3"`) or whole-sheet range formats that axis, so cells entered there later take the format. Equal formats share one style record, so the index calls below, which live on `wb.ooxml` and `ws.ooxml`, are for code that manages `cellXfs` itself. A column or row is formatted with `ws.updateCellFormat('B:B', patch)` or `ws.updateCellFormat('3:3', patch)`; a colour in a patch is a `'#RRGGBB'` string or a `Color`. Python spells it `ws.update_cell_format(range, number_format=..., font={...})`; see [Read and write values](/tasks/cells#format-cells).

The part-level members (the font, fill, border, number-format and XF tables, differential formats and passthrough parts) are reached through `wb.ooxml`, and the XF indexes of cells, rows and columns and the XML fragments of worksheet elements through `ws.ooxml` (Python `wb.ooxml.get_font(...)`, `ws.ooxml.get_auto_filter_xml()`). `wb.setDefaultFont()` replaces font slot `0`. `wb.ooxml.setFont()` replaces any existing font slot in place. `Font.scheme` preserves its theme-font link on load, and a save writes a theme-linked font under the theme's face for the profile's script ([File formats](/workbook/file-formats#fonts-and-styles-in-a-saved-file)). A font patch that names a different face (`updateCellFormat`, `font.name`) without stating `scheme` also sets `scheme` to `None`, as Excel does when the font name changes, because a theme-linked font is drawn with the theme's face whatever name it stores. A size-only or same-name patch keeps the link, a stated `scheme` wins, and `charset` is kept unless stated. `setDefaultFont`, `wb.ooxml.setFont` and `addFont` write exactly the record they are given. A cell's effective formatting can also come from its row or column; an explicit cell style `0` overrides those defaults and is distinct from an unstyled cell.

`ws.ooxml.setColumnXfIndex()` / `set_column_xf_index()` and `ws.ooxml.setRowXfIndex()` / `set_row_xf_index()` replace the style XF over an inclusive span `(first, last, xfIndex)` or an A1 span (`'B:D'`, `'3:5'`) with the index. `ws.ooxml.getColumnXfIndex(col)` and `getRowXfIndex(row)` read the index back, `null` when there is none. Their `resetColumnXfIndex()` / `resetRowXfIndex()` counterparts remove only that style assignment and retain the span's width or height, hidden, and outline attributes. A later value in an unstyled cell can take the column or row style; a row style wins when both cover the cell.

`ws.ooxml.setCellXfIndex(row, col, 0)` is an explicit Normal style and wins over row and column styles. A blank cell exists only while it has a format of its own: a non-default format, or an explicit default that overrides a row or column format. Setting `0` on a blank with no row or column format under it therefore stores nothing, and `setBlank` on a blank without its own format removes the cell. `ws.ooxml.resetCellXfIndex()` / `reset_cell_xf_index()` removes the direct assignment so a blank cell inherits its row or column style again, and removes a blank that had only that format; an explicit default whose row or column format is removed later stays in memory but is not saved, and a `restoreRangeXfs` after that removal does not bring it back; it keeps the value, formula, and comments, and an absent cell stays absent. A non-blank cell keeps owning the default XF. `ws.ooxml.getCellXfIndex(cell)` (Python `get_cell_xf_index`) reads the cell's own XF index: `0` for a cell with content and no format of its own, and `null` (`None`) where the address has neither content nor a format of its own, which includes a blank that only inherits a row or column format. `ws.ooxml.listCellXfIndices(range?)` (Python `list_cell_xf_indices`) lists the cells whose own format is not `0`, formatted blanks included, which `listCells` leaves out. Use `ws.ooxml.getEffectiveStyle(row, col).source` / `get_effective_style(row, col).source` to distinguish an inherited style from a direct cell assignment.

`wb.setCellStyle(record)` in JavaScript takes a `CellStyleInput`: `name` is required, and `styleXfIndex`, `builtinId`, `outlineLevel`, `hidden` and `customBuiltin` are optional. The `CellStyle` that `getCellStyle` returns passes back as is. Python uses `wb.set_cell_style(CellStyle(...))` with snake-case fields. The XF identifies a named-style base, not a cell XF. `wb.removeCellStyle(name)` / `remove_cell_style(name)` removes a named style. All three find a built-in style by its stored name or by its name in the workbook profile's language, so `getCellStyle('Comma')` and, under `ja_JP`, `getCellStyle('桁区切り [0.00]')` read the same record. `setCellStyle` on a built-in style keeps its `builtinId` and `outlineLevel`, and fails with `StatusCode.AlreadyExists` when the record carries a different `builtinId`. `wb.ooxml.setCellStyleXf()` marks every built-in style that uses the changed slot `customBuiltin`, as Excel does when a built-in style's format is edited, so a save keeps it. How a save writes the styles is under [File formats](/workbook/file-formats#fonts-and-styles-in-a-saved-file). See [Presentation and geometry](/workbook/presentation) for themes, resolved colors, effective styles, and display text.

Phonetic guides can be read and written as an ordered set of UTF-16 text spans with `ws.getCellPhoneticRuns(row, col)` / `ws.setCellPhoneticRuns(row, col, runs)` (Python `get_cell_phonetic_runs()` / `set_cell_phonetic_runs()`). `ws.getCellPhoneticProperties()` / `ws.setCellPhoneticProperties()` separately control the ruby font, kana form, and alignment. Writing a cell value clears both its readings and its properties.

### Named cell styles

A named cell style is an entry in Excel's Cell Styles gallery. It has two parts: a style XF in the `<cellStyleXfs>` table that carries the format, and a `CellStyle` record that gives that XF a name. Cells that use the style point at it through the `styleXfIndex` of their own XF. The style XF table is under `wb.ooxml`, and the named styles are on `wb`.

::: code-group

```js run [JavaScript]
import createFormulon, { HorizontalAlign, VerticalAlign } from '@libraz/formulon'

const formulon = await createFormulon()
using wb = formulon.Workbook.createDefault()
const ws = wb.sheet(0)

const plain = {
  fillIndex: 0, borderIndex: 0, numFmtId: 0,
  horizontal: HorizontalAlign.General, vertical: VerticalAlign.Bottom, wrapText: false,
}
const fontIndex = wb.ooxml.addFont({ ...wb.ooxml.getFont(0), bold: true })
const styleXf = wb.ooxml.addCellStyleXf({ ...plain, fontIndex })
wb.setCellStyle({ name: 'Emphasis', styleXfIndex: styleXf })

// A cell XF that inherits from the style, applied to A1.
const cellXf = wb.ooxml.addCellXf({ ...plain, fontIndex, styleXfIndex: styleXf })
ws.setValue('A1', 'Total')
ws.ooxml.setCellXfIndex('A1', cellXf)
console.log(ws.getCellFormat('A1').font.bold) // true
```

```python run [Python]
import dataclasses

from formulon import CellStyle, CellXfInput, HorizontalAlign, VerticalAlign, Workbook

with Workbook.create_default() as wb:
    ws = wb[0]
    plain = CellXfInput(
        font_index=0, fill_index=0, border_index=0, num_fmt_id=0,
        horizontal=HorizontalAlign.GENERAL, vertical=VerticalAlign.BOTTOM,
        wrap_text=False,
    )
    font_index = wb.ooxml.add_font(dataclasses.replace(wb.ooxml.get_font(0), bold=True))
    style_xf = wb.ooxml.add_cell_style_xf(dataclasses.replace(plain, font_index=font_index))
    wb.set_cell_style(CellStyle(name='Emphasis', style_xf_index=style_xf))

    # A cell XF that inherits from the style, applied to A1.
    cell_xf = wb.ooxml.add_cell_xf(dataclasses.replace(plain, font_index=font_index, style_xf_index=style_xf))
    ws['A1'] = 'Total'
    ws.ooxml.set_cell_xf_index('A1', cell_xf)
    print(ws.get_cell_format('A1').font.bold)  # True
```

:::

`wb.getCellStyle(name)` returns the record for a name, or `null` (Python `None`), and `listCellStyles()` lists every named style in file order. `wb.ooxml.listCellStyleXfs()` and `getCellStyleXf(index)` read the style XF table; `setCellStyle` with an existing name replaces that entry. Python spells these `get_cell_style`, `list_cell_styles`, `list_cell_style_xfs` and `get_cell_style_xf`.

`ws.setRowAutoHeight(first, last, heightPt)` (Python `set_row_auto_height`) stores `heightPt`, in points, as the cached automatic height of rows `first` to `last`: the rows keep following their content and font, unlike `setRowHeight`, which fixes a manual height. A span string such as `'3:5'` works in place of the two indices.

### Workbook settings and protection

`<calcPr>` settings have typed accessors on `wb`: `getFullPrecision()` / `setFullPrecision()` (false means "set precision as displayed"), `getCalcOnSave()` / `setCalcOnSave()`, and `getRefMode()` / `setRefMode()` with `RefMode.A1` or `RefMode.R1C1`. They record the workbook's state and do not change evaluation. The other `<calcPr>` attributes are kept across a resave. `getLocation()` / `setLocation({ directory, fileName })` (Python `get_location()` / `set_location(WorkbookLocationInput(file_name=..., directory=...))`) hold where the workbook is saved as a `WorkbookLocation`: `fileName` with its extension, and `directory`, the folder, or `null` for a name without one. `getLocation()` is `null` until a location is set, and loading from bytes leaves it unset; the command-line tools set it from the input path made absolute, and `recalc -o` sets it to the output path before saving. The location is metadata only and never touches a file system. The folder is absolute and stored in a canonical form, POSIX (`/a/b`), drive (`C:\a\` reads back `C:/a`) or UNC (`//server/share/a`); a relative folder or a file name without a workbook extension throws `StatusCode.InvalidArgument`. While a file name is set, a reference to the workbook's own defined name reads `Book.xlsx!Name` rather than `[0]!Name`, and `[Book.xlsx]Sheet1!A1` entered in a formula means this workbook, with no external link. The folder drives `CELL("filename")`, which reads `""` until one is set, the folder path written into a saved file, and the relative form of local hyperlink targets on save. `wb.formatReference(range, { sheetName, absolute })` (Python `format_reference(range, *, sheet_name=None, absolute=False)`) writes `range`, an A1 string, a `CellRect` or a `ParsedReference`, as A1 text; `sheetName` sets the qualifier (it overrides the sheet name of a `ParsedReference`), and `absolute` writes `$` anchors. `getDate1904()` / `setDate1904()` read and switch the date system. Switching does not convert stored serials, so every date shifts by 1462 days. Python uses `get_full_precision()`, `get_calc_on_save()`, `get_ref_mode()`, and `get_date1904()` with matching `set_` methods.

`getWorkbookProtection()` / `setWorkbookProtection(protection)` read and replace `<workbookProtection>`; the argument is a `WorkbookProtectionInput` whose every key is optional (an omitted flag is `false`, an omitted spin count `0`, an omitted or `null` string absent), and the `WorkbookProtection` a read returns passes back as is. The keys are `lockStructure`, `lockWindows`, `lockRevision`, the legacy password hashes, and the `workbook*` and `revisions*` algorithm, hash, salt, and spin-count fields. Hashes are stored as the host computes them, the engine does not enforce the locks, and attributes the record does not model are kept. An all-empty record removes the element. Python uses `get_workbook_protection()` / `set_workbook_protection()` with a `WorkbookProtectionInput` or a `WorkbookProtection`.

A sheet's `<protectedRange>` entries are listed with `ws.listProtectedRanges()` and managed with `ws.addProtectedRange(input)`, `ws.updateProtectedRange(protectedRange, patch)`, and `ws.removeProtectedRange(protectedRange)`, where `protectedRange` is the entry's index or its name. Each entry has a `name` (non-empty and unique on the sheet), a `ranges` list of one or more `CellRect` rectangles or A1 ranges (or one A1 string), and the password hash, algorithm, salt, spin count, and security descriptor fields. The ranges move with row and column edits. An update changes only the keys the patch names; leaving `ranges` out keeps the stored ranges, including any the engine could not parse, and an empty `ranges` fails with `StatusCode.InvalidArgument`. On add, `name` and `ranges` are required and every other key is absent when omitted (`ProtectedRangeInput`). A `name` outside 1 to 255 UTF-16 units or more than 8,191 rectangles fails with `StatusCode.InvalidArgument`, the limits Excel keeps; a loaded range beyond them reads back as stored. `<securityDescriptor>` child elements of a protected range in an `.xlsx` are read as its security descriptor and written back as the attribute, as Excel does. A `ProtectedRange` read back from `listProtectedRanges()` can be passed as the input or the patch, and `null` clears any of the five password fields, `legacyPasswordHash` included. Python uses `list_protected_ranges()`, `add_protected_range()`, `update_protected_range()` (keyword-only, defaulting to `UNCHANGED`), and `remove_protected_range()`.

### Tables and AutoFilter

WASM, Native Node, and Python can author worksheet tables on a sheet. `ws.addTable(input)` (Python `add_table()`) returns a `Table` handle, `ws.table(ref)` looks one up, `ws.listTables()` lists them, and `ws.removeTable(ref)` removes one. `ref` is the table's index on that sheet, the position `ws.listTables()` reports, its `name` (`ws.removeTable('Sales')`), or a `Table`; an unknown name throws `StatusCode.NotFound`. `wb.table(name)` finds a table by name on any sheet, because a table name is unique in the workbook. A new table takes the workbook's `tableStyleName` default (`wb.updateTableStyleDefaults({ tableStyleName: 'TableStyleLight9' })`) when `styleName` is omitted, and `TableStyleMedium2` with row stripes when none is set; a new pivot takes `pivotStyleName` from the same defaults. The handle follows its table when tables are added or removed, rows or columns are edited, or the table is renamed, and once the table is removed every member but `workbook` throws `StatusCode.NotFound`. When given, the table's `columns` list has exactly one name per column in `range`; with a header row, each header cell that holds text must already carry its name, an empty one receives it, and without `columns` the names come from the header cells. A `range` of only the header row gets one blank data row below it, moving occupied cells in the table's columns down, and throws `StatusCode.PreconditionFailed` on the last row of the grid. Partial updates preserve omitted metadata, and an existing table AutoFilter is retargeted by changing only the table's `range`.

Creating or renaming a table throws `StatusCode.InvalidArgument` for a `displayName` Excel would not accept: a cell address such as `T1`, a name starting with an R1C1 reference in the profile's letters, such as `R2D2` (`Z1S1x` under a German profile), `TRUE` or `FALSE`, a leading digit, a space, or a name another table or a defined name already uses. Names compare by Unicode simple case folding, so `Sales` and `SALES` collide. Creating one also refuses a range that overlaps another table, a PivotTable, a data table or a multi-cell array formula, or that cuts through merged cells. Merged cells wholly inside the range are unmerged, as in Excel. Changing a table's `range` refuses the same overlaps and any merged cell in the new range, keeps the first row where it is, and keeps at least one data row under a header row.

`table.name` is the name formulas and `wb.table()` use, and `table.rename('Rev')` changes it. `table.getProperties()` returns a `TableProperties` record with the `headerRow` and `totalsRow` flags (booleans) and each column's `totalsRowFunction`, `totalsRowLabel`, `totalsRowFormula`, and `calculatedFormula`; Python's `table.get_properties()` yields the same fields. `table.getStyleOptions()` returns the table's `<tableStyleInfo>` (`styleName`, `showFirstColumn`, `showLastColumn`, `showRowStripes`, `showColumnStripes`) and `table.updateStyleOptions(patch)` changes only the keys it names; `styleName: null` removes the style. `table.renameColumn(column, name)` (Python `rename_column`) renames one column by its 0-based position, as typing over its header cell does, and returns the final name: an empty name takes the profile's `Column<N>`, a duplicate gains the lowest unused number from 2, and structured references to the column follow. `table.update(patch)` changes only the keys the patch names: the `headerRow` / `totalsRow` flags, `columns`, and `range`, which resizes the table and takes an A1 string or a `SheetRect` on the table's own sheet. `table.update({ headerRow: false })` deletes the header cells, formatting included, shrinks the range by its top row and drops the table's AutoFilter, keeping the column names; while it is off, `[#Headers]` references read `#REF!`, and a table without data rows refuses it with `StatusCode.PreconditionFailed`. `update({ headerRow: true })` writes the names into the row above when it is empty within the table's columns, growing the table upward, and otherwise moves the table's columns down one row from the first data row and writes them into the freed row. `table.update({ totalsRow: true })` (Python `update(totals_row=True)`) adds the totals row below the table: the range grows by one row, the data rows stay, and each column's totals cell is written in the new row. A table that has never shown its totals row, or lost it to a row delete, gets Excel's defaults: a label in the first column in the profile's language, and in the last column `Sum` when every data cell is a number that is not a date, otherwise `Count` (a one-column table gets only the function). Otherwise each column's saved settings are restored. The cells below the table's columns move down one row, as `insertCells` with `CellShift.Down` does. When a merge, another table, a pivot, a multi-cell array formula or a data table straddles the table's columns below it, nothing moves and the row directly below is used if it is free; otherwise, or when the table ends on the last row of the grid, the call throws `StatusCode.PreconditionFailed` and changes nothing. `update({ totalsRow: false })` removes the totals row and shrinks the range by one row. A toggle that changes nothing is a no-op. A patch applies its toggles first, the header row and then the totals row, and checks `range` and `columns` against the toggled shape; a `range` whose first row is not that shape's first row throws `StatusCode.InvalidArgument`, and any refusal leaves the whole patch unapplied. In Python these are keyword arguments defaulting to `UNCHANGED`. `table.update({ columns })` (Python: `update(columns=[TableColumnPatch(...)])`) patches column `i` with element `i`, through the keys `totalsRowFunction`, `totalsRowLabel`, `totalsRowFormula`, and `calculatedFormula`; an omitted key keeps the setting, `null` clears it, `{}` leaves a column alone, and an array longer than the table throws `StatusCode.IndexOutOfRange`. `TableTotalsRowFunction.Custom` requires a non-empty `totalsRowFormula`, an empty string is `StatusCode.InvalidArgument`, and the `TableColumn` a read returns passes as an element (its `name` is ignored). `totalsRowFunction` is a `TableTotalsRowFunction` (`None` (0), `Sum`, `Min`, `Max`, `Average`, `Count`, `CountNumbers`, `StdDev`, `Var`, `Custom` (9)). While the totals row is shown, the column's totals cell follows: `SUBTOTAL(109,Table[Column])` and the other 1xx codes for a built-in function, the formula for a custom one, else the label as text. Writing to the totals cell updates the column in turn: text or a number becomes the label, the engine's own `SUBTOTAL` 1xx formula becomes that function, any other formula is `Custom`, and clearing the cell sets `None`. [Insert rows and columns into a table](/tasks/tables#insert-rows-and-columns) covers calculated columns. `addTable({ totalsRow: true })` takes a `range` that already includes the totals row. `ws.deleteRows` and `ws.deleteCells` follow Excel's table rules: a span holding the header row but not the whole table throws `StatusCode.PreconditionFailed`, a span over every data row keeps the first data row emptied, and a span over the totals row turns it off and clears every column's totals settings ([Delete rows from a table](/tasks/tables#delete-rows-from-a-table)).

Passing `name` to `table.update()` (Python: `table.update(name=...)`; C: `fm_sheet_rename_table`) renames the table and rewrites structured references to the old name in cell formulas, defined names, conditional formats, data validations, calculated-column and totals-row formulas, and chart series. A pivot cache sourced from the table follows. A bare table name used as a reference is not rewritten, and the update is all-or-nothing.

`table.insertRows(first?, last?)` and `table.insertColumns(first?, last?)` (Python `insert_rows`, `insert_columns`) insert rows or columns inside a table, as Excel's table row and column insert do. The positions count data rows and table columns, not sheet rows and columns, and with no argument one row is appended above the totals row, or one column after the last. Only the cells of the table's own columns (or rows) move, so data beside the table stays put, while formulas and structured references follow. New rows take the formula of a calculated column; new columns are named from their left neighbour or the profile's `Column<N>`. A `first` that is negative or past the count throws `StatusCode.IndexOutOfRange`, a `last` below `first` or outside the grid throws `StatusCode.InvalidArgument`, and a `last` without `first` is a `TypeError`. See [Insert rows and columns into a table](/tasks/tables#insert-rows-and-columns) for the totals-row case and the failures.

::: code-group

```js run [JavaScript]
import createFormulon from '@libraz/formulon'

const formulon = await createFormulon()
using wb = formulon.Workbook.createDefault()
const ws = wb.sheet(0)
ws.setValues('A1', [['Region', 'Sales'], ['East', 120], ['West', 90]])
const table = ws.addTable({ range: 'A1:B3', name: 'Sales' })
ws.setFormula('D1', '=B3')
table.insertRows(1) // one data row before "West"
table.insertColumns() // one column after "Sales"
console.log(ws.getFormula('E1'), JSON.stringify(ws.getValues('A1:C1'))) // =B4 [["Region","Sales","Column1"]]
```

```python run [Python]
from formulon import TableInput, Workbook

with Workbook.create_default() as wb:
    ws = wb[0]
    ws["A1:B3"] = [["Region", "Sales"], ["East", 120], ["West", 90]]
    table = ws.add_table(TableInput(range="A1:B3", name="Sales"))
    ws.set_formula("D1", "=B3")
    table.insert_rows(1)  # one data row before "West"
    table.insert_columns()  # one column after "Sales"
    print(ws.get_formula("E1"), ws["A1:C1"])  # =B4 [['Region', 'Sales', 'Column1']]
```

:::

Custom table and PivotTable styles are listed with `wb.listTableStyles()`, read by name with `getTableStyle(name)`, added or replaced by name with `setTableStyle(style)`, and removed with `removeTableStyle(name)`. Python uses `list_table_styles()`, `get_table_style()`, `set_table_style()`, and `remove_table_style()`. A style is a name, `table` and `pivot` flags saying which objects may use it (both `true` when omitted), and one `elements` entry per formatted region, `{ type, size?, dxfIndex? }`, where `type` is a `TableStyleElementType` (`WholeTable`, `HeaderRow`, `FirstRowStripe`, and so on), `size` is the stripe band size (1 when omitted), and `dxfIndex` points at a differential format (`null` or omitted lists the region without formatting). `setTableStyle` takes a `TableStyleInput`, and the `TableStyle` that `getTableStyle` returns passes back as is. The name must not be a built-in table, PivotTable or slicer style name, and each element type may appear once; an element `dxfIndex` past the workbook's differential formats fails with `StatusCode.IndexOutOfRange`. A loaded file's custom style whose name is a built-in one is dropped, as the desktop application drops it, and the tables and PivotTables naming it keep the name. Removing a style moves every table that used it to the default table style and every PivotTable to the default PivotTable style, whatever the style's flags say, and a default that named it reverts to `TableStyleMedium2` / `PivotStyleLight16`. `getTableStyleDefaults()` / `updateTableStyleDefaults({ tableStyleName, pivotStyleName })` read and write the workbook's default table and PivotTable style names; `null` unsets one, and an empty string fails with `StatusCode.InvalidArgument`.

Style names are checked where a table or PivotTable takes one. `addTable`, `table.updateStyleOptions`, `pivot.updateStyleOptions` and `updateTableStyleDefaults` refuse a custom style whose `table` / `pivot` flag excludes that kind, and a built-in slicer style, with `StatusCode.InvalidArgument`. `addTable` without a style name and `addPivot` fail with `StatusCode.PreconditionFailed` when the workbook default excludes their kind. `setTableStyle` that replaces a style so that its flags exclude a kind one of its users still has fails with `StatusCode.PreconditionFailed` and changes nothing.

Worksheet-level AutoFilter XML is available as an opaque, complete `<autoFilter>` fragment. `ws.ooxml.getAutoFilterXml()` / `ws.ooxml.setAutoFilterXml()` (Python `ws.ooxml.get_auto_filter_xml()` / `set_auto_filter_xml()`) read and write it. Filter criteria, sort state, and extension payloads are preserved verbatim. An empty fragment clears the AutoFilter; a non-empty replacement must be a complete `<autoFilter>` element.

WASM, Native Node, and Python also expose typed sheet and table AutoFilters. Setting criteria does not change row visibility; evaluate them to inspect the result or apply them to hide and unhide rows. See [Filters and validation](/workbook/filters-validation) for the distinction between setting, applying, clearing, and removing filters.

Row and column insert/delete operations move sheet and table AutoFilter ranges with their cells and remove a filter if an edit consumes its entire range. Filter-column offsets shift when columns are inserted or deleted inside the filtered range.

Sheet visibility is a three-state value. JavaScript uses `SheetVisibility.Visible`, `Hidden`, and `VeryHidden` with `ws.setVisibility(visibility)`; Python uses `ws.set_visibility(visibility)`. `ws.getVisibility()` / `get_visibility()` reports it, and the view record has no `visibility` key. A value outside the enum, throws `StatusCode.InvalidArgument`; hiding the only visible sheet throws `StatusCode.PreconditionFailed`.

### Author worksheet print settings

The `Sheet` handle has typed setters for page setup, margins, print options, header/footer, print area, print titles, and manual row/column breaks (`updatePageSetup()`, `updatePageMargins()`, `updatePrintOptions()`, `updateHeaderFooter()`, `setPrintArea()`, `setPrintTitles()`, `setRowBreak()`, and `setColumnBreak()`). `setRowBreak(row, { first?, last?, manual? })` sets the break before a row and `setRowBreak(row, null)` removes it; `setColumnBreak` works the same way for columns. The `update*` methods take a patch: an omitted key keeps its value, and a header or footer text field is cleared by `null` or `''`. No other key has a cleared form: `null` for a flag or a number, such as `differentOddEven` or `leftIn`, throws `TypeError`. Margins are in inches (`leftIn`, `rightIn`, `topIn`, `bottomIn`, `headerIn`, `footerIn`) and the print scale is a percentage (`scalePct`). `getPrintArea()` returns `null` when no print area is set. Python exposes the corresponding `update_page_setup()`, `update_page_margins()`, `update_print_options()`, `update_header_footer()`, `set_print_area()`, `set_print_titles()`, `set_row_break()`, and `set_column_break()` methods. Raw XML setters such as `ws.ooxml.setPageSetupXml()` remain available for unmodeled fields, and malformed fragments are rejected. Header/footer section strings use Excel's decoded syntax; write a literal ampersand as `&&`.

Each setter has a getter that reads the settings back: `getPageSetup()`, `getPageMargins()`, `getPrintOptions()`, `getHeaderFooter()` and `getPrintTitles()` (`null` when none is set), and in Python `get_page_setup()`, `get_page_margins()`, `get_print_options()`, `get_header_footer()` and `get_print_titles()`. `ws.listRowBreaks()` and `ws.listColumnBreaks()` list the breaks as `{ row, first, last, manual }` and `{ col, first, last, manual }`, where `first` and `last` are the span the break covers; `clearBreaks()` removes them all (Python `list_row_breaks()`, `list_column_breaks()`, `clear_breaks()`). The raw XML of the worksheet elements the typed setters cover has matching readers on `ws.ooxml`: `getPageMarginsXml()`, `getPrintOptionsXml()`, `getHeaderFooterXml()` and `getSheetPrXml()`, each `null` when the element is absent, with `set…Xml()` writers (Python `get_page_margins_xml()` and so on).

`ws.ooxml.setRangeXfIndex(range, xfIndex)` (Python `ws.ooxml.set_range_xf_index(range, xf_index)`) applies a cell-style XF index across an inclusive rectangle in one call. Blank cells take it as their own format, which is useful for ruling an empty report area; they are stored as runs of columns in each row, so a rectangle costs memory in proportion to its rows. Whole rows or whole columns are written as row or column formats and add no cells, so `getCellXfIndex` reads `null` there while the effective style shows the format. Setting `0` leaves a blank only where it overrides a row or column format. An index past the cell-XF table throws `StatusCode.IndexOutOfRange`, checked first. Any rectangle up to 134,217,728 cells is accepted; a larger one that is not a whole row or column selection throws `StatusCode.SecurityResourceLimit` (Python `SecurityError`) and changes nothing.

### Attribute-only range styles

`ws.ooxml.getRangeXfBases(range)` / `get_range_xf_bases(range)` lists, in ascending order, every cell XF that some cell of the selection resolves to: the XF of each cell that carries its own, and the row, column, or default (`0`) style of the rest. A selection wholly covered by styled cells does not list `0`, and a column style shadowed everywhere by row styles is not listed. For an attribute-only change, read those bases, build the patched XFs with `wb.ooxml.addFont()` / `wb.ooxml.addCellXf()` (Python: `add_font()` / `add_cell_xf()`), then pass the pairs to `ws.ooxml.remapRangeXfs(range, mapping)`, where `mapping` is a `Map` from the former XF to the new one (a plain object throws `TypeError`); Python's `remap_range_xfs(range, mapping)` takes a `{from_xf: to_xf}` dict. Take a `snapshotRangeXfs()` / `snapshot_range_xfs()` first when the operation needs an undo path, and pass its bytes to `restoreRangeXfs()` / `restore_range_xfs()` to restore the style state. `ws.ooxml.getRangeXfBasesExcluding(range, excluded)` (Python `get_range_xf_bases_excluding()`) gives the base list with the cells of `excluded` (each a `CellAddress` or an A1 cell) left out, for a host that resolves those cells itself.

The remap rewrites covered row and column styles and existing cell XFs while leaving values and formulas untouched. In a plain finite range every blank cell gets its own format; a row, column, or whole-sheet selection is written as row or column formats and gives a blank its own format only where row-over-column precedence would otherwise resolve differently. A blank remapped to `0` keeps a record only where that overrides a row or column format. The operation fails without mutation with `StatusCode.IndexOutOfRange` when a target is past the cell-XF table (checked first), and with `StatusCode.SecurityResourceLimit` when the range covers more than 134,217,728 cells and is not a whole row or column selection. `snapshotRangeXfs`, `restoreRangeXfs` and `listCellXfIndices` have no cell ceiling; a result sized by the area of a large rectangle is read range by range. `snapshotRangeXfs` writes version 2 of its capture, which records runs of formatted blanks, and `restoreRangeXfs` also accepts version 1; bytes that are not a valid capture throw `StatusCode.InvalidArgument`.

### Data-validation defaults

When `ws.addValidation()` / `add_validation()` omits `allowBlank`, it defaults to `true` in JavaScript and Python alike, as Excel's dialog does; set `allowBlank: false` (or `allow_blank=False`) to reject empty cells. `showInputMessage` and `showErrorMessage` default to `true` too. `showInCellDropdown` (Python: `show_in_cell_dropdown`) is `true` when the in-cell list arrow is shown, the opposite of the file's `showDropDown` attribute.

Use `ws.validateValue(row, col, value)` / `validate_value()` to check a proposed value without storing it, and `ws.getInvalidCells(cursor, limit)` / `get_invalid_cells()` to inspect existing violations, paged as `getCellsInRange` is. The host decides whether to accept an edit; value setters do not enforce validation. See [Filters and validation](/workbook/filters-validation).

### Conditional formats

`ws.addCfRule()` / `add_cf_rule()` adds a rule, and `ws.evaluateCfRange()` / `evaluate_cf_range()` reports which cells match. Rule types, differential formats, data bars, color scales, icon sets, and the `today` option are covered in [Conditional formats](/workbook/conditional-formats).

### Hyperlink ranges

A hyperlink covers the inclusive rectangle in `link.range`, a `CellRect` or an A1 range (`'B2'` for one cell); leaving it out is a `TypeError`. `ws.setHyperlink({ target, range: 'A1:C1' })` (Python `ws.set_hyperlink(HyperlinkInput(range='A1:C1', target=...))`) replaces the link on exactly that range and appends any other, so links on different but overlapping ranges coexist. A read-back `Hyperlink` carries its `range` and passes back to the setter as is, and both OOXML and XLSB preserve the full span.

::: code-group

```js run [JavaScript]
import createFormulon from '@libraz/formulon'

const formulon = await createFormulon()
using wb = formulon.Workbook.createDefault()
const ws = wb.sheet(0)
const links = () => ws.listHyperlinks().map((link) => `${link.target} ${wb.formatReference(link.range)}`)

ws.setHyperlink({ target: 'https://example.com/a', range: 'A1' })
ws.setHyperlink({ target: 'https://example.com/b', range: 'A1' }) // same range: replaced
ws.setHyperlink({ target: 'https://example.com/c', range: 'A1:C1' }) // another range: appended
console.log(links()) // [ 'https://example.com/b A1', 'https://example.com/c A1:C1' ]
console.log(ws.getHyperlink('A1').target) // https://example.com/b
ws.removeHyperlink('A1') // removes both
console.log(ws.listHyperlinks().length) // 0
```

```python run [Python]
from formulon import HyperlinkInput, Workbook

with Workbook.create_default() as wb:
    ws = wb[0]

    def links():
        return [f"{link.target} {wb.format_reference(link.range)}" for link in ws.list_hyperlinks()]

    ws.set_hyperlink(HyperlinkInput(range="A1", target="https://example.com/a"))
    ws.set_hyperlink(HyperlinkInput(range="A1", target="https://example.com/b"))  # same range: replaced
    ws.set_hyperlink(HyperlinkInput(range="A1:C1", target="https://example.com/c"))  # another range: appended
    print(links())  # ['https://example.com/b A1', 'https://example.com/c A1:C1']
    print(ws.get_hyperlink("A1").target)  # https://example.com/b
    ws.remove_hyperlink("A1")  # removes both
    print(len(ws.list_hyperlinks()))  # 0
```

:::

`setHyperlink` gives every cell of the range Excel's Hyperlink cell style: the font becomes the Normal font underlined in theme colour 10, while fill, number format, border, alignment and protection are kept. Blank and merge-covered cells are formatted too, and a whole-column range formats the column. An empty top-left cell receives `display`, else the stored target, else `location`, as text; a cell that holds a value keeps it. With no `display`, a top-left cell holding other text gives the link the stored target as its `display`, and a location-only link gets its location. `removeHyperlink` and `clearHyperlinks` reset every cell of each removed link's range to the default format (cell format 0), including cells another link still covers; values stay. A range of more than 134,217,728 cells that is not a whole column or row makes all three throw `StatusCode.SecurityResourceLimit` (Python `SecurityError`) and change nothing; `A1:Z100000`, 2,600,000 cells, is formatted.

`setHyperlink` stores the target the way Excel does:

- an http, https or ftp URL without userinfo gets a lowercase scheme and host, `/` for an empty path and decoded unreserved percent-escapes, and its `#fragment` moves to `location` (`HTTPS://Example.COM#Top` is stored as `https://example.com/` with the location `Top`);
- a `mailto:` target has only its scheme lowercased;
- a POSIX path becomes `file:///...`, a drive path `file:///C:/...` and a UNC path `file:////server/...`, each with a `#fragment` split off into `location`; a POSIX path holding `%` stays a plain path with only `%20` decoded to a space;
- a relative path is resolved against the folder of `wb.getLocation()` when one is set, and relative targets already stored are resolved when a folder is first set;
- any other target is stored as written, and loading a file changes no target.

A save writes local targets relative to the location's folder where they share one; see [Hyperlinks in a saved file](/workbook/file-formats#hyperlinks-in-a-saved-file).

To remove one of several overlapping links, find its position in `listHyperlinks()` and pass it to `removeHyperlinkAt`. `insertHyperlinkAt(index, link)` replaces nothing, needs `link.range` and appends for an `index` equal to the count, so it puts a removed link back exactly where it was, which is what an undo needs. Both edit the list only: `insertHyperlinkAt` stores the target verbatim and writes no cell text or format, and `removeHyperlinkAt` resets no format, so an undo of `removeHyperlink` restores the cell formats itself.

::: code-group

```js run [JavaScript]
import createFormulon from '@libraz/formulon'

const formulon = await createFormulon()
using wb = formulon.Workbook.createDefault()
const ws = wb.sheet(0)
ws.setHyperlink({ target: 'https://example.com/b', range: 'A1' })
ws.setHyperlink({ target: 'https://example.com/c', range: 'A1:C1' })

const index = ws.listHyperlinks().findIndex((link) => link.target === 'https://example.com/c')
const removed = ws.listHyperlinks()[index]
ws.removeHyperlinkAt(index)
console.log(ws.listHyperlinks().map((link) => link.target)) // [ 'https://example.com/b' ]
ws.insertHyperlinkAt(index, removed)
console.log(ws.listHyperlinks().map((link) => link.target)) // [ 'https://example.com/b', 'https://example.com/c' ]
```

```python run [Python]
from formulon import HyperlinkInput, Workbook

with Workbook.create_default() as wb:
    ws = wb[0]
    ws.set_hyperlink(HyperlinkInput(range="A1", target="https://example.com/b"))
    ws.set_hyperlink(HyperlinkInput(range="A1:C1", target="https://example.com/c"))

    index = [link.target for link in ws.list_hyperlinks()].index("https://example.com/c")
    removed = ws.list_hyperlinks()[index]
    ws.remove_hyperlink_at(index)
    print([link.target for link in ws.list_hyperlinks()])  # ['https://example.com/b']
    ws.insert_hyperlink_at(index, removed)
    print([link.target for link in ws.list_hyperlinks()])  # ['https://example.com/b', 'https://example.com/c']
```

:::

### Pivot cache sources

Newly authored PivotTables must set a worksheet source on their cache before saving. Use `cache.setWorksheetSource({ range: 'A1:C10', sheet: 'Data' })` on the `PivotCache` handle in JavaScript, or `cache.set_worksheet_source(PivotWorksheetSourceInput(range='A1:C10', sheet='Data'))` in Python (`sheet` qualifies an unqualified `range`; a qualified range whose sheet disagrees fails with `StatusCode.InvalidArgument`); `setWorksheetSource(null)` (Python `set_worksheet_source(None)`) clears it. `getWorksheetSource()` returns `null` when the cache has none, and otherwise the source with `range` as a `SheetRect` (`null` when the source has no reference or names a missing sheet) and the `name`. A declared range is enough even when the sheet has no data. Saving fails while a pivot uses a newly created cache that has no worksheet source; a cache no pivot uses is left out of the saved file. A loaded cache retains its supported source metadata, which may describe a non-worksheet or external source; the requirement here applies to newly authored worksheet caches.

### Pagination

`ws.getPagination()` resolves the print area, automatic and manual page breaks, and the physical page count:

::: code-group

```js run [JavaScript]
import createFormulon from '@libraz/formulon'

const formulon = await createFormulon()
using wb = formulon.Workbook.createDefault()
const ws = wb.sheet(0)
ws.setValues('A1', [['Region', 'Sales'], ['East', 10]])
ws.setPrintArea('A1:B2')
const result = ws.getPagination()
console.log(result.pageCount, result.printArea.length, result.rowBreaks, result.columnBreaks) // 1 1 [] []
```

```python run [Python]
from formulon import Workbook

with Workbook.create_default() as wb:
    ws = wb[0]
    ws["A1:B2"] = [["Region", "Sales"], ["East", 10]]
    ws.set_print_area("A1:B2")
    result = ws.get_pagination()
    print(result.page_count, len(result.print_area), result.row_breaks, result.column_breaks)  # 1 1 [] []
```

```sh [CLI]
formulon paginate --sheet 0 input.xlsx
```

:::

Coordinates in the result are zero-based, and print-area bounds are inclusive. The result also reports paper, margins, printable area, scale, page order, print titles, per-page layouts, and manual-break flags. See [Presentation and geometry](/workbook/presentation) for units and layout behavior.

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

The call does not mutate the workbook or join the dependency graph, so nothing it evaluates becomes dirty on a later edit. `ws.evaluateFormula(cell, formula)` returns a native value: the scalar when the result is a single value (a 1x1 array too), and a 2-D array of native values otherwise, so `=SEQUENCE(3)` returns three rows. `ws.evaluateFormulaArray()` / `evaluate_formula_array()` always returns a 2-D array, and `evaluateTypedFormula` / `evaluateTypedFormulaArray` return tagged `Value`s. A formula that reads its own anchor cell is a self-cycle under automatic calculation and gives 0, as the same formula in that cell would; under manual calculation, with iterative calculation enabled, or in `evaluateCfFormula`, it reads that cell's cached value. A formula that does not parse throws `FormulonError` with `parseError`, as `setFormula` does. Written into a real cell, the same formula spills normally; see [Dynamic arrays](/workbook/dynamic-arrays).

The module-level `formulon.evaluateFormula(formula)` (Python `formulon.evaluate_formula(formula)`) evaluates against a fresh one-sheet workbook instead of a sheet of yours.

`ws.evaluateCfFormula(row, col, anchorRow, anchorCol, formula)` (Python `evaluate_cf_formula()`) evaluates a conditional-format predicate under the same read-only rule. It also shifts relative references from the rule's anchor and applies Excel's predicate coercion (error, blank, text, and numeric zero are `false`; any other number is `true`), so the result matches what a real rule would evaluate to at that cell. Both return a `boolean`.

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
`formulon.listFunctionNames()` (WASM / Native Node), `formulon.list_function_names()` (Python), and `formulon_function_lookup` (MCP) enumerate registered functions at runtime. Use them to verify a target Excel version's surface rather than reading the static docs. For a function picker, `formulon.mergeFunctionMetadata()` (on the `Formulon` object of both npm packages) / `formulon.merge_function_metadata()` (Python) overlays host-supplied localized descriptions on the engine's metadata, in locale-override, entry-default, then engine-value precedence.
:::

## Read next

- [Recalculation](/workbook/recalculation) — when edits become visible values.
- [Comments and images](/workbook/comments-images) — threaded comments, persons, drawing objects, and picture anchors.
- [Shapes, slicers and sparklines](/workbook/shapes-sparklines) — shapes, text boxes, connectors, table slicers, and sparkline groups.
- [Surface matrix](/api/surfaces) — what each binding exposes.
- [`Table` handle](/api/wasm#table-handle) ([Python](/api/python#table-handle)) — `insertRows`, `insertColumns` and the other table members.
- [Compatibility / Errors](/compatibility/errors) — what edits to expect on malformed input.
