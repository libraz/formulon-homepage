---
description: 'How Formulon handles breaking changes before 1.0, and what JavaScript, Python, C and command-line code has to change to move to the 0.19 release.'
---

# Upgrading

## Version policy

Formulon is before 1.0. A minor release may change the API incompatibly, and a patch release does not. Each minor release with breaking changes comes with an upgrade guide in the repository, `docs/releases/upgrading-<major>.<minor>.md`; a patch release has none. The [release notes index](https://github.com/libraz/formulon/blob/main/docs/releases/README.md) lists every guide, and the [CHANGELOG](https://github.com/libraz/formulon/blob/main/CHANGELOG.md) marks each breaking change as BREAKING. Install an exact version, and read the guides between your version and the new one before you move.

## Moving to 0.19

0.19 makes the C ABI, the two JavaScript packages and the Python package one interface, with the same names, the same records and the same error model. Almost every program written against 0.18 needs changes, and most of them are renames. The [upgrade guide](https://github.com/libraz/formulon/blob/main/docs/releases/upgrading-0.19.md#overview) covers every change with before and after code; this section summarizes what you have to act on, in the guide's order. The rules behind the new shapes are on [API conventions](/guides/api-conventions).

1. Pin the new version and install it. A C caller also recompiles.
2. In TypeScript, run the compiler. Most renamed keys and types are compile errors.
3. In JavaScript without types and in Python, search your code for the former names in the guide's [name migration tables](https://github.com/libraz/formulon/blob/main/docs/releases/upgrading-0.19.md#name-migration). Some changes fail only at run time: an unknown key throws `TypeError`, and so does a keyword argument passed under its old name.
4. Run your tests.

The guide also lists the changes [binding by binding](https://github.com/libraz/formulon/blob/main/docs/releases/upgrading-0.19.md#steps-by-binding).

### Names

One naming convention covers every public function, type and field in C, JavaScript and Python, and the former names are removed with no aliases. `Col` survives only in coordinate names such as `firstCol` (`PivotAxis.Col` is `PivotAxis.Column`), and a field with a unit carries it (`zoomScale` is `zoomPct`, a margin `left` is `leftIn`). A rename that did not change the call's shape is not repeated here: look it up in [Name migration](https://github.com/libraz/formulon/blob/main/docs/releases/upgrading-0.19.md#name-migration).

### Sheet handles

A sheet-scoped call moves from the workbook onto a `Sheet` handle, and the sheet argument disappears:

```diff
- wb.setNumber(sheet, row, col, 42)
+ wb.sheet(sheet).setNumber(row, col, 42)
```

```diff
- wb.set_number(sheet, row, col, 42.0)
+ wb[sheet].set_number(row, col, 42.0)  # or wb.sheet(sheet)
```

Calls that address the whole workbook (`save`, `recalc`, `addFont`, `setDefinedName`, `setProfileId` and the others without a sheet argument) stay on `Workbook`. `wb.sheet(key)` takes an index, a name or a `Sheet`, and returns the same object for the same sheet; the handle follows its sheet through add, copy, move and rename, and throws `StatusCode.NotFound` once the sheet is removed. Tables, pivots, pivot caches, charts, pictures, shapes and slicers are handles in the same way. The parent keeps `add*`, `remove*`, `list*` and the lookup (`ws.table(name)`, `ws.pivot(ref)`, `ws.chart(id)`), every `add*` returns the handle, and a `list*` call returns handles, so map them through `getProperties()` before `JSON.stringify`. A failed call throws `FormulonError` (Python: `FormulonError` or a subclass) instead of returning a status. [Sheet handles](https://github.com/libraz/formulon/blob/main/docs/releases/upgrading-0.19.md#sheet-handles) in the guide has the full list.

### Method shapes

Positional argument lists became records, and the verb says what the call does to them. `set<X>(record)` replaces a record and `set<X>(null)` removes it, `update<X>(patch)` changes only the keys the patch names, and `reset<X>` restores the default. So `setIterative(enabled, maxIterations, maxChange)` is `updateIterative(patch)`, `clearPinnedNow()` is `setPinnedNow(null)`, `removeAutoFilter()` is `setAutoFilter(null)`, and `clearRowHeight` is `resetRowHeight`. An unknown key in a patch or an input record throws `TypeError` at any depth, and `null` is accepted only for a key that can be cleared.

A hyperlink carries the range it covers: `setHyperlink(link)`, whose `HyperlinkInput.range` is required, replaces `addHyperlink` and `addHyperlinkRange`. A link on exactly that range is replaced in place and any other is appended, `removeHyperlink(range)` removes every link that intersects the range, and `setHyperlink(cell, null)` is gone. Setting applies Excel's Hyperlink cell style to the range, and removing resets it to the default format.

Row and column spans are inclusive `(first, last)` pairs, inserts and deletes included:

```diff
- ws.insertRows(3, 2)  // two rows at index 3
+ ws.insertRows(3, 4)  // rows 3 to 4, inclusive
```

Objects that live under a key are addressed by it. `addCfRule` returns the rule's `CfRuleId`, validations and sparkline groups have ids, a protected range is found by its name, and a position still works where a list has one. A drawing's placement is one nested `anchor`, and `drawing.update({ name, description, hidden, anchor })` replaces `rename` and `setAnchor` on every drawing kind. A table column's totals and calculated-column formula go through `table.update({ columns })` (Python `update(columns=[TableColumnPatch(...)])`), which replaces `setColumnTotals` and `TableColumnTotalsInput`; element `i` patches column `i`. A pivot item bound to a cache index is `pivot.addFieldItem(field, { cacheIndex }, { visible: false })`, and a pivot cache's worksheet source is `{ range, sheet, name }`, or `null` to remove it:

::: code-group

```js run [JavaScript]
import createFormulon from '@libraz/formulon'

const formulon = await createFormulon()
const wb = formulon.Workbook.createDefault()
try {
  const cache = wb.addPivotCache()
  cache.setWorksheetSource({ range: 'A1:C10', sheet: 'Sheet1' })
  console.log(JSON.stringify(cache.getWorksheetSource().range.rect)) // {"firstRow":0,"firstCol":0,"lastRow":9,"lastCol":2}
  cache.setWorksheetSource(null) // clears the source
  console.log(cache.getWorksheetSource()) // null
} finally {
  wb.dispose()
}
```

```python run [Python]
from formulon import PivotWorksheetSourceInput, Workbook

with Workbook.create_default() as wb:
    cache = wb.add_pivot_cache()
    cache.set_worksheet_source(PivotWorksheetSourceInput(range="A1:C10", sheet="Sheet1"))
    print(cache.get_worksheet_source().range.rect)  # CellRect(first_row=0, first_col=0, last_row=9, last_col=2)
    cache.set_worksheet_source(None)  # clears the source
    print(cache.get_worksheet_source())  # None
```

:::

[Method shape changes](https://github.com/libraz/formulon/blob/main/docs/releases/upgrading-0.19.md#method-shape-changes) in the guide maps each former call.

### Enums

A member that stood for "absent" is gone, and the field reads `null` (Python `None`) instead: a chart without a legend has `legend: null`, not `ChartLegendPosition.None`. Several enums are renumbered so that the file format's default is 0, and one table now serves a concept that had one per feature. `AnchorKind` and `AnchorEditAs` start with `Default`, `PivotSortOrder` starts with `Manual`, and `ComparisonOperator` is shared by conditional formats, validation and AutoFilter. Code that stores the numbers rather than the member names changes meaning, so compare against the members. Strings that named a closed set (`TableTotalsRowFunction`, `TableStyleElementType`, `ChartTickLabelPosition`, `ChartDomain`, a custom icon's `iconSet`) are numbers now, and a string there throws `TypeError`. `ChartInsertKind` is removed:

```diff
- ws.addChart({ kind: ChartInsertKind.Column, source: 'A1:B5' })
+ ws.addChart({ type: ChartPlotType.Bar, barDirection: ChartBarDirection.Column, range: 'A1:B5' })
```

`StatusCode.SheetIndexOutOfRange` and `InvalidSheetName` moved to 10 and 11, `IndexOutOfRange` (13) is new, `SheetCountLimitExceeded` is retired (a workbook past the sheet cap is `SecurityResourceLimit`), 52 codes that no call returned are removed, and `ThreadedCommentInvalid` is retired. Status 5002, documented as `kIoFileTooLarge`, is retired too: every engine ceiling that is not an Excel limit, such as an over-budget input, an oversized archive entry or too many archive parts, is `SecurityResourceLimit` (6005; Python `SecurityError`), and only the compression-ratio check stays `IoZipBomb`. The new numbers are in [Enums](https://github.com/libraz/formulon/blob/main/docs/releases/upgrading-0.19.md#enums).

### Result fields

An absent value reads `null` (Python `None`) on every read, where it used to be `-1`, an empty string or a value next to a `has...` flag. A test such as `field.axis === -1` is now silently false:

```diff
- if (field.axis === -1) placeOnRows(field)
+ if (field.axis === null) placeOnRows(field)
```

A field that holds one rectangle is `range` and a list of them `ranges` (`rect` and `ref` are gone), a single cell is a `CellAddress` in a field such as `cell` or `topLeft`, and a defined name's `localSheetId` is `scope`. The fields that changed are listed under [Result fields](https://github.com/libraz/formulon/blob/main/docs/releases/upgrading-0.19.md#result-fields).

### Keyword-only arguments (Python)

The optional parameters of many Python methods can no longer be passed by position, among them `Chart.update_legend`, `Pivot.add_field_item`, `Table.update` and `Workbook.update_iterative`. A partial update takes keyword-only arguments that default to `UNCHANGED`, and `None` clears a key that can be cleared. A method that takes a record takes a dataclass (`HyperlinkInput`, `TableInput`, `SheetSelection`):

```diff
- wb.set_iterative(True, 100, 0.001)
+ wb.update_iterative(enabled=True, max_iterations=100, max_change=0.001)
```

The guide's [table of keyword-only parameters](https://github.com/libraz/formulon/blob/main/docs/releases/upgrading-0.19.md#keyword-only-arguments-python) lists each method.

### A1 addresses and block access

Every method with a cell argument takes `(row, col)` or an A1 string, and every method with a rectangle takes `'A1:B2'` as well as a `CellRect`; a row or column span also takes `'2:5'` or `'B:D'`. A sheet prefix, or a range where one cell is expected, is `InvalidArgument`. `Sheet.get` and `Sheet.set` are removed, and in Python `ws["A1"]` and `ws[row, col]` read and write native values. `getValues(range)` and `setValues(a1, values)` move a block in one call, and one `list*` call replaces every count-and-index pair. A read returns a native value (`getTypedValue` gives the tagged `Value`), and a string that starts with `=` written through `setValue` or `ws[...] =` is a formula, so text from users goes through `setText`. Details: [A1 addresses and block access](https://github.com/libraz/formulon/blob/main/docs/releases/upgrading-0.19.md#a1-addresses-and-block-access).

### Behaviour changes under an unchanged name

Some calls kept their name and changed what they do. The ones most programs meet:

- Formula text read back carries a leading `=` where Excel shows one (`getFormulaR1C1`, conditional-format and validation formulas, totals-row and calculated-item formulas, `getLambdaText`). Input accepts the text with or without it.
- A formula that does not parse fails with a parser status and a `parseError` position; Python raises `FormulaSyntaxError`, a `FormulonError` and `ValueError` but not an `InvalidArgumentError`, and `parse_reference` raises instead of returning `None`.
- A name or id that is taken throws `StatusCode.AlreadyExists`, a refusal that depends on the workbook's state throws `StatusCode.PreconditionFailed`, and an unknown object id is `NotFound`. A negative or past-the-end position is `IndexOutOfRange` (`SheetIndexOutOfRange` for a sheet).
- A name added, renamed or copied into any named collection collides with an existing one under Excel's text comparison, which folds letter case, full- and half-width forms and hiragana / katakana, so `Budget` and `BUDGET` collide, and so do `データ` and `ﾃﾞｰﾀ`. `addSheet()` without a name takes the smallest free number, `Sheet2`, `Tabelle2` and so on.
- Data validation `allowBlank`, `showInputMessage` and `showErrorMessage` default to `true`, sheet protection starts from Excel's `allow*` defaults, and a new table or pivot takes the workbook's table-style defaults.
- Setters refuse what Excel refuses with `InvalidArgument`: a row height above 409 pt, a column width above 255 characters, cell text over 32,767 characters. `table.update({ totalsRow: true })` grows the table by one row instead of overwriting the last data row.
- `table.update({ headerRow: false })` deletes the header cells, shrinks the range by its top row and drops the AutoFilter, where it used to flip the flag only, and `headerRow: true` writes the names back. A patch with `range` and a toggle applies the toggle first and checks `range` against the toggled shape, where `range` used to be final; pass the toggled shape's range or omit `range`. See [Turn the header row off and on](/tasks/tables#header-row).
- Turning the totals row on fills in Excel's defaults for a table that has never shown it or lost it to a row delete, and restores the saved settings otherwise. A row delete over the header row without the whole table throws `PreconditionFailed`, one over the totals row turns it off and clears the column settings, and a header-only `addTable` range gets one blank data row.
- A pivot edit, `cache.refresh()` or `pivot.project()` whose report would grow over occupied cells or past the sheet edge no longer fails or overwrites: the change is applied and the report is blocked, its anchor showing `#SPILL!` until the range comes free. A pivot with no field draws a 3 by 18 placeholder, so `addPivot` fails with `PreconditionFailed` when that range is taken, and `setAnchor` overwrites the destination as cut and paste does. See [When a report is blocked](/workbook/pivots#blocked-report).
- A field placed on a pivot axis lists its items at once, and `addFieldItem` throws `AlreadyExists` for an item it lists; hide one with `updateFieldItem(field, item, { visible: false })`, and set a custom order with `clearFieldItems(field)` followed by `addFieldItem` in that order.
- A JavaScript `Date` written to a General cell takes the built-in short date (id 14, `m/d/yy` under en-US) at local midnight and the date and time (id 22) otherwise; a Python `date` takes 14, a `datetime` 22 and a `time` `h:mm:ss` (21).
- A drawing loaded from `.xlsb` is editable like one from `.xlsx`, and creating or renaming a table refuses the names and ranges Excel refuses.
- `LEN`, `MID`, `FIND`, `SEARCH` and `REPLACE` count a character outside the Basic Multilingual Plane, such as an emoji, by the workbook's [Compatibility Version](/workbook/recalculation#compatibility-version) instead of the profile. New workbooks and files that carry version 2 count it as one position. Files that carry no version, such as those written by other tools or saved by Excel under version 1, and files that carry version 1 count it as two. Windows profiles, the default `win-365-en_US` included, used to count it as two everywhere, and Mac profiles as one everywhere.
- A save renumbers cell format indices the way Excel does: identical formats collapse into one and unused ones are dropped, so a workbook saved and reopened can report different `getCellXfIndex` values for the same cells. The formats they resolve to are unchanged ([Cell formats in a saved file](/workbook/file-formats#cell-formats-in-a-saved-file)).

The complete list is under [Behaviour changes under an unchanged name](https://github.com/libraz/formulon/blob/main/docs/releases/upgrading-0.19.md#behaviour-changes-under-an-unchanged-name).

### Command line

The exit statuses are fixed: `0` success, `1` a request the engine refused, `64` a usage error, `65` a formula that does not parse in `eval`, `66` an input file that cannot be read and `73` / `74` an output or stream error. Every `--json` output is an object with `"format": 1`. `formulon --version` prints `formulon <version>`, an input named `-` reads standard input and `-o -` writes standard output, and `recalc -o` picks the format from `.xlsx` or `.xlsb` (or `--format`). The `dump` view flags became one option:

```diff
- formulon dump --values book.xlsx
+ formulon dump --view values book.xlsx
```

See [Command line](https://github.com/libraz/formulon/blob/main/docs/releases/upgrading-0.19.md#command-line) for the output keys that changed.

### C ABI

A C caller recompiles. Every record starts with `uint32_t struct_size`, set by `FM_STRUCT_INIT(T)` (`fm_struct_init<T>()` in C++). Every sheet function takes `size_t sheet_index`, a count getter writes the count through an out-parameter, input records go by `const` pointer, and an optional read reports `out_present`. Records are named by role: `_spec_t` is input, `_info_t` output, `_t` both and `_patch_t` a partial update whose fields carry an `fm_patch_op_t`. One `fm_cell_rect_t` replaces the per-feature range records, collisions and state conflicts return `FM_STATUS_ALREADY_EXISTS` and `FM_STATUS_PRECONDITION_FAILED`, and every function that returns a pointer states how long it stays valid:

```diff
- fm_workbook_insert_rows(wb, sheet, row, count);
+ fm_sheet_insert_rows(wb, sheet_index, first, last);
```

`fm_sheet_set_hyperlink(wb, sheet_index, hl)` has no cell arguments and no `NULL` form, `fm_sheet_remove_hyperlink(wb, sheet_index, range)` takes a rectangle, and `fm_localize_formula` / `fm_canonicalize_formula` take an `fm_reference_notation_spec_t`. [C ABI changes](https://github.com/libraz/formulon/blob/main/docs/releases/upgrading-0.19.md#c-abi-changes) lists each function and record.

## What was added

- `Sheet.insertCells(range, shift)` and `deleteCells(range, shift)` (Python `insert_cells`, `delete_cells`; C `fm_sheet_insert_cells`, `fm_sheet_delete_cells`) move the cells of a band with a `CellShift`: `Down` or `Right` insert, `Up` or `Left` delete. A whole-row or whole-column range behaves as `insertRows` or `insertColumns`. A shift that does not fit the call, or that cuts into a table, legacy array block, data table or PivotTable, is `InvalidArgument` or `PreconditionFailed` and leaves the workbook unchanged.
- `ws.listCircularReferences()` and `ws.isCellStale(row, col)` (Python `list_circular_references`, `is_cell_stale`; C `fm_sheet_get_circular_reference_count` / `_at`, `fm_sheet_is_cell_stale`) list the cells of an unresolved cycle and tell whether a formula cell holds an outdated value under manual calculation ([Recalculation](/workbook/recalculation#circular-references)).
- `wb.getCompatibilityVersion()` / `setCompatibilityVersion(version)` (Python `get_compatibility_version`, `set_compatibility_version`; C `fm_workbook_get_compatibility_version`, `fm_workbook_set_compatibility_version`) read and set Excel's Compatibility Version, saved in `.xlsx` and `.xlsb`.
- `.xlsb` saves write print settings, AutoFilters, notes and threaded comments, and custom table styles from the workbook ([File formats](/workbook/file-formats#xlsb)).
- `getValues(range)` returns a dense grid with `Blank` for empty cells, and `setValues(a1, values)` writes one. `hasDirtyCells()` (Python `has_dirty_cells()`) reports edits made since the last full `recalc`.
- A table, pivot, conditional-format rule, validation or protected range is addressed by position or by key (`removeTable('Sales')`, `removePivot('Pivot1')`).
- `Pivot.getSpill()` (Python `get_spill`; C `fm_sheet_get_pivot_spill`) reads the range a pivot report covers, or needs when blocked, and `Sheet.getSpill` reports it at the report's anchor.
- `Spill.anchor` (C `fm_spill_info_t.anchor`) is the cell holding the dynamic-array formula, or a PivotTable report's anchor cell.
- `Spill.cause` (C `fm_spill_info_t.cause`) says what blocks a spill or a pivot report: `SpillCause.Occupied`, `Merged` or `BeyondEdge`, and `null` when nothing does. A spill or report blocked past the sheet edge is now reported, its range clipped to the grid.
- Saved XLSX and XLSB files carry Excel's rich error values for `#SPILL!`, `#CALC!` and a `#VALUE!` with a reason, and loading reads them back, so a blocked spill or pivot report stays blocked across a save ([File formats](/workbook/file-formats)).
- `Pivot.getPageFieldOrder()` and `setPageFieldOrder(indices)` (Python `get_page_field_order`, `set_page_field_order`; C `fm_sheet_get_pivot_page_field_order`, `fm_sheet_set_pivot_page_field_order`) read and write the page-axis order; the Values level is `InvalidArgument` there.
- `wb.getLocation()` / `setLocation(location)` (Python `get_location`, `set_location`; C `fm_workbook_get_location`, `fm_workbook_set_location`) hold where the workbook is saved, a `WorkbookLocation` with `directory` and `fileName`. It drives `CELL("filename")`, `CELL("address")` for other sheets and the `Book.xlsx!Name` spelling ([Formula language](/workbook/language#workbook-location)).
- `ReferenceNotationOptions` `{ r1c1, baseRow, baseCol }` (Python `r1c1=`, `base_row=`, `base_col=`; C `fm_reference_notation_spec_t`) is the one options type of `parseReference`, `localizeFormula` and `canonicalizeFormula`.
- `ws.ooxml.listCellXfIndices(range?)` and `ws.listShowPhoneticCells(range?)` (Python `list_cell_xf_indices`, `list_show_phonetic_cells`) list the stored cells with a cell XF or the Show Phonetic flag, blanks included. Their C functions, `fm_sheet_get_cell_xf_indices` and `fm_sheet_get_show_phonetic_cells`, take a required `range`; pass the whole grid to list every stored cell.
- `FormulonOptions.wasm` takes the module bytes or a `WebAssembly.Module`, for Workers and other hosts that cannot locate `formulon.wasm`.
- `convertCivilToSerial` and `convertSerialToCivil` (Python `convert_civil_to_serial` and `convert_serial_to_civil`) convert between a calendar date and time and an Excel serial, for either date system.
- Every drawing has `update(patch)` for its name, description, hidden flag and anchor; `Picture`, `Chart` and `Shape` have `setZOrder` and `snapshot`, and `Slicer` has `setZOrder`.
- `wb.sheetCount`, `wb.hasSheet(ref)`, `formulon.listProfileIds()`, `wb.listThemeScriptFonts(scheme)`, `ws.getVisibility()` / `setVisibility()`, `ws.updateValidation()` / `updateCfRule()`, `pivot.getField()` / `getDataField()` / `getFilter()`, `cache.getRecordValue()`, `ooxml.setFill()` / `setBorder()` / `setCellXf()` / `setDxf()` and, in C, `fm_sheet_set_value`.
- `getCellRectPt` and `getWidthModel` take an optional `mode` that defaults to `GeometryMode.Display`.
- `getTypedValue`, `getDate`, `getUsedRange`, `iterRows`, `getTabColor`, `setTabColor`, `enumName` and the `ExcelError` class in JavaScript, and the Python equivalents; a `Workbook` iterates its sheets, and `getMemoryUsage` is on the WebAssembly package as on the native one.
- `eval -` reads a formula from standard input, `eval --in FILE` evaluates against a workbook, `dump --range A1:B2` limits the dump, and `--local` accepts localized formula text.
- A WASM `Workbook` you forget to dispose may now be released at garbage collection, as the native package already does. See [API conventions](/guides/api-conventions#lifetime).
