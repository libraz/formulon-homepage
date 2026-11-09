---
description: How Formulon versions behave before 1.0, and the steps, renamed members and changed behaviour for moving JavaScript, Python, C and CLI code to the 0.19 release.
---

# Upgrading

## Version policy

Formulon is before 1.0. A minor release (0.18 to 0.19) may change the API incompatibly. A patch release (0.19.0 to 0.19.1) does not. Every breaking change is listed under BREAKING in the [CHANGELOG](https://github.com/libraz/formulon/blob/main/CHANGELOG.md), together with a migration table of former and current names. Install an exact version and read the CHANGELOG entries between your version and the new one before you move.

## Moving to 0.19

The 0.19 release carries three sets of breaking changes. The first is the new naming, the `Sheet` handle classes and calls that throw instead of returning a status; the CHANGELOG describes it under Name migration and Sheet handles. The second makes patches, partial updates and argument shapes consistent across JavaScript and Python. The third changes how values are read and entered, how colours and syntax errors are reported, and where the part-level members live. This page covers the second and third sets; the rules behind them are on [API conventions](/guides/api-conventions). No alias remains for a removed form.

1. Pin the new version and install it.
2. In TypeScript, run the compiler. Most renamed keys and types in the tables below are compile errors.
3. In JavaScript without types and in Python, search your code for the patterns in the tables. A few changes fail only at run time: an unknown key now throws `TypeError`, and a keyword argument passed under its old name raises `TypeError`.
4. Run your tests.

### JavaScript

| Before | Now |
| --- | --- |
| `table.update({ rect, ... })`, typed `TableUpdateInput` | `table.update({ range, ... })`, typed `TablePatch`. `range` is an A1 string or a `SheetRect` on the table's own sheet |
| `TableProperties.headerRowCount`, `totalsRowCount` (numbers) | `headerRow`, `totalsRow` (booleans), the names `TableInput` already uses |
| `updateSparklineGroup(index, spec)` and `updateProtectedRange(ref, spec)` reset omitted fields to defaults | Partial updates: an omitted key keeps its value, and `ranges` or `sparklines` left out keep the stored ones. An empty array is `InvalidArgument` |
| An unknown key in a patch or an input record was ignored | An unknown key throws `TypeError` at any depth |
| A misspelt key in an option bag (`Pivot.addFieldItem` options), a `CivilTime` object (`setPinnedNow`, `convertCivilToSerial`) or a `Color` object (`setTabColor`) was ignored | `TypeError`, as for any other record |
| `PivotAxis.Col`, `ChartBarDirection.Col`, `PivotShowValuesAs.PercentOfCol`, `RunningTotalInCol`, `PercentOfParentCol` | `PivotAxis.Column`, `ChartBarDirection.Column`, `PercentOfColumn`, `RunningTotalInColumn`, `PercentOfParentColumn`. `Col` stays only in coordinate names such as `firstCol` |
| `table.update({ totalsRow: true })` overwrote the last data row with the totals | The range grows by one row and the totals go in the new row below it; `totalsRow: false` shrinks it by one. `PreconditionFailed` when that row is occupied or the table ends on the last grid row; nothing changes |
| `ws.addMerge('B2:C3')` over an existing `A1:B2` stored both | `AlreadyExists`. `addMerge` returns the stored `CellRect` |
| `listLocaleErrorNames()` | Removed. `getLocaleFacts` carries the error names |
| `addCfRule` returned nothing and `updateCfRule`, `removeCfRule` took a position; `addProtectedRange` returned nothing | `addCfRule` returns the `CfRuleId` and `addProtectedRange` the name; both collections are addressed by that key (a position still works for rules) |
| `null` for a key that cannot be cleared (`Shape.update` ignored it) | `TypeError`. `null` is accepted only for clearable keys, and a shape patch has none |
| Flat `anchorKind`, `fromRow`, `toRow`, offset and size keys on `ShapeInput`, `SlicerInput` and their patches, and `anchor` on `addPicture` with `row` and `col` | One nested `anchor`: `{ kind?, editAs?, fromRow, fromCol, toRow, toCol, ... }`. A flat key is `TypeError`; an omitted `kind` is the operation's default (one-cell picture, two-cell chart, shape and slicer) |
| `picture.rename(name)`, `chart.rename(name)`, `shape.rename(name)`, `picture.setAnchor(anchor)` and `chart.setAnchor(anchor)` | `drawing.update({ name, description, hidden, anchor })` on any drawing. The anchor merges per key: an omitted key and an omitted `kind` keep the current values. `Shape.update` and `Slicer.update` take the same keys as well as their own. `slicer.update({ name })` is `PreconditionFailed` |
| `AnchorKind` and `AnchorEditAs` numbers (`OneCell` 0, `TwoCell` 1, `Absolute` 2) | `Default` is 0, so `OneCell`, `TwoCell` and `Absolute` are 1, 2 and 3; a shape without a fill or outline of its own reads `ShapePaint.Default` where it read `Unset` or `null` |
| `ChartDataSource.kind` was a string | A `ChartSourceKind` number: `None` 0, `Ref` 1, `Literal` 2 |
| `pivot.addFieldSharedItem(field, cacheIndex, false)` | `pivot.addFieldSharedItem(field, cacheIndex, { visible: false })` |
| `cache.setWorksheetSource({ present: true, ref, sheet })` and `{ present: false }` | `cache.setWorksheetSource({ range, sheet, name })` and `cache.setWorksheetSource(null)`. `range` is a `SheetRect` or an A1 range, and `sheet` qualifies an unqualified one. `getWorksheetSource()` returns `null` when the cache has none, otherwise `{ range, sheet, name }` with `range` a `SheetRect` or `null` |
| `pivot.setAnchor(rect)` | The parameter is named `range`; the type is unchanged |
| `ChartSeries.index`, `ChartDataSeries.index`, `ChartUnresolved.seriesIndex` and the `seriesIndex` parameters | `seriesId`; `addSeries` returns it. A point's `index` is unchanged |
| `ExternalLink.index`, `PivotFieldInput.sourceName`, `PivotFilterInput.axis` with `fieldName` | `ExternalLink.bookNumber`; `PivotFieldInput.fieldIndex` (a number, or the source name as a string); `PivotFilterInput.fieldIndex` |
| `pivot.addFieldSubtotalFn(field, fn)` and `clearFieldSubtotalFns(field)` | `pivot.setFieldSubtotalFunctions(field, [fns])`; `[]` clears it |
| `insertRows(row, count)`, `deleteRows`, `insertColumns`, `deleteColumns` | `(first, last)`, inclusive: `ws.insertRows(3, 5)` inserts three rows, and `ws.insertRows(3, 3)` one |
| `copySheet(source, insertBefore, newName)`, `Sheet.move(toIndex)` | `copySheet(source, { insertBefore, newName })`, `addSheet(name?, { insertBefore })` and `Sheet.move(insertBefore)`, with `insertBefore` a `SheetRef` or `null` to append. `move` reads the position in the list as it is before the move |
| `getView().visibility`, `updateView({ visibility })` | `ws.getVisibility()`, `ws.setVisibility(visibility)` |
| `addValidation(...)` and `addSparklineGroup(...)` returned an index, and `removeValidation(index)`, `updateSparklineGroup(index, ...)` | They return an id (`ValidationId`, `SparklineGroupId`) that records carry as `id`, and the remove and update calls take an id or a position. `ValidationOutcome.ruleIndex` is `ruleId` |
| `addThreadedComment` returned nothing and needed an `id` | The `id` is optional (the engine generates a GUID) and `addThreadedComment` returns it; `personId` is required |
| `ws.getSpillInfo(row, col)` returned a record with `engaged` for every cell | `ws.getSpill(row, col)` returns `{ blocked, range }`, or `null` for a cell that is neither inside a spill nor the anchor of a blocked one |
| `PIVOT_SHOW_AS_BASE_PREVIOUS` and `PIVOT_SHOW_AS_BASE_NEXT` | `PivotShowAsBase.Previous` and `PivotShowAsBase.Next`; `PIVOT_VALUES_FIELD` stays |
| `pivot.clearFieldDateGroup(field)` | `pivot.setFieldDateGroup(field, null)`; it does nothing for a field that is not grouped |
| An absent value read as `''`, as `ColorKind.None`, as `0`, or as an `engaged` or `present` flag | `null`: `PivotCell.fieldName`, `FunctionMetadata.signature` and `description`, `AutoFilterColumn.dxfIndex`, the sparkline group colours (`null` also clears one on input), and `ws.ooxml.getCellXfIndex`, which is `null` for a cell with no XF of its own. `PageSetup.orientationStated` is gone (`orientation === null` says it), and `PhoneticProperties.present` is `stated`, a read-only key that input ignores |
| `ws.evaluateCfRange(range, { today })` evaluated time-period rules against a date it picked itself when `today` was omitted | `{ today?, timePeriodRules? }`: with `timePeriodRules: false` no date is used and no `TimePeriod` rule matches; the two options together are `InvalidArgument` |
| `wb.addPivotCache(0)` | `wb.addPivotCache()` or `addPivotCache(null)` assigns the id; an explicit `0` is `InvalidArgument` |
| A negative row, column or index was `RangeError` | A negative position is `FormulonError` with `StatusCode.IndexOutOfRange` (`SheetIndexOutOfRange` for a sheet); a negative coordinate or quantity is `StatusCode.InvalidArgument`. `RangeError` stays for a fractional or non-finite number |
| `recalcParallel(-1)` was `RangeError` | `InvalidArgument`, as is a count above 8; the argument is optional |
| Importing `@libraz/formulon-native` threw when no prebuild matched | The import succeeds and `createFormulon()` rejects with a plain `Error` naming the platform |
| `StatusCode.SheetIndexOutOfRange` 5050, `InvalidSheetName` 5051, `SheetCountLimitExceeded` 5053, `IndexOutOfRange` 5054; `FnOverflow`, `SecResourceLimit` | 10, 11, 12 and 13; `FunctionOverflow` and `SecurityResourceLimit`. Compare against the `StatusCode` members, not the numbers |
| `StatusCode.ThreadedCommentInvalid` (9006), Python `ThreadedCommentInvalidError` | Retired, never reassigned: a malformed timestamp, a mention outside the text, an empty person name and `done` on a reply are `InvalidArgument` |

```js
import createFormulon from '@libraz/formulon'

const formulon = await createFormulon()
const wb = formulon.Workbook.createDefault()
try {
  const cache = wb.addPivotCache()
  cache.setWorksheetSource({ range: 'A1:C10', sheet: 'Sheet1' })
  cache.setWorksheetSource(null) // clears the source
} finally {
  wb.dispose()
}
```

### Updates, resets, tables and units

| Before | Now |
| --- | --- |
| `setPageSetup`, `setPageMargins`, `setPrintOptions`, `setHeaderFooter`, `setView`, `setFormatDefaults`, `setCellFormat`, `setIterative`, `setTableStyleDefaults`, `Pivot.setGrandTotals`, `Pivot.setOptions`, `Chart.setAxis`, `setDisplay`, `setSeries`, `setPlot` | The same name with `update`. Each merges the keys of its patch. Python takes keyword arguments that default to `UNCHANGED` |
| `Chart.setLegend(patch)`, `Chart.setPoint(..., patch)` | `updateLegend(patch)` and `updatePoint(..., patch)` merge; `setLegend(legend \| null)` and `setPoint(..., point \| null)` replace the record or remove it |
| `clearPinnedNow()`, `removeAutoFilter()`, `removeRowBreak(row)`, `ws.setSheetProtection({ enabled: false })` | `setPinnedNow(null)`, `setAutoFilter(null)`, `setRowBreak(row, null)`, `setSheetProtection(null)` |
| `clearRowHeight`, `clearColumnWidth`, `clearTheme`, `clearColumnStyle`, `clearRowStyle` | `resetRowHeight`, `resetColumnWidth`, `resetTheme`, `resetColumnXfIndex`, `resetRowXfIndex` |
| `ws.clearAutoFilter()` | `ws.clearAutoFilterCriteria()`; `ws.setAutoFilter(null)` removes the filter |
| `wb.addTable(input)`, `wb.table(index)`, `wb.listTables()`, `wb.removeTable(ref)` | The same calls on `ws`. A table index is local to its sheet, and `wb.table(name)` finds a table by name on any sheet |
| `ws.addHyperlink(cell, link)` | `ws.setHyperlink(cell, link)`; `null` removes the link. `addHyperlinkRange` is `setHyperlinkRange` |
| `ws.addRowBreak(row)`, `ws.addColumnBreak(col)` | `ws.setRowBreak(row, { first?, last?, manual? })`, `ws.setColumnBreak(col, ...)`; breaks read as `{ row, first, last, manual }` |
| `pivot.addFieldSharedItem(field, cacheIndex)`, `pivot.updateItem` | `pivot.addFieldItem(field, { cacheIndex })`, `pivot.updateFieldItem` |
| `getStyleInfo()` / `updateStyleInfo()`, and the style fields of `TableProperties` | `getStyleOptions()` / `updateStyleOptions(patch)` on `Table` and `Pivot` |
| `dxfId` on a conditional-format rule | `dxfIndex` |
| `getActiveSheet()` | `activeSheet()` |
| Margins `left`, `right`, `top`, `bottom`, `header`, `footer`; `scale`; `zoomScale` | `leftIn` and so on (inches); `scalePct`; `zoomPct` |
| `setRowHeight(rows, height)`; `width`, `defaultColWidth`, `defaultRowHeight` | `setRowHeight(rows, heightPt)`; `widthChars`, `defaultColWidthChars`, `defaultRowHeightPt` |
| `pxWidth` / `pxHeight`; `rotation`; `gapWidth`; `transparency` | `widthPx` / `heightPx`; `rotationDeg`; `gapWidthPct`; `transparencyPct` |

Three defaults changed. Data validation `allowBlank`, `showInputMessage` and `showErrorMessage` default to `true`, as in Excel's dialog, so a rule that left `allowBlank` out now accepts an empty cell. Sheet protection `allow*` flags start from Excel's defaults (selecting cells allowed, everything else not). A new table or pivot takes the style from the workbook's table-style defaults, `TableStyleMedium2` with row stripes when none is set.

A name or id that is already taken throws `StatusCode.AlreadyExists` (Python `AlreadyExistsError`), and a refusal that depends on the workbook's state throws `StatusCode.PreconditionFailed`: removing the last sheet or the last visible sheet, making a hidden sheet active, a table or PivotTable range that overlaps another object, a pivot cache still in use. Both used to be `InvalidArgument` or a dedicated code, and `CannotRemoveLastSheet` and 51 other status codes that no call returned are removed. An unknown object id (chart, drawing object, shape, slicer, picture, threaded comment, pivot cache) is `NotFound`, and a foreign handle is `InvalidArgument` in both languages.

Setters now refuse what Excel refuses, with `InvalidArgument`: a row height above 409 pt, a column width above 255 characters, a font size outside 1 to 409, cell text over 32,767 characters, a zoom or print scale outside 10 to 400. A file that carries such a value still loads, clamped as Excel clamps it.

In a patch, `undefined` (Python: an omitted argument) keeps a field, `null` (`None`) clears a field that can be cleared, and a value sets it; `null` on any other field is `InvalidArgument`. The password fields of a protected range, the four paint fields of a shape and `PageSetupPatch.orientation` can be cleared. One `ws.updateView(patch)` (`ws.update_view`) replaces the separate view setters; a patch that sets both a freeze and a split is `InvalidArgument`. An absent optional string reads `null` (`None`) instead of an empty string.

Every named collection compares names by Unicode simple case folding, as sheet names already did: defined names, tables, table styles, cell styles, protected ranges, pivots, slicers, people and GUID ids (stored uppercase). A name that differed only in a non-ASCII letter's case, or in case for a cell style or protected range, used to be distinct and now collides, and `=ä` resolves a name `Ä`. `addSheet()` without a name takes `Sheet2`, `Tabelle2` and so on, the smallest free number. A threaded comment without an `id` gets a generated GUID and one without `created` the pinned clock, else now. A slicer's fallback shape carries the frame's id and name. Read an anchor with `getDrawingProperties().anchor` and pass it back to `update`: a two-cell anchor takes its box and ignores the size, a one-cell anchor takes the size.

### Ranges, addresses and records

| Before | Now |
| --- | --- |
| `rect` in `ArrayFormula`, `DataTable` and `addDataTable`, `Hyperlink`, `SpillInfo`, `PivotLayout`, `ParsedReference` | `range`. A field holding a list of rectangles is `ranges` |
| `ref` in `AutoFilter`, `AutoFilterSortState` and `AutoFilterSortCondition` | `range` |
| The A1 text `source` of `addChart`, `Chart.setSource` and the `getPreview` overrides | `range`, a `SheetRect` or an A1 range. `ChartProperties.source` is a `ChartSource` whose `range` is a `SheetRect` |
| `listDefinedNames()` entries with `localSheetId` | `scope`: `null` for workbook scope, otherwise the index of the sheet the name is local to |
| `SheetView.topLeftRow` / `topLeftCol` and `paneTopLeftRow` / `paneTopLeftCol` | `topLeft` and `paneTopLeft`, each a `CellAddress`. `updateView` also takes an A1 cell such as `'C5'` |
| `ThreadedComment.row` / `col`, and the same keys on `addThreadedComment` | `cell`, a `CellAddress`; on input also an A1 cell, A1 when omitted |
| `ws.listThreadedComments()` for every thread only | `ws.listThreadedComments('B2')` (or `(row, col)`) lists the thread at one cell |
| `Sparkline.formula` (text with a leading `=`) and `location` (A1 text) | `source`, a `SheetRect` or `null`, and `location`, a `CellAddress`. Input takes a `SheetRect` or A1 text for `source` and a `CellAddress` or A1 text for `location` |
| `SparklineGroup.dateAxisRef` | `dateAxisRange`, a `SheetRect` or `null` |
| `table.setColumnTotals(column, { function, label, formula })` | `{ totalsRowFunction, totalsRowLabel, totalsRowFormula }`, the keys of `TableColumn` |
| An AutoFilter column with `customCount`, `operator1`, `value1`, `operator2` and `value2` | `conditions: [{ operator, value }]`, one or two entries for `FilterKind.Custom`; any other count is `InvalidArgument` |
| `CfMatch` as one record with `dxfIndexEngaged`, `barLengthPct`, `barFill`, `barBorderEngaged`, `iconSetName`, `iconIndex` and the other flat fields | One of four shapes told apart by `kind`: `dxfIndex` (`null` when the rule applies no format), `color`, `bar` (`lengthPct`, `axisPositionPct`, `isNegative`, `fill`, `border` or `null`, `gradient`, `direction`) or `icon` (`setName`, `index`) |
| `ChartLegend.hiddenSeries` and `updateLegend({ hiddenSeries })` | `hiddenEntries`: the legend entries, independent of the series the chart filter hides |
| `chart.setFilter(hiddenSeries, hiddenCategories)`, and `hiddenCategories` on `ChartProperties` | `chart.setFilter({ hiddenSeries, hiddenCategories })`; `getProperties().filter` is the record to pass back |
| `ws.addChart({ kind, source })` and `chart.setType(plot, kind, grouping)` with a `ChartInsertKind` | `ws.addChart({ type, barDirection, range })` and `chart.setType(plot, type, { barDirection, grouping })` with a `ChartPlotType`; `barDirection` is for `Bar` only and an explicit one on another type is `TypeError`. `ChartInsertKind` is removed; see the table below |
| `pivot.setFieldSort(field, order, { byField })` and `pivot.setFieldShowDetail(field, on)` | `pivot.updateField(field, { sortOrder, sortByField, showDetail })`; `sortByField: null` sorts by label |
| `updatePoint(plot, series, point, {})` removed the point's override | An empty patch changes nothing; a point whose override ends up empty loses it, as `setPoint(..., null)` does |
| `getRangeXfBasesExcluding(range, excludedRows, excludedCols)` and `remapRangeXfs(range, fromXfs, toXfs)` | `getRangeXfBasesExcluding(range, excluded)` with `CellAddress` or A1 entries, and `remapRangeXfs(range, mapping)` with a `Map` (a plain object is `TypeError`) |
| `convertCivilToSerial(civil, true)` and `convertSerialToCivil(serial, true)` | `convertCivilToSerial(civil, { date1904: true })` and `convertSerialToCivil(serial, { date1904: true })`; a bare boolean is `TypeError` |
| `getValues(range)`, `getTypedValues(range)`, `getCellsInRange(range)` needed a range | The block reads `getValues`, `getTypedValues`, `getCellsInRange`, `iterRows` and `listCells` default to the used range; a sheet without one yields nothing |
| `CellXf` keys `hasAlignment`, `hasHorizontal`, `hasVertical`, `hasWrapText`, `hasJustifyLastLine` and `hasProtection` | Removed. An omitted or `null` `horizontal`, `vertical`, `wrapText`, `justifyLastLine`, `locked` or `hidden` is an absent attribute |
| `setComment(cell, { text, author })` with a required `author` | `author` is optional (`''`); Python `Comment(text, author="")` |
| `Font`, `Fill`, `Border`, `CellXf`, `CellStyle`, `Dxf`, `Person`, `Comment`, `WorkbookProtection`, `ProtectedRange`, `ArrayFormula`, `TableStyle` and `PrintTitles` as setter arguments | `FontInput`, `FillInput`, `BorderInput`, `CellXfInput`, `DxfInput`, `CellStyleInput`, `PersonInput`, `CommentInput`, `WorkbookProtectionInput`, `ProtectedRangeInput`, `ArrayFormulaInput`, `TableStyleInput` and `PrintTitlesInput` state only what they set; the record a getter returns passes back as is |
| `setPrintTitles({ rows: Span \| null, columns: Span \| null })` | Each axis is also a span string: `'1:2'`, `'3'`, `'A:B'`, `'B'` |
| `null` cleared any key whose read-back type includes `null` | `Patch<T, Clearable>`: `null` clears only the keys the patch type names, and an empty patch changes nothing |

`ChartInsertKind` is removed. Its stored ordinals map as follows:

| `ChartInsertKind` | Now |
| --- | --- |
| `Column` 0 | `ChartPlotType.Bar` 0 with `barDirection: ChartBarDirection.Col` |
| `Bar` 1 | `ChartPlotType.Bar` 0 with `barDirection: ChartBarDirection.Bar` |
| `Line` 2 | `ChartPlotType.Line` 2 |
| `Area` 3 | `ChartPlotType.Area` 4 |
| `Pie` 4 | `ChartPlotType.Pie` 6 |
| `Scatter` 5 | `ChartPlotType.Scatter` 10 |
| `Doughnut` 6 | `ChartPlotType.Doughnut` 8 |

### Python

| Before | Now |
| --- | --- |
| `Sheet(...)`, `Table(...)`, `Pivot(...)` and the other handle classes could be constructed directly | Handles come only from the workbook (`wb.sheet(...)`, `ws.table(...)`, ...); a direct constructor call raises `TypeError` |
| `shape.update(...)` and `slicer.update(...)` used `None` for "unchanged" | The arguments default to `formulon.UNCHANGED`. `None` clears `Slicer.update(style=None)` and is a `TypeError` elsewhere |
| `picture.set_anchor(row=2, col=0)`, `rename(name)`, `add_picture(..., row=0, col=0)`, `add_chart(..., row=14, col=0)` and the flat `anchor_kind=`, `from_row=` keywords of `add_shape` and `add_slicer` | One `anchor`, a `DrawingAnchorInput`, on a `DrawingPlacementInput`, `ShapeInput` or `SlicerInput`; `drawing.update(name=, description=, hidden=, anchor=)` changes an existing object and merges the anchor per field: `picture.update(anchor=DrawingAnchorInput(from_row=2, from_col=0))`, `add_picture(data, DrawingPlacementInput(anchor=DrawingAnchorInput(from_row=0, from_col=0)))` |
| `set_cell_phonetic_properties(row, col, font_index=..., type=..., alignment=...)` | `set_cell_phonetic_properties(row, col, PhoneticProperties(...))` and `(a1, properties)`; `present` is ignored on input |
| `ws.add_chart(kind, source, grouping=..., anchor=...)` with a `ChartInsertKind` | `ws.add_chart(ChartInsertInput(type=ChartPlotType.BAR, range=..., bar_direction=..., placement=DrawingPlacementInput(anchor=...)))`; `ChartInsertKind` is removed and its ordinals are in the table above |
| `chart.set_type(plot, kind, grouping)`, `chart.set_filter(hidden_series, hidden_categories)` | `chart.set_type(plot, type, bar_direction=..., grouping=...)`, `chart.set_filter(ChartFilter(hidden_series=..., hidden_categories=...))` |
| `chart.set_source(source, direction=..., header_row=..., header_column=...)` | `chart.set_source(ChartSourceInput(range=..., direction=...))`; `chart.get_preview(range=...)` and `update_legend(hidden_entries=...)` follow the JavaScript keys |
| `cache.set_worksheet_source(ref=..., sheet=..., name=...)` | `cache.set_worksheet_source(PivotWorksheetSourceInput(range=..., sheet=..., name=...))`; `set_worksheet_source(None)` clears it |
| `pivot.set_field_date_group(field, periods=..., calendar=..., interval_days=...)` | `pivot.set_field_date_group(field_index, PivotDateGroupInput(periods=..., calendar=..., interval_days=...))` |
| `pivot.set_field_sort(...)` and `pivot.set_field_show_detail(...)` | `pivot.update_field(field_index, sort_order=..., sort_by_field=..., show_detail=...)` |
| `set_selection(active_row=..., active_col=..., ranges=...)` | `set_selection(SheetSelectionInput(active=..., ranges=...))` |
| `table.set_column_totals(column, function=..., label=..., formula=...)` | `table.set_column_totals(column, TableColumnTotalsInput(totals_row_function=..., totals_row_label=..., totals_row_formula=...))` |
| `set_theme_colors(colors=...)` and `set_theme_script_font(scheme=..., script=..., typeface=...)` | `set_theme_colors(ThemeColorsInput(colors))` and `set_theme_script_font(ThemeScriptFont(scheme, script, typeface))` |
| `ws.set_auto_filter(auto_filter)` and `ws.add_sparkline_group(group)` annotated with the read records | `AutoFilterInput(range, columns=..., sort=...)` and `SparklineGroupInput(...)` (a `SparklineInput` has `source` and `location`); the read records are still accepted |
| `Comment(text, author)` with a required author | `Comment(text, author="")` |
| `PivotFilterInput` and `PivotFilter` took their fields positionally | Keyword-only: `PivotFilterInput(field_index=..., type=...)` |
| `formulon.Sheet(wb, 0, "X")`, `formulon.Table(wb, 0)` and the other handle constructors | Raise `TypeError`. Obtain a handle from `wb.sheet()`, `ws.table()`, `ws.pivot()` and the other accessors |
| `update_sparkline_group(...)` and `update_protected_range(...)` | Keyword-only partial updates that default to `UNCHANGED`. `ranges=()` is `InvalidArgument`, and `ranges=UNCHANGED` keeps the stored ranges |
| Rectangle arguments passed by keyword under varying names | They are named `range` (`get_values(range)`, `add_merge(range)`, `set_cell_format(range, ...)`, and so on) or after the JavaScript field, as in `add_data_table(rect, ...)`. Only calls that pass the argument by keyword break |
| `TableProperties.header_row_count`, `totals_row_count` | `header_row`, `totals_row` (booleans) |
| `ChartDataSource.kind` as `"none"`, `"ref"` or `"literal"` | The `ChartSourceKind` `IntEnum` |
| `ProtectedRange` string fields (`password`, `algorithm_name`, `hash_value`, `salt_value`, `security_descriptor`) were `None` when absent | They are `""`, as in JavaScript |
| `formulon.LIB` | Removed from the package namespace. Use the package functions |
| `ErrorName`, `MarginsPt`, `PageLayout`, `Paper`, `Cfvo`, `CellInput`, `PassthroughPart` | `LocaleErrorName`, `PaginationMargins`, `PaginationPage`, `PaginationPaper`, `CfValueObject`, `CellValueInput`; `list_passthroughs()` returns part names as `str` |
| `ConditionalFormatInput(type=..., ...)`, `ColorScale`, `DataBar`, `IconSet` | One dataclass per rule type (`CfCellIsRuleInput`, `CfColorScaleRuleInput`, ...) with `CfColorScaleInput`, `CfDataBarInput` and `CfIconSetInput` payloads; `ConditionalFormatInput` is their union |
| `PivotFieldInput(source_name=...)`, `PivotDataFieldInput(name, field_index)`, `ChartSeries.index`, `ExternalLink.index`, `ChartCategories.format_code` | `PivotFieldInput(field_index=...)`, `PivotDataFieldInput(field_index, name=None)`, `series_id`, `book_number`, `number_format` |
| `insert_rows(row, count)`, `add_sheet(name)`, `copy_sheet(source, insert_before, new_name)`, `Sheet.move(to_index)`, `update_view(visibility=...)`, `add_field_subtotal_fn` | `insert_rows(first, last)`; `add_sheet(name=None, *, insert_before=None)`, `copy_sheet(source, *, insert_before=None, new_name=None)`, `Sheet.move(insert_before)`; `get_visibility()` and `set_visibility()`; `set_field_subtotal_functions(field, fns)` |
| `wb[-1]` raised `IndexOutOfRangeError` | The last sheet; `wb.sheet(-1)` is still `IndexOutOfRangeError` |
| `resolve_color(spec)` defaulted the context, `format_value(value)` defaulted the format | Both arguments are required, and `format_value(value, number_format)` names its second argument as JavaScript does |

### Reads, formulas and values

| Before | Now |
| --- | --- |
| `ws.getValue(cell)` returned a tagged `Value`, and `formulon.toNative(value)` unwrapped it | `getValue`, `getValues`, `listCells`, `getCellsInRange`, `iterRows` and `evaluateFormula` return native values: `null`, a number, a boolean, a string, an `ExcelError` or a 2-D array. The tagged `Value` comes from `getTypedValue`, `getTypedValues`, `evaluateTypedFormula` and `evaluateTypedFormulaArray` |
| `RangeCell.value` was a `Value` | `RangeCell.value` is a native value, and `RangeCell.kind` is the `ValueKind` |
| `formulon.evaluateFormula('=SEQUENCE(2,2)')` returned the top-left value | It returns the whole result: a scalar for 1x1, a 2-D array otherwise |
| `wb.recalc()` before reading a formula result | A read computes dirty cells under `CalcMode.Auto`; `recalc()` stays for `Manual` mode and for computing at a chosen point |
| A string starting with `=` in `setValue` was text | It is a formula, with the failure of `setFormula`. Use `setText` for text that must stay text |
| An unparsable formula evaluated to `#NAME?` or came back as an invalid-argument error | `FormulonError` with a parser status (1000 to 1014) and `parseError` (`code`, `start`, `end`, `line`, `column`) |
| `parseReference` returned `null` for bad text | It throws `FormulonError` (status 1004) |
| `Cell` | `RangeCell` |
| `getExcelProfileId`, `setExcelProfileId`, `ExcelProfileId` | `getProfileId`, `setProfileId`, `ProfileId` |
| `setDefinedName({ localSheetId, ... })` | `setDefinedName({ scope, ... })`, where `scope` is a `SheetRef` or `null` |
| `PivotInput.anchorRow` and `anchorCol`, `SheetSelectionInput.activeRow` and `activeCol` | `anchor: 'E1'` and `active: 'C3'` (A1 strings or `{ row, col }`) |
| Ranges in records were `CellRect` objects only | Any record field that holds a cell or range accepts an A1 string, and an array of ranges accepts one string |
| `Workbook.load` accepted `Uint8Array` | It also accepts `ArrayBuffer` and typed-array views; anything else, a string included, is a `TypeError` naming the method and parameter |

### Part-level members and colours

| Before | Now |
| --- | --- |
| `wb.getFont`, `addFont`, `listFonts`, `getFill`, `addFill`, `listFills`, `getBorder`, `addBorder`, `listBorders`, `getNumFmtString`, `addNumFmt`, `getDxf`, `addDxf`, `listDxfs`, `getCellXf`, `addCellXf`, `listCellXfs`, the cell-style-XF and named-style members, `listPassthroughs`, `getPassthrough` | The same names on `wb.ooxml` |
| `ws.getAutoFilterXml` and its setter, and the same for page setup, margins, print options, header and footer, and sheet properties; `setColumnStyle`, `setRowStyle` and their clear forms; `getCellXfIndex`, `setCellXfIndex`, `clearCellXfIndex`, `setRangeXfIndex` | The same names on `ws.ooxml`. `ColumnLayout.styleXf` and `RowLayout.styleXf` are read with `ws.ooxml.getColumnStyle(col)` and `ws.ooxml.getRowStyle(row)` |
| `fgArgb`, `bgArgb`, `colorArgb` and the other `*Argb` keys | `fg`, `bg`, `color`: a `'#RRGGBB'` string or a `Color` (`kind`, `rgb`, `theme`, `tint`, `indexed`) |
| `Shape.update({ fillRgb, lineRgb })` | `fillColor`, `lineColor` |
| A numeric `type`, `op`, `timePeriod` or `iconSet` in a conditional format or validation | Named by the `CfRuleType`, `ComparisonOperator`, `DatePeriod`, `CfValueObjectType`, `IconSetName` and `ValidationType` tables. `operator` and `timePeriod` use new numbers (`ComparisonOperator` is shared with validation and AutoFilter conditions, and `DatePeriod` follows the file format's order), so a stored number changes meaning; the other tables keep their numbers. `CfIconInput.iconSet` is an `IconSetName` number |

### Python reads, errors and packaging

| Before | Now |
| --- | --- |
| `ws.get_value(cell)` returned a `Value` and `.to_python()` unwrapped it | `get_value`, `get_values`, `list_cells` and `ws[...]` return native values; `get_typed_value` and `get_typed_values` return `Value`. `ws["A1:B2"]` returns a list of rows |
| `formulon.evaluate_formula` returned the top-left value | It returns the whole result, and `evaluate_typed_formula` returns the `Value` |
| A string starting with `=` assigned with `ws[...] =` was text | It is a formula. Use `set_text` for text |
| An unparsable formula raised an invalid-argument error, or evaluated to `#NAME?` | `FormulaSyntaxError` (a `FormulonError` and a `ValueError`, no longer an `InvalidArgumentError`) with `parse_error`, a `ParseError` carrying `code`, `start`, `end`, `line`, `column`. Change `except InvalidArgumentError` around a parse to `except FormulaSyntaxError` (or `ValueError`) |
| `parse_reference` returned `None` for bad text | It raises `FormulaSyntaxError` |
| `PivotAxis.COL`, `ChartBarDirection.COL`, `PivotShowValuesAs.PERCENT_OF_COL`, `RUNNING_TOTAL_IN_COL`, `PERCENT_OF_PARENT_COL` | `PivotAxis.COLUMN`, `ChartBarDirection.COLUMN`, `PERCENT_OF_COLUMN`, `RUNNING_TOTAL_IN_COLUMN`, `PERCENT_OF_PARENT_COLUMN` |
| `table.update(totals_row=True)` overwrote the last data row | The range grows by one row and the totals go below it; `totals_row=False` shrinks it. `PreconditionFailed` when that row is occupied |
| `ws.add_merge` over an existing merge stored both; `list_locale_error_names()` | `AlreadyExistsError`; the list is removed (`get_locale_facts` carries the names) |
| Statuses outside the general ranges raised bare `FormulonError` | One class per range: `IoError`, `EvaluationError`, `FunctionError`, `RecalcError`, `SecurityError`, `BindingError`, `PivotError`, `PrintError`. `InvalidFileError` is an `IoError` and a `ValueError` |
| Font, fill, border, DXF, XF and passthrough methods on `Workbook`; XML-fragment and XF-index methods on `Sheet` | The same names on `wb.ooxml` and `ws.ooxml` |
| `fg_argb`, `bg_argb`, `color_argb`, `CfColor`, `fill_rgb`, `line_rgb` | `fg`, `bg`, `color` as `Color` or `"#RRGGBB"` text; shapes use `fill_color` and `line_color` |
| `Cell`, `ExcelProfileId`, `get_excel_profile_id`, `set_excel_profile_id` | `RangeCell`, `ProfileId`, `get_profile_id`, `set_profile_id` |
| `wb.save("out.dat")` wrote XLSX | `save` picks the format from `.xlsx` or `.xlsb` and refuses any other extension unless `format=` is given |
| Python 3.9 | Python 3.10 or later |
| Corrupt or unsupported package errors shared one class | `InvalidFileError` covers a package that cannot be opened as a workbook |
| `ws.get_spill_info(row, col)` returned a `Spill` with `engaged` | `ws.get_spill(row, col)` returns a `Spill(blocked, range)` or `None` |
| `PIVOT_SHOW_AS_BASE_PREVIOUS`, `PIVOT_SHOW_AS_BASE_NEXT`; `pivot.clear_field_date_group(field)` | `PivotShowAsBase.PREVIOUS`, `PivotShowAsBase.NEXT`; `pivot.set_field_date_group(field, None)` |
| An absent value read as `""`, `-1`, `Color()` or a present flag | `None`: `ProtectedRange` password fields, `PivotCell.field_name` and `number_format`, `TableColumn.totals_row_label` and `totals_row_formula`, `ExternalLink.target`, `ConditionalFormat.formula1`, `formula2` and `text`, `ChartTitle.text` and `formula`, `AutoFilterColumn.dxf_index`, `PivotCacheOptions.missing_items_limit`, `Pagination.print_titles`, the sparkline group colours, and `get_cell_xf_index` for a cell with no XF of its own. `PageSetup.orientation_stated` is gone, and `PhoneticProperties.present` is `stated`, which input ignores |
| `pivot_cache.update_options(missing_items_limit=-1)` for an automatic limit | `None`; `-1` is `InvalidArgumentError` |
| `ws.evaluate_cf_range(range, today)` | `ws.evaluate_cf_range(range, *, today=None, time_period_rules=True)`; a positional `today` is `TypeError` |
| `wb.add_pivot_cache(requested_id=0)` | `requested_id=None` assigns the id; an explicit `0` is `InvalidArgumentError` |
| `2.0` or `True` accepted where an integer is expected; a negative index `ValueError` | Any `float` or `bool` is `TypeError`. A negative position is `IndexOutOfRangeError` (`StatusCode.SHEET_INDEX_OUT_OF_RANGE` for a sheet), and a negative coordinate or quantity is `InvalidArgumentError`. An integer wider than the parameter stays `ValueError`. A ragged `set_values` grid is `InvalidArgumentError`, and `parse_reference` with only one of `base_row` and `base_col` is `TypeError` |
| `wb[-1]` raised `ValueError` | `wb[-1]` is the last sheet, as for a sequence; `wb.sheet(-1)` is `IndexOutOfRangeError` |
| `FormulonError(code, message, context, parse_error_code=..., start=...)` and a `str(e)` ending in `[context]` | `FormulonError(code, message="", context="", parse_error=None)`; `str(e)` is `[CODE_NAME] message`, and the context is in `e.context` |
| `copy.copy(wb)` and `copy.deepcopy(wb)` shared the engine handle | `TypeError` for a `Workbook` and for every handle class; pickling is refused the same way. Use `Workbook.load(wb.save())` for an independent copy |
| `StatusCode.SHEET_INDEX_OUT_OF_RANGE` 5050, `INVALID_SHEET_NAME` 5051, `SHEET_COUNT_LIMIT_EXCEEDED` 5053, `INDEX_OUT_OF_RANGE` 5054; `FN_OVERFLOW`, `SEC_RESOURCE_LIMIT` | 10, 11, 12 and 13; `FUNCTION_OVERFLOW` and `SECURITY_RESOURCE_LIMIT` |

### C and the command line

| Before | Now |
| --- | --- |
| Input and output records had no size field | Every record starts with `uint32_t struct_size`; set it with `FM_STRUCT_INIT(T)` in C or `fm_struct_init<T>()` in C++ |
| `fm_cf_color_t` and the `*_argb` fields of the chart and shape records | `fm_color_t`; shape fields are `fill_color` and `line_color` |
| `fm_workbook_get_excel_profile_id`, `fm_workbook_set_excel_profile_id` | `fm_workbook_get_profile_id`, `fm_workbook_set_profile_id` |
| `fm_compare_text(a, b, profile_id, strength, out)` | `fm_compare_text(a, b, strength, profile_id, out)`; `fm_get_collation_classes` changes the same way |
| Formula entry failed with a generic invalid-argument status | A parser status (1000 to 1014); `fm_get_last_parse_error` returns the position |
| Statuses 7005 to 7007 | Removed; they are internal to the command line |
| `formulon --version` printed the number alone | It prints `formulon <version>` |
| `formulon eval` with a syntax error printed `#NAME?` | Exit status 65, with the position on standard error |
| `recalc -o out.dat` wrote XLSX | `.xlsx` or `.xlsb`, otherwise `--format xlsx\|xlsb` (exit 64) |
| `formulon dump --formulas`, `--values`, `--sheets`, `--metadata` | `formulon dump --view formulas\|values\|sheets\|metadata` (default `formulas`). The four flags are unknown options (exit 64) |
| `formulon paginate --sheet` took an index only | A sheet name or an index, like `dump --sheet` |
| `formulon recalc` reported its outcome as prose on stderr | `recalc --json` prints `{"format":1,"status":"ok","output":...,"bytes":N,"warnings":[...]}` on stdout; with `-o -` it exits 64 |
| `fm_sheet_update_cf_rule`, `fm_sheet_remove_cf_rule`, `fm_sheet_update_protected_range`, `fm_sheet_remove_protected_range` took a position; `fm_sheet_add_cf_rule` wrote `size_t* out_cf_rule_index` | They take the rule's id or the range's name; `fm_sheet_add_cf_rule` writes `const char** out_cf_rule_id`. `fm_sheet_get_cf_rule` is new, and `fm_sheet_get_protected_range` reads by name (`_at` is the positional read) |
| `FM_PIVOT_AXIS_COL`, `FM_PIVOT_SHOW_VALUES_AS_*_COL` | `FM_PIVOT_AXIS_COLUMN`, `FM_PIVOT_SHOW_VALUES_AS_*_COLUMN` (same numbers) |
| `fm_chart_insert_spec_t.title` as a string | `has_title` and an `fm_chart_title_t`; recompile |
| `fm_defined_name_input_t`; `fm_workbook_set_defined_name` took it | Removed. `fm_workbook_set_defined_name(wb, const fm_defined_name_t*)`, and `fm_workbook_get_defined_name(wb, name, local_sheet_id, out_present, out)` reports whether the name exists |
| `fm_sheet_add_table` and `fm_sheet_add_pivot` with separate scalar arguments, and `fm_workbook_parse_reference` with option arguments | One struct each: `fm_table_spec_t`, `fm_pivot_spec_t` and `fm_parse_reference_spec_t`. A table is added with its style toggles in one call |
| `fm_pagination_is_row_break_manual` and `fm_pagination_is_column_break_manual` | Removed. `fm_pagination_get_row_break_at(p, i, fm_row_break_t*)` and `fm_pagination_get_column_break_at(p, i, fm_column_break_t*)` fill a record that carries `manual` |
| The twelve per-property pivot field and item setters, among them `fm_sheet_set_pivot_field_sort` | Removed. `fm_sheet_update_pivot_field` with `fm_pivot_field_patch_t` (`sort_order`, `sort_by_field`, `show_detail` and the others, each with an `_op` of keep, clear or set) and `fm_sheet_update_pivot_field_item` with `fm_pivot_item_patch_t`. `fm_pivot_style_options_patch_t` takes the same form, and `fm_pivot_field_info_t` gains `show_detail` |
| `fm_sheet_set_pivot_field_date_group` with the grouping passed as separate arguments | `fm_sheet_set_pivot_field_date_group` takes `fm_pivot_date_group_spec_t` |
| `fm_filter_column_t` with `custom_count`, `operator1`, `value1`, `operator2` and `value2` | A list of `fm_filter_condition_t` (`operator`, `value`), one or two for a custom column |
| `fm_chart_insert_kind_t`, and the kind argument of `fm_sheet_set_chart_type` and `fm_chart_insert_t` | Removed. `fm_chart_insert_spec_t.type` and `.bar_direction`; `fm_sheet_set_chart_type(wb, sheet, object_id, plot, type, bar_direction, grouping)`. A zero `bar_direction` is a column and is accepted for any type; `BAR` with a type other than bar is `FM_STATUS_INVALID_ARGUMENT` |
| `hidden_series` in the chart legend records | `hidden_entries`; `fm_sheet_set_chart_filter` keeps `hidden_series` |
| `fm_chart_axis_patch_t`, `fm_chart_labels_patch_t`, `fm_chart_display_patch_t` and `fm_chart_series_patch_t` | The axis patch gains `minor_unit`, `minor_gridlines`, `position` and `source_linked`; the labels patch `source_linked` and `deleted`; the display patch `style`; each series role takes an `<role>_op` and an `fm_chart_data_source_spec_t` |
| Records named by role, patches that used `engaged` flags or `-1` sentinels | `_spec_t` is input only, `_info_t` output only, `_t` both and `_patch_t` a partial update (the CHANGELOG lists each rename). Patches carry `fm_patch_op_t` (`FM_PATCH_OP_KEEP`, `_CLEAR`, `_SET`) in a `<field>_op` before each field; `FM_CHART_PATCH_*` is gone |
| `FM_SHAPE_FIELD_*` and `FM_SLICER_FIELD_*` masks, `fm_shape_t`, `fm_slicer_t` | Removed. `fm_shape_spec_t` and `fm_slicer_spec_t` go to add, `fm_shape_patch_t` and `fm_slicer_patch_t` to update, and `fm_shape_info_t` and `fm_slicer_info_t` are read. The anchor is an embedded `fm_drawing_anchor_t`, and `fm_sheet_update_drawing` changes the common fields |
| The fourteen single-field `fm_sheet_set_*` view setters | `fm_sheet_update_view(wb, sheet_index, const fm_sheet_view_patch_t*)`; `fm_sheet_set_selection` stays |
| `fm_workbook_get_table_info` and the workbook-wide table getters | `fm_sheet_get_table_at(wb, sheet_index, table_index, fm_table_info_t*)`, with the name and range included |
| Positional getters without `_at`, reads that signalled "none" with `NOT_FOUND` or a sentinel | `_at` on every positional getter; `(…, int32_t* out_present, T* out)` for an optional read; `NULL` for an absent string; `has_<field>` instead of a NaN or `-1` marker (`fm_sheet_evaluate_cf_range` takes `has_today_serial` before `today_serial`) |
| Collisions and state conflicts returned `FM_STATUS_INVALID_ARGUMENT` | `FM_STATUS_ALREADY_EXISTS` (7) and `FM_STATUS_PRECONDITION_FAILED` (9); an unknown object id is `FM_STATUS_NOT_FOUND` |
| 52 status codes (`FM_STATUS_UNKNOWN_ERROR`, `FM_STATUS_CANNOT_REMOVE_LAST_SHEET`, the `EVAL_*`, `GRAPH_*`, `CRYPTO_*` and other codes no function returned) | Removed from `formulon_status.h`; the CHANGELOG lists them |
| `fm_sheet_get_spill_info` and `fm_spill_info_t.engaged`, `fm_array_formula_info_t.engaged` | `fm_sheet_get_spill(wb, sheet_index, row, col, int32_t* out_present, fm_spill_info_t* out)` and `fm_sheet_get_array_formula(..., out_present, out)`; a blocked anchor is present with `blocked` set |
| `fm_table_style_options_t.present`, `fm_pivot_style_options_t.present`, and the result 0 of `fm_sheet_get_cell_xf_index` for a cell with no XF | `int32_t* out_present` before the out record or value in `fm_sheet_get_table_style_options`, `fm_sheet_get_pivot_style_options` and `fm_sheet_get_cell_xf_index`; it must not be NULL |
| `fm_sheet_clear_pivot_field_date_group` | Removed; `fm_sheet_set_pivot_field_date_group(..., NULL)` clears the grouping |
| `fm_sheet_set_drawing_anchor`, `fm_sheet_set_drawing_name`, `fm_sheet_remove_shape`, `fm_sheet_remove_slicer`, `fm_sheet_get_shape_count` / `_at`, `fm_sheet_get_slicer_count` / `_at` | `fm_sheet_update_drawing`, `fm_sheet_remove_drawing` and `fm_sheet_get_drawing_object_count` / `_at` |
| `fm_sheet_insert_rows(wb, sheet, row, count)` and the other three | `(wb, sheet, first, last)`, inclusive |
| `fm_workbook_add_sheet(wb, name, out)`, `fm_workbook_move_sheet(wb, from, to)` | `fm_workbook_add_sheet(wb, name, insert_before, out)` (`NULL` name takes the next default name) and `fm_workbook_move_sheet(wb, from, insert_before)`; `insert_before == sheet_count` appends |
| A validation or sparkline group addressed by `size_t` index | A `const char*` id: `fm_sheet_get_validation`, `fm_sheet_update_validation`, `fm_sheet_remove_validation`, `fm_sheet_get_sparkline_group`, `fm_sheet_update_sparkline_group`, `fm_sheet_remove_sparkline_group`; `_count` and `_at` stay |
| `FM_ANCHOR_KIND_*`, `FM_ANCHOR_EDIT_AS_*` | `_DEFAULT` is 0 and the other members are 1 to 3; `FM_SHAPE_PAINT_DEFAULT` (0) replaces `FM_SHAPE_PAINT_UNSET` |
| A `-1` or `0xFFFFFFFF` meaning "none" in a record field: pivot `axis`, `cache_field_index`, `group_base_index`, `cache_index`, `show_as_base_field` and `show_as_base_item`, `fm_function_metadata_info_t.max_arity`, `fm_filter_column_t.dxf_index`, `fm_pivot_cache_options_t.missing_items_limit` | `has_<field>` with a `uint32_t` field, or `FM_PIVOT_AXIS_ABSENT` and `FM_CHART_EXTENDED_LAYOUT_ABSENT` for the two enum fields. The CF colour flags (`has_bar_border` and the `has_data_bar_*` colour flags) are removed: an absent colour is `FM_COLOR_KIND_NONE` |
| `<field>_engaged` fields (`fm_page_setup_t`, `fm_page_margins_t`, `fm_print_options_t`, `fm_cf_rule_t` and the others) | `has_<field>` |
| `-1` for the workbook scope of a defined name; `SIZE_MAX` for no excluded data field; the show-as base `Previous` and `Next` numbers | `FM_DEFINED_NAME_SCOPE_WORKBOOK`, `FM_PIVOT_DATA_FIELD_NONE`, `FM_PIVOT_SHOW_AS_BASE_PREVIOUS` and `FM_PIVOT_SHOW_AS_BASE_NEXT` |
| An empty chart title `text` or `formula` read as `""` | `NULL` for the field the title kind does not use |
| `FM_STATUS_SHEET_INDEX_OUT_OF_RANGE` (5050), `FM_STATUS_INVALID_SHEET_NAME` (5051), `FM_STATUS_SHEET_COUNT_LIMIT_EXCEEDED` (5053), `FM_STATUS_INDEX_OUT_OF_RANGE` (5054); `FM_STATUS_FN_OVERFLOW`, `FM_STATUS_SEC_RESOURCE_LIMIT` | (10), (11), (12) and (13); `FM_STATUS_FUNCTION_OVERFLOW` and `FM_STATUS_SECURITY_RESOURCE_LIMIT`. 5050 to 5054 are retired and never reused |
| `FM_STATUS_THREADED_COMMENT_INVALID` (9006) | Retired, never reassigned; the cases it covered return `FM_STATUS_INVALID_ARGUMENT` |
| `int32_t`, `uint32_t` and `size_t` in records | Enum fields are `int32_t`, series `c:idx` and xf indices `uint32_t`, positional indices `size_t`; `fm_picture_insert_spec_t` begins with `struct_size` |

## What was added

- `FormulonOptions.wasm` takes the module bytes or a `WebAssembly.Module`, for Workers and other hosts that cannot locate `formulon.wasm`.
- `convertCivilToSerial` and `convertSerialToCivil` (Python `convert_civil_to_serial` and `convert_serial_to_civil`) convert between a calendar date and time and an Excel serial, for either date system.
- Every drawing has `update(patch)` for its name, description, hidden flag and anchor; `Picture`, `Chart` and `Shape` have `setZOrder` and `snapshot`, and `Slicer` has `setZOrder`.
- `wb.sheetCount`, `wb.hasSheet(ref)`, `formulon.listProfileIds()`, `wb.listThemeScriptFonts(scheme)`, `ws.getVisibility()` / `setVisibility()`, `ws.updateValidation()` / `updateCfRule()`, `pivot.getField()` / `getDataField()` / `getFilter()`, `cache.getRecordValue()`, `ooxml.setFill()` / `setBorder()` / `setCellXf()` / `setDxf()` and, in C, `fm_sheet_set_value`.
- `getCellRectPt` and `getWidthModel` take an optional `mode` that defaults to `GeometryMode.Display`.
- `getTypedValue`, `getDate`, `getUsedRange`, `iterRows`, `getTabColor`, `setTabColor`, `enumName` and the `ExcelError` class in JavaScript, and the Python equivalents; a `Workbook` iterates its sheets, and `getMemoryUsage` is on the WebAssembly package as on the native one.
- `eval -` reads a formula from standard input, `eval --in FILE` evaluates against a workbook, `dump --range A1:B2` limits the dump, and `--local` accepts localized formula text.
- A WASM `Workbook` you forget to dispose may now be released at garbage collection, as the native package already does. See [API conventions](/guides/api-conventions#lifetime).
