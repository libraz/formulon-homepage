---
description: How Formulon versions behave before 1.0, and the steps, renamed members and changed behaviour for moving JavaScript, Python, C and CLI code to the 0.19 release.
---

# Upgrading

## Version policy

Formulon is before 1.0. A minor release (0.18 to 0.19) may change the API incompatibly. A patch release (0.19.1, for example) does not. Every breaking change is listed under BREAKING in the [CHANGELOG](https://github.com/libraz/formulon/blob/main/CHANGELOG.md), together with a migration table of former and current names. Install an exact version and read the CHANGELOG entries between your version and the new one before you move.

## Moving to 0.19

The 0.19 release carries three sets of breaking changes. The first is the new naming: one convention for every public function, type and field in C, JavaScript and Python. The CHANGELOG lists each former name under Name migration; this page repeats the renames that come with a changed signature. The second is the `Sheet` handle classes, calls that throw instead of returning a status, and patches, partial updates and argument shapes that are consistent across JavaScript and Python. The third changes how values are read and entered, how colours, argument errors and syntax errors are reported, and where the part-level members live. The rules behind them are on [API conventions](/guides/api-conventions). No alias remains for a removed form.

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
| `null` for a key that cannot be cleared (`Shape.update` ignored it) | `TypeError`. `null` is accepted only for clearable keys, and a shape patch has two: `fill` and `line` |
| Flat `anchorKind`, `fromRow`, `toRow`, offset and size keys on `ShapeInput`, `SlicerInput` and their patches, and `anchor` on `addPicture` with `row` and `col` | One nested `anchor`: `{ kind?, editAs?, fromRow, fromCol, toRow, toCol, ... }`. A flat key is `TypeError`; an omitted `kind` is the operation's default (one-cell picture, two-cell chart, shape and slicer) |
| `picture.rename(name)`, `chart.rename(name)`, `shape.rename(name)`, `picture.setAnchor(anchor)` and `chart.setAnchor(anchor)` | `drawing.update({ name, description, hidden, anchor })` on any drawing. The anchor merges per key: an omitted key and an omitted `kind` keep the current values. `Shape.update` and `Slicer.update` take the same keys as well as their own. `slicer.update({ name })` is `PreconditionFailed` |
| `AnchorKind` and `AnchorEditAs` numbers (`OneCell` 0, `TwoCell` 1, `Absolute` 2) | `Default` is 0, so `OneCell`, `TwoCell` and `Absolute` are 1, 2 and 3; a shape without a fill or outline of its own reads `null` for `fill` and `line` (it draws its style's), where it read a paint of kind `Unset` |
| `ChartDataSource.kind` was a string | A `ChartSourceKind` number: `None` 0, `Ref` 1, `Literal` 2 |
| `pivot.addFieldSharedItem(field, cacheIndex, false)` | `pivot.addFieldItem(field, { cacheIndex }, { visible: false })`; Python `add_field_item(field, cache_index=..., visible=False)`. `addFieldItem` takes a label or `{ cacheIndex }`, exactly one of the two, and `addFieldSharedItem` exists only on `PivotCache` |
| `cache.setWorksheetSource({ present: true, ref, sheet })` and `{ present: false }` | `cache.setWorksheetSource({ range, sheet, name })` and `cache.setWorksheetSource(null)`. `range` is a `SheetRect` or an A1 range, and `sheet` qualifies an unqualified one. `getWorksheetSource()` returns `null` when the cache has none, otherwise `{ range, name }`, where `range` is a `SheetRect` (the sheet index and the rectangle) or `null` |
| `pivot.setAnchor(rect)` | `pivot.setAnchor(cell)`: one cell, a `CellAddress` or an A1 cell such as `'C3'`, as `PivotInput.anchor` takes. Python `set_anchor(cell)` |
| `ChartSeries.index`, `ChartDataSeries.index`, `ChartUnresolved.seriesIndex` and the `seriesIndex` parameters | `seriesId`; `addSeries` returns it. A point's `index` is unchanged |
| `ExternalLink.index`, `PivotFilterInput.axis` with `fieldName` | `ExternalLink.bookNumber`; `PivotFilterInput.fieldIndex`, a `PivotFieldRef`: the pivot field index, or the source name of the cache field |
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
| `ws.evaluateCfRange(range, { today })` evaluated time-period rules against a date it picked itself when `today` was omitted | `CfRangeEvaluationOptions`, `{ today?, timePeriodRules? }`: with `timePeriodRules: false` no date is used and no `TimePeriod` rule matches; the two options together are `InvalidArgument` |
| `wb.addPivotCache(0)` | `wb.addPivotCache()` or `addPivotCache(null)` assigns the id; an explicit `0` is `InvalidArgument` |
| A negative row, column or index was `RangeError` | A negative position is `FormulonError` with `StatusCode.IndexOutOfRange` (`SheetIndexOutOfRange` for a sheet); a negative coordinate or quantity is `StatusCode.InvalidArgument`. `RangeError` stays for a fractional or non-finite number |
| `recalcParallel(-1)` was `RangeError` | `InvalidArgument`, as is a count above 8; the argument is optional |
| Importing `@libraz/formulon-native` threw when no prebuild matched | The import succeeds and `createFormulon()` rejects with a plain `Error` naming the platform |
| `StatusCode.SheetIndexOutOfRange` 5050, `InvalidSheetName` 5051, `SheetCountLimitExceeded` 5053, `IndexOutOfRange` 5054; `FnOverflow`, `SecResourceLimit` | 10, 11, 12 and 13; `FunctionOverflow` and `SecurityResourceLimit`. Compare against the `StatusCode` members, not the numbers |
| `StatusCode.ThreadedCommentInvalid` (9006), Python `ThreadedCommentInvalidError` | Retired, never reassigned: a malformed timestamp, a mention outside the text, an empty person name and `done` on a reply are `InvalidArgument` |

```js run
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

### Updates, resets, tables and units

| Before | Now |
| --- | --- |
| `setPageSetup`, `setPageMargins`, `setPrintOptions`, `setHeaderFooter`, `setView`, `setFormatDefaults`, `setCellFormat`, `setIterative`, `setTableStyleDefaults`, `Pivot.setGrandTotals`, `Pivot.setOptions`, `Chart.setAxis`, `setDisplay`, `setSeries`, `setPlot` | The same name with `update`. Each merges the keys of its patch. Python takes keyword arguments that default to `UNCHANGED` |
| `Chart.setLegend(patch)`, `Chart.setPoint(..., patch)` | `updateLegend(patch)` and `updatePoint(..., patch)` merge; `setLegend(legend \| null)` and `setPoint(..., point \| null)` replace the record or remove it |
| `clearPinnedNow()`, `removeAutoFilter()`, `removeRowBreak(row)`, `ws.setSheetProtection({ enabled: false })` | `setPinnedNow(null)`, `setAutoFilter(null)`, `setRowBreak(row, null)`, `setSheetProtection(null)` |
| `clearRowHeight`, `clearColumnWidth`, `clearTheme`, `clearColumnStyle`, `clearRowStyle` | `resetRowHeight`, `resetColumnWidth`, `resetTheme`, `resetColumnXfIndex`, `resetRowXfIndex` |
| `ws.clearAutoFilter()` | `ws.clearAutoFilterCriteria()`; `ws.setAutoFilter(null)` removes the filter |
| `wb.addTable(input)`, `wb.table(index)`, `wb.listTables()`, `wb.removeTable(ref)` | The same calls on `ws`. A table index is local to its sheet, and `wb.table(name)` finds a table by name on any sheet |
| `ws.addHyperlink(cell, link)`, `addHyperlinkRange` | `ws.setHyperlink(cell, link)`; `null` removes the link. The cells a link covers are `HyperlinkInput.range` (a `CellRect` or an A1 range that starts at the key cell) |
| `ws.addRowBreak(row)`, `ws.addColumnBreak(col)` | `ws.setRowBreak(row, { first?, last?, manual? })`, `ws.setColumnBreak(col, ...)`; breaks read as `{ row, first, last, manual }` |
| `pivot.addFieldSharedItem(field, cacheIndex)`, `pivot.updateItem` | `pivot.addFieldItem(field, { cacheIndex })`, `pivot.updateFieldItem` |
| `getStyleInfo()` / `updateStyleInfo()`, and the style fields of `TableProperties` | `getStyleOptions()` / `updateStyleOptions(patch)` on `Table` and `Pivot` |
| `dxfId` on a conditional-format rule | `dxfIndex` |
| `getActiveSheet()` | `activeSheet()` |
| Margins `left`, `right`, `top`, `bottom`, `header`, `footer`; `scale`; `zoomScale` | `leftIn` and so on (inches); `scalePct`; `zoomPct` |
| `setRowHeight(rows, height)`; `width`, `defaultColWidth`, `defaultRowHeight` | `setRowHeight(rows, heightPt)`; `widthChars`, `defaultColumnWidthChars`, `defaultRowHeightPt` |
| `pxWidth` / `pxHeight`; `rotation`; `gapWidth`; `transparency` | `widthPx` / `heightPx`; `rotationDeg`; `gapWidthPct`; `transparencyPct` |
| `firstSliceAngle`; `normalFontSize`; a font's `size`; `effectiveDefaultRowHeight` | `firstSliceAngleDeg`; `normalFontSizePt`; `sizePt`; `effectiveDefaultRowHeightPt`. A field with no unit (`indent`, `textRotation`, `fitToWidth`, `fitToHeight`) keeps its name |

Three defaults changed. Data validation `allowBlank`, `showInputMessage` and `showErrorMessage` default to `true`, as in Excel's dialog, so a rule that left `allowBlank` out now accepts an empty cell. Sheet protection `allow*` flags start from Excel's defaults (selecting cells allowed, everything else not). A new table or pivot takes the style from the workbook's table-style defaults, `TableStyleMedium2` with row stripes when none is set.

A name or id that is already taken throws `StatusCode.AlreadyExists` (Python `AlreadyExistsError`), and a refusal that depends on the workbook's state throws `StatusCode.PreconditionFailed`: removing the last sheet or the last visible sheet, making a hidden sheet active, a table or PivotTable range that overlaps another object, a pivot cache still in use. Both used to be `InvalidArgument` or a dedicated code, and `CannotRemoveLastSheet` and 51 other status codes that no call returned are removed. An unknown object id (chart, drawing object, shape, slicer, picture, threaded comment, pivot cache) is `NotFound`, and a foreign handle is `InvalidArgument` in both languages.

Setters now refuse what Excel refuses, with `InvalidArgument`: a row height above 409 pt, a column width above 255 characters, a font size outside 1 to 409, cell text over 32,767 characters, a zoom or print scale outside 10 to 400. A file that carries such a value still loads, clamped as Excel clamps it.

In a patch, `undefined` (Python: an omitted argument) keeps a field, `null` (`None`) clears a field that can be cleared, and a value sets it; `null` on any other field, a boolean key with no cleared state included, is `TypeError` on every patch path. The password fields of a protected range, the `fill` and `line` of a shape and `PageSetupPatch.orientation` can be cleared. One `ws.updateView(patch)` (`ws.update_view`) replaces the separate view setters; a patch that sets both a freeze and a split is `InvalidArgument`. An absent optional string reads `null` (`None`) instead of an empty string.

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
| `CfMatch` as one record with `dxfIndexEngaged`, `barLengthPct`, `barFill`, `barBorderEngaged`, `iconSetName`, `iconIndex` and the other flat fields | One of four shapes told apart by `kind`: `dxfIndex` (`null` when the rule applies no format), `color`, `bar` (`lengthPct`, `axisPositionPct`, `isNegative`, `fill`, `border` or `null`, `gradient`, `direction`) or `icon` (`iconSet`, `iconIndex`) |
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
| `Column` 0 | `ChartPlotType.Bar` 0 with `barDirection: ChartBarDirection.Column` |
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
| `shape.update(...)` and `slicer.update(...)` used `None` for "unchanged" | The arguments default to `UNCHANGED`. `None` clears `Slicer.update(style=None)` and is a `TypeError` elsewhere |
| `picture.set_anchor(row=2, col=0)`, `rename(name)`, `add_picture(..., row=0, col=0)`, `add_chart(..., row=14, col=0)` and the flat `anchor_kind=`, `from_row=` keywords of `add_shape` and `add_slicer` | One `anchor`, a `DrawingAnchorInput`, on a `DrawingPlacementInput`, `ShapeInput` or `SlicerInput`; `drawing.update(name=, description=, hidden=, anchor=)` changes an existing object and merges the anchor per field: `picture.update(anchor=DrawingAnchorInput(from_row=2, from_col=0))`, `add_picture(data, DrawingPlacementInput(anchor=DrawingAnchorInput(from_row=0, from_col=0)))` |
| `set_cell_phonetic_properties(row, col, font_index=..., type=..., alignment=...)` | `set_cell_phonetic_properties(row, col, PhoneticProperties(...))` and `(a1, properties)`; `present` is ignored on input |
| `ws.add_chart(kind, source, grouping=..., anchor=...)` with a `ChartInsertKind` | `ws.add_chart(ChartInput(type=ChartPlotType.BAR, range=..., bar_direction=..., anchor=DrawingAnchorInput(...)))`; `ChartInsertKind` is removed and its ordinals are in the table above |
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
| Rectangle arguments passed by keyword under varying names | They are named `range` (`get_values(range)`, `add_merge(range)`, `update_cell_format(range, ...)`, and so on) or after the JavaScript field, as in `add_data_table(rect, ...)`. Only calls that pass the argument by keyword break |
| `TableProperties.header_row_count`, `totals_row_count` | `header_row`, `totals_row` (booleans) |
| `ChartDataSource.kind` as `"none"`, `"ref"` or `"literal"` | The `ChartSourceKind` `IntEnum` |
| `ProtectedRange` string fields (`password`, `algorithm_name`, `hash_value`, `salt_value`, `security_descriptor`) were `None` when absent | They are `""`, as in JavaScript |
| `formulon.LIB` | Removed from the package namespace. Use the package functions |
| `ErrorName`, `MarginsPt`, `PageLayout`, `Paper`, `Cfvo`, `CellInput`, `PassthroughPart` | `LocaleErrorName`, `PaginationMargins`, `PaginationPage`, `PaginationPaper`, `CfValueObject`, `CellValueInput`; `list_passthroughs()` returns part names as `str` |
| `ConditionalFormatInput(type=..., ...)`, `ColorScale`, `DataBar`, `IconSet` | One dataclass per rule type (`CfCellIsRuleInput`, `CfColorScaleRuleInput`, ...) with `CfColorScaleInput`, `CfDataBarInput` and `CfIconSetInput` payloads; `ConditionalFormatInput` is their union |
| `PivotDataFieldInput(name, field_index)`, `ChartSeries.index`, `ExternalLink.index`, `ChartCategories.format_code` | `PivotDataFieldInput(field_index, name=None)`, `series_id`, `book_number`, `number_format` |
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
| `ws.getAutoFilterXml` and its setter, and the same for page setup, margins, print options, header and footer, and sheet properties; `setColumnStyle`, `setRowStyle` and their clear forms; `getCellXfIndex`, `setCellXfIndex`, `clearCellXfIndex`, `setRangeXfIndex` | The same names on `ws.ooxml`. `ColumnLayout.styleXf` and `RowLayout.styleXf` are read with `ws.ooxml.getColumnXfIndex(col)` and `ws.ooxml.getRowXfIndex(row)` |
| `fgArgb`, `bgArgb`, `colorArgb` and the other `*Argb` keys | `fg`, `bg`, `color`: a `'#RRGGBB'` string or a `Color` (`kind`, `rgb`, `theme`, `tint`, `indexed`) |
| `Shape.update({ fillRgb, lineRgb })` | `Shape.update({ fill, line })`: the chart paint records, whose `color` is a `Color`; `null` removes the shape's own paint so it draws its style's |
| A numeric `type`, `op`, `timePeriod` or `iconSet` in a conditional format or validation | Named by the `CfRuleType`, `ComparisonOperator`, `DatePeriod`, `CfValueObjectType`, `IconSetName` and `ValidationType` tables. `operator` and `timePeriod` use new numbers (`ComparisonOperator` is shared with validation and AutoFilter conditions, and `DatePeriod` follows the file format's order), so a stored number changes meaning; the other tables keep their numbers. `CfIconInput.iconSet` is an `IconSetName` number |

### Entry points, sheets and collections

A sheet-scoped call moves from the workbook onto a `Sheet` handle, and the sheet argument disappears:

```diff
- wb.setNumber(sheet, row, col, 42)
+ wb.sheet(sheet).setNumber(row, col, 42)
```

```diff
- wb.set_number(sheet, row, col, 42.0)
+ wb[sheet].set_number(row, col, 42.0)  # or wb.sheet(sheet)
```

Calls that address the whole workbook (`save`, `recalc`, `addFont`, `setDefinedName`, `setProfileId` and the others without a sheet argument) stay on `Workbook`.

| Before | Now |
| --- | --- |
| `const Module = await createFormulon()`; `Workbook` and `evalFormula` exported at the top level of `@libraz/formulon-native` | `const formulon = await createFormulon()` resolves to the `Formulon` object in both packages, and the native package has no top-level `Workbook`. Use `formulon.Workbook` |
| `if (!r.status.ok)` on a `{ status, ... }` result; `r.value`, `r.index`, `r.bytes`; `lastErrorMessage()` | The call returns the value and throws `FormulonError` (`code`, `message`, `context`); use `try` / `catch`. List results are plain arrays, and a lookup with no match returns `null`. Result types lose their `Result` suffix, and update inputs take `Patch<T>` |
| `e instanceof FormulonError` across the two packages | True within one package. Across `@libraz/formulon` and `@libraz/formulon-native` test `e.name === 'FormulonError'` |
| `saveAs(format)` | `wb.save(format)` |
| A value compared with a number | A union discriminated by `kind`: `v.kind === ValueKind.Error`. A value has only the fields of its kind, and `boolean` is a real `boolean` |
| The embind `delete()`, `clone()` and `isDeleted()`, `wb instanceof Module.Workbook`, `wb.$$` | `wb.dispose()` or `wb[Symbol.dispose]()`, and `wb.disposed`. Any other call on a disposed workbook throws `FormulonError` with `StatusCode.BindingInvalidHandle`. `Workbook` is a plain class that each `createFormulon()` call builds anew, so two calls never share one |
| A sheet index or name as the first argument of every sheet-scoped call | `wb.sheet(key)` returns the `Sheet` for an index, a name (compared without regard to case) or another `Sheet`. `wb.sheet(0)` and `wb.sheet('Data')` are one object when they name the same sheet, and the handle follows its sheet through add, copy, move and rename. After `removeSheet` it throws `StatusCode.NotFound` (Python `NotFoundError`) |
| `sheetCount()`, `sheetName(i)`, `renameSheet(s, n)`, `moveSheet(s, i)` | The property `wb.sheetCount` (Python `len(wb)`), `hasSheet(ref)` (`ref in wb`), `sheet(i).name`, `wb.sheet(s).rename(n)`, `wb.sheet(s).move(i)`. `sheet(name).index` finds a sheet by name and throws when there is none |
| `tableCount()` with `tableAt(i)`, `getCellPhoneticRunCount` with `getCellPhoneticRun`, and every other count paired with an indexed getter | One `list*` call returns a fresh array: `listTables()[i]`, `getCellPhoneticRuns(row, col)`, `listCells`, `listPivots`, `PivotCache.listFields`, `PivotCache.listFieldSharedItems`, `listFonts`, `listFills`, `listBorders`, `listCellXfs`, `listCellStyleXfs`, `listDxfs`, `Pivot.listFieldItems`. Only `PivotCache.getRecordCount` remains |
| `listTables()`, `listPivots()`, `listCharts()`, `listShapes()` and `listSlicers()` returned records | They return handles; map each through `getProperties()` before `JSON.stringify`. The record types are named after the handle class with a `Properties` suffix: `TableEntry` is `TableProperties`, `ChartInfo` is `ChartProperties`, `ImageResult` is `ImageInfo`, `ImageInsertOptions` is `DrawingPlacementInput`, `DrawingObject` is `DrawingProperties`, `Shape` is `ShapeProperties`, `Slicer` is `SlicerProperties`, and `PivotProperties` is new. In Python `Table`, `Chart`, `Shape` and `Slicer` are handle classes, and `__all__` exports both them and the `*Properties` records |
| `pivotFieldAdd(sheet, p, spec)`, `pivotSetName` | `ws.pivot(p).setFieldAxis(field, axis)` and `addDataField(spec)`, `Pivot.rename`. The parent keeps `add*`, `remove*`, `list*` and the accessor (`ws.table(name)`, `ws.pivot(p)`, `ws.chart(id)`), and every `add*` returns the handle |
| `evalFormula`; `setSheetFitToPage(sheet, b)`; `setSparklineGroupSparklines`, `setThreadResolved`; `insertImage`; `removeShape`, `removeSlicer`; `listDrawingObjects` | `evaluateFormula` (Python `evaluate_formula`); `ws.updatePageSetup({ fitToPage: b })`; folded into `updateSparklineGroup` and `updateThreadedComment`; `addPicture`; `removeDrawing`; `listDrawings` (`listPictures` is new) |
| `String(addNumFmt(code))` as a pivot number format | The format code itself |
| `getFunctionMetadata` and the other state-free functions on `Workbook` | Members of the `Formulon` object: `getFunctionMetadata`, `listFunctionNames`, `localizeFunctionName`, `canonicalizeFunctionName`, `localizeFormula`, `canonicalizeFormula`, `getLocaleFacts`, `compareText`, `getCollationClasses`, `getImageInfo`. Python has `get_image_info` at module level |
| `errorDisplayName(code)`, which gave `#UNKNOWN!` for an unknown code | `ErrorDisplayName[ErrorCode.Div0]`, Python `ErrorCode.display_name`. An unknown code is `undefined` in JavaScript and `ErrorCode(code)` raises `ValueError` in Python |

### Errors, logging and options

| Before | Now |
| --- | --- |
| Argument-error text differed between the WebAssembly package, the native package and Python (a `formulon: ` prefix, `argument <n>`, C type names such as `uint32`) | One shape in all three: `<Class>.<method> <path> <constraint>`, for example `Sheet.updateView patch.zoomPct must be an integer` and `Sheet.remove_validation validation 99 is out of range (0 items)`. The class is the one the call was made on, the path names a record field (`patch.sparklines[2].location`), and the constraint comes from a fixed vocabulary listed on [API conventions](/guides/api-conventions#errors-a-wrong-call-and-a-refused-value). Match on the class and `code`, not the text |
| A negative value for an unsigned field or a coordinate was `RangeError`; a value beyond 32 bits was `RangeError` | A negative value is `InvalidArgument` (Python `InvalidArgumentError`). A fractional, NaN or infinite number is `RangeError` (Python `TypeError`), a value beyond 32 bits is `RangeError` (Python `ValueError`), and an index past the end is `IndexOutOfRange` |
| `setDate1904('yes')`, `setCalcOnSave(null)`, `parseReference(text, { r1c1: 1 })`, `updateView({ showGridLines: 1 })`; Python `set_date1904(1)`, `format_reference(range, absolute=1)` read as truthy or falsy | `TypeError`. A boolean argument or field takes `true` or `false` only |
| `Workbook.setIterative` errors; `PivotCache` errors under another label; extra arguments to a static factory or module function | Errors are labelled `Workbook.updateIterative` and `PivotCache.<method>`. `Workbook.createDefault`, `Workbook.load` and the module functions throw `takes at most <n> arguments` |
| `getStatusName(code)` on the `Formulon` object, Python `get_status_name(code)` | `enumName(StatusCode, code)`, Python `enum_name(StatusCode, code)`. C keeps `fm_get_status_name` |
| `setLogSink(sink)` with a sink that took the engine's JSON line as a `Uint8Array` and returned a status | The sink receives a parsed `LogEvent`, `{ level, event, ...fields }` with `level` a `LogLevel`, which it owns |
| `createFormulon(options)` with an unchecked option bag | Both packages reject with `TypeError` for a non-object, an unknown key, a `locateFile`, `print` or `printErr` that is not a function, and an empty or non-binary `wasm`; the native package then ignores the values. `FORMULON_NATIVE_ROOT` replaces the directory searched for the prebuild |
| `canonicalizeFormula` and `localizeFormula` rewrote malformed text | Both check the grammar and throw with `parseError` offsets (UTF-16) into the text passed. Python `canonicalize_formula` and `localize_formula` and the CLI `eval` command with `--profile` do the same, and the CLI prints the position in the text as typed |
| `formatReference(range, ReferenceRangeInput)`; Python `format_reference` | `formatReference(range, { sheetName, absolute })`, where `range` is an A1 string, a `CellRect` or a `ParsedReference`. `ReferenceRangeInput` is removed. Python `format_reference(range, sheet_name=None, absolute=False)` |
| `evaluateCfRange(range, { today, timePeriodRules })` with an untyped bag | The options are `CfRangeEvaluationOptions`: `evaluateCfRange(range, options?)`. A positional `todaySerial` is gone, and an omitted `today` is the pinned clock, else the local date |
| `formatValue(value, formatCode)` with a tagged `Value` only | It takes any native cell value (a number, string, boolean, `Date`, `ExcelError` or tagged `Value`) and converts it as `setValue` does; `undefined` and an array are `TypeError`. Python `format_value` converts the same way |
| `getCellsInRange(range, cursor, limit)` and `getInvalidCells(cursor, limit)` | `getCellsInRange(range, { cursor, limit })` and `getInvalidCells({ cursor, limit })` take a `PageOptions` object; a third positional argument is `TypeError` |
| `getColumnWidthPt`, `getRowHeightPt`, `SheetOoxml.getColumnXfIndex` and `getRowXfIndex` took an index | They also accept an A1 column or row (`'B'`, `'3'`); a span such as `'B:D'` is `InvalidArgument` |
| `SheetView.showRowColHeaders`; `SheetFormatDefaults` keys `defaultColWidthChars`, `baseColWidthChars`, `effectiveDefaultColWidthChars` | `showRowColumnHeaders`; `defaultColumnWidthChars`, `baseColumnWidthChars`, `effectiveDefaultColumnWidthChars` (Python `default_column_width_chars` and so on, also as `update_format_defaults` keywords) |
| `PivotFilterInput.value` and `valueHigh` could not be `null`; `TableColumnTotalsInput` required `name` | Both accept the record a read returns: `null` means absent, and `name` is ignored. `Sheet.addProtectedRange(input)` names its parameter `input` |

### Dates, values and cell formats

| Before | Now |
| --- | --- |
| `setValue(Date)` and `setPinnedNow(Date)` read the UTC fields | A `Date` is read through its local getters (`getFullYear()` to `getSeconds()`, milliseconds dropped), as Python reads a naive `datetime`. An Invalid Date is `RangeError` |
| A date-time argument took different shapes per call | One union everywhere: a `CivilTime` (`hour`, `minute` and `second` default to 0) or a `Date`; Python `date` or `datetime`. The slots are `setValue`, `setPinnedNow`, `ThreadedCommentInput.created`, `PivotCache.setRecordValue`, `PivotCache.addFieldSharedItem`, the `start` and `end` of `PivotDateGroupInput`, `convertCivilToSerial` and the `today` option of `evaluateCfRange` |
| `ThreadedCommentInput.created` as a `YYYY-MM-DDTHH:MM:SS.ss` string | `ThreadedCommentInput.created` reads a `Date` through its UTC getters and a civil object as UTC. Python converts an aware `datetime` to UTC, treats a naive one and a `date` as UTC, and returns `created` as naive UTC; any other slot still refuses an aware `datetime` with `ValueError` |
| `PivotCache.addFieldSharedItem(field, value, { date: true })` | A `Date` is a date and a number is a number; the option is gone. A date item's value is its serial in both bindings, `PivotCacheValue` has `isDate` (Python `is_date`), and a pivot cell reads the serial with its `numberFormat` saying it is a date |
| `ThreadedComment.created` as a string | `CivilTime` (Python `datetime`), or `null` when the stamp is absent or cannot be parsed. `getDate` returns a `Date` whose local fields carry the serial, so `ws.setValue(r, c, ws.getDate(r, c))` round-trips |
| `evaluateCfFormula` returning a tagged `Value`; `Value.to_python()`; `setError` with an error code number; `validateValue` with a `Value` | `evaluateCfFormula` returns a `boolean` (as `evaluate_cf_formula` does); `formulon.to_native(value)` replaces `Value.to_python()`; `setError` also accepts an `ExcelError`; `validateValue` (`validate_value`) accepts the value union of `setValue` |
| `formulon.toNative(value)` unwrapped only scalars | It converts a `Value` to `null`, a number, a boolean or a string; an error, array, reference or lambda stays a `Value`. Python `formulon.to_native(value)` does the same |
| A pivot filter as `valueKind`, `valueInt`, `valueDouble`, `valueText`, `valueHighText`; `PivotFilterOperandKind` | `value` and `valueHigh` (a number, a string or `null`); `PivotFilterOperandKind` is removed from both bindings. A pivot cell's `value` and a shared item's `value` are native values, so `cell.value.text` is `cell.value` |
| `setCellFormat(range, patch)` | `updateCellFormat(range, patch)` and `getCellFormat(cell)` (Python `update_cell_format`, `get_cell_format`) change and read the number format, font, fill, border, alignment and protection. An omitted key keeps the attribute and `null` clears it; a whole column (`"D:D"`), row (`"3:3"`) or sheet range formats that axis. `getCellFormat` reports `source`, and the XF index stays on `ws.ooxml.getCellXfIndex`. In Python `add_border` takes a record and `add_cell_xf` a `CellXfInput` |
| `getNumFmtString(id)`, `addNumFmt(code)`; `numFmtId` as the name of a format | `numberFormat` is the name everywhere; `getNumberFormat(id)` and `addNumberFormat(code)` serve the table of formats, and `numFmtId` stays only for the XF-level id. A `Dxf` carries `numberFormat` as a format code (`string \| null`), and the id is allocated on save |
| `CellXf.styleXf`, and "style" used for XF indices | `styleXfIndex`, and `horizontal` and `vertical` for alignment. The XF-index family is spelled `*Xf*` (`setColumnXfIndex`, `setRowXfIndex`, `getColumnXfIndex`, `getRowXfIndex`, `remapRangeXfs`, `snapshotRangeXfs`, `restoreRangeXfs`), and "style" means a named style only. Icon sets use `iconSet` with `iconIndex`, and `setCellPhoneticProperties` takes `fontIndex` |
| `wb.ooxml.setCellStyle`, `getCellStyle`, `removeCellStyle`, `listCellStyles`; `hasPassthrough` | The registries of table styles and cell styles (`list`, `get`, `set`, `remove`) are on `Workbook`. `hasPassthrough(path)` returns a boolean, and `setDefaultFont` gains `getDefaultFont()` |
| `ShapeInput`, `SlicerInput` and chart series add took the same record as their patches | Separate types with required keys: `ShapeInput` and `ShapePatch`, and the same for slicers and the chart series add. `signature` is the one name for a signature field |
| `CfValueObjectInput`, `CfIconInput` | `CfValueObject`, `CfIcon` |

### Method shapes

Names are JavaScript; Python uses the snake_case equivalents, and a record argument is a keyword-only argument list there.

| Before | Now |
| --- | --- |
| `setIterative(enabled, maxIterations, maxChange)` | `updateIterative(patch)`; an omitted field keeps the stored value. `maxIterations` is 1 to 32767 when set: 0 or a larger value is `InvalidArgument` and is no longer stored as 32767, and a negative `maxChange` is `InvalidArgument` |
| `setPinnedNow(y, m, d, h, mi, s)` | `setPinnedNow(time)` with a `CivilTime` or a `Date`; `null` clears the pin. Python takes and returns a naive `datetime.datetime` |
| `setSheetPrintTitles(sheet, repeatRows, repeatCols)`, `getSheetPrintTitles(sheet)` | `ws.setPrintTitles(titles)`, `ws.getPrintTitles()` with `PrintTitles = { rows: Span \| null, columns: Span \| null }` and `Span = { first, last }` (0-based, inclusive). `Pagination.printTitles` has the same type |
| `pivotSetGrandTotals(sheet, pivot, rows, cols)`; `PivotGrandTotals.cols` | `ws.pivot(pivot).updateGrandTotals({ rows, columns })`; `columns` |
| `setComment(sheet, row, col, author, text)`, where empty text removed the comment | `ws.setComment(row, col, { text, author? })` writes the comment, empty text included. `ws.setComment(row, col, null)` removes it and does nothing when the cell has none. A cell that holds a threaded comment is `AlreadyExists` |
| `setWorkbookProtection(p)` and `setSheetProtection(sheet, p)`, where an all-zero record cleared them | `wb.setWorkbookProtection(null)` and `ws.setSheetProtection(null)` remove them; an all-zero workbook-protection record still does. Sheet protection has no `enabled` field: a record means protected, and `updateSheetProtection(patch)` changes single flags |
| `setCellPhoneticRuns(sheet, row, col, runs)` | `ws.setCellPhoneticRuns(row, col, runs)`; `null` and `[]` clear |
| `addHyperlink(sheet, row, col, target, display, tooltip, location)` | `ws.setHyperlink(row, col, { target, location?, display?, tooltip? })` sets or replaces the cell's link; a `null` target is an in-workbook link and requires `location`, and `range` widens the link over several cells |
| `removeMergeAt` | `removeMerge` |
| `setThemeScriptFont(major, script, typeface)` | `setThemeScriptFont({ scheme, script, typeface })` with `scheme` a `FontScheme` (`Major` or `Minor`); `getThemeScriptFont({ scheme, script })`. Python `set_theme_script_font(ThemeScriptFont(scheme=..., ...))`; `FontScheme.None` and any other value are `InvalidArgument` |
| `editThreadedComment(sheet, id, text, mentions)`; `addThreadedComment(sheet, partial)` | `ws.updateThreadedComment(id, { text?, mentions? })`; `ws.addThreadedComment(input)` with `ThreadedCommentInput` |
| `setDefinedName`, `setDefinedNameScoped`, `setDefinedNameAttrs` | `setDefinedName({ name, formula, scope?, comment?, hidden? })`; `scope` is a sheet index or name, and `null` or omitted is workbook scope. `getDefinedName` and `removeDefinedName(name, scope?)` take the same. Setting an existing name replaces every attribute, and an empty formula is `InvalidArgument` (use `removeDefinedName`) |
| `getTheme(): Theme` | `getThemeFonts(): ThemeFonts` and `getThemeColors(): ThemeColors`; the `Theme` type is gone |
| `setSheetViewMode(sheet, mode: string)`, `setSheetTabHidden(sheet, hidden)` | `ws.updateView({ viewMode })` with a `SheetViewMode`; the tab state is `ws.setVisibility(visibility)`, very hidden included. `SheetView.tabHidden` is gone |
| `setTableStyleDefaults` and `setSheetFormatDefaults` taking an inline object | `updateTableStyleDefaults` and `updateFormatDefaults` take a `...Patch` record: an omitted key keeps the value, and `null` clears a nullable one |
| `pivotFieldSetAxis(..., axis \| -1)`; `pivotCacheCreate(requestedId = 0)`; `pivotFieldSetNumberFormat(..., utf8)` | `pivot.setFieldAxis(field, axis: PivotAxis \| null)`; `addPivotCache(requestedId?)`; `pivot.updateField(field, { numberFormat })` with a format code |
| `setColumnStyle`, `setRowStyle` | `setColumnXfIndex`, `setRowXfIndex` |
| `set*Xml(sheet, '')`, `setCellPhonetic(..., '')`, and empty captions, custom names, number formats and style names clearing a value | Pass `null`; the matching getters return `null` instead of `''` |
| `setSheetPrintArea(sheet, '')` | `ws.setPrintArea(null)` and `ws.setPrintArea([])` both clear; `getPrintArea` returns `null` (Python `None`) when none is set, where JavaScript returned `[]` |
| `PivotCache.setOptions` | `PivotCache.updateOptions` |
| A chart without a title or legend read a record whose `kind` or `position` was `None` | `title: null` and `legend: null`; a patch with `null` removes it |
| `Chart.setDisplay(sheet, objectId, blanksAs, plotVisibleOnly)` | `Chart.updateDisplay(patch)` (Python `update_display`) with `blanksAs`, `plotVisibleOnly` and `naAsBlank`. An omitted key keeps the element, `null` removes it, a value sets it |
| `addMerge`, `addDataTable`, `addPerson`, `PivotCache.addFieldSharedItem` returned nothing | They return what they created: the stored `CellRect`, the top-left `CellAddress` of the result range, the stored id, and the new item's index |

### Enums

A member that stood for "absent" is removed from its table, and the field or argument is `null` (Python `None`) instead. Reading the removed member gives `undefined` in JavaScript and `AttributeError` in Python, and setting it throws `TypeError`.

| Enum | Removed member | Now |
| --- | --- | --- |
| `ChartAxisCrosses`, `BlanksAs` (was `ChartBlanksAs`) | `Absent` | `null` |
| `ChartLegendPosition` | `None` | `null` (no legend) |
| `ChartTitleKind` | `None` | `null` (no title) |

A closed set that has a default in the file format puts that default at 0 and lists the rest in the order of the format's schema. Where one concept had a table per feature, one table now serves them all. Code that writes the numbers instead of the names changes meaning:

| Enum | Before | Now |
| --- | --- | --- |
| `AnchorEditAs` | `TwoCell` 0, `OneCell` 1, `Absolute` 2 | `Default` 0, `OneCell` 1, `TwoCell` 2, `Absolute` 3 |
| `ChartAxisCrosses` | `AutoZero` 1, `Min` 2, `Max` 3, `At` 4 | `AutoZero` 0, `Min` 1, `Max` 2, `At` 3 |
| `ChartLegendPosition` | `Bottom` 1, `Top` 2, `Left` 3, `Right` 4, `TopRight` 5 | `Right` 0, `Bottom` 1, `TopRight` 2, `Left` 3, `Top` 4 |
| `BlanksAs` for a chart's `blanksAs` (was `ChartBlanksAs`) | `Gap` 1, `Zero` 2, `Span` 3 | `Zero` 0, `Gap` 1, `Span` 2 |
| `BlanksAs` for a sparkline group's `emptyCellsAs` (was `SparklineEmptyCells`) | `Gap` 0, `Zero` 1, `Span` 2 | `Zero` 0, `Gap` 1, `Span` 2 |
| `PivotSortOrder` | `Descending` 0, `Ascending` 1, `Manual` 2 | `Manual` 0, `Ascending` 1, `Descending` 2 |
| `ComparisonOperator` for a `cellIs` rule (was `CfOperator`) | `LessThan` 0, `LessThanOrEqual` 1, `Equal` 2, `NotEqual` 3, `GreaterThanOrEqual` 4, `GreaterThan` 5, `Between` 6, `NotBetween` 7 | `Between` 0, `NotBetween` 1, `Equal` 2, `NotEqual` 3, `LessThan` 4, `LessThanOrEqual` 5, `GreaterThan` 6, `GreaterThanOrEqual` 7 |
| `ComparisonOperator` for a validation (was `ValidationOperator`) | `GreaterThan` 4, `LessThan` 5, `GreaterThanOrEqual` 6, `LessThanOrEqual` 7 | `LessThan` 4, `LessThanOrEqual` 5, `GreaterThan` 6, `GreaterThanOrEqual` 7 |
| `ComparisonOperator` for an AutoFilter condition (was `FilterOperator`) | `Equal` 0, `LessThan` 1, `LessThanOrEqual` 2, `NotEqual` 3, `GreaterThanOrEqual` 4, `GreaterThan` 5 | `Equal` 2, `NotEqual` 3, `LessThan` 4, `LessThanOrEqual` 5, `GreaterThan` 6, `GreaterThanOrEqual` 7 |
| `DatePeriod` for a rule's `timePeriod` (was `CfTimePeriod`) | `ThisWeek` 4, `LastWeek` 5, `NextWeek` 6, `ThisMonth` 7, `LastMonth` 8, `NextMonth` 9 | `ThisMonth` 4, `LastMonth` 5, `NextMonth` 6, `ThisWeek` 7, `LastWeek` 8, `NextWeek` 9 |

`AnchorKind`, which moved the same way, is in the first table of this page. `SlicerSortOrder` keeps `Ascending` 0 and `Descending` 1. A custom AutoFilter condition always states its operator and takes only the six members that are not ranges; `Between` and `NotBetween` there are `InvalidArgument`. A custom column holds one or two `conditions`, `{ operator, value }`, instead of `customCount`, `operator1`, `value1`, `operator2` and `value2`.

A string that named a closed set is a number now, and a string passed to these fields is `TypeError`:

| Enum | Field | Before | Now |
| --- | --- | --- | --- |
| `TableTotalsRowFunction` | `TableColumn.totalsRowFunction`, `TableColumnTotalsInput.totalsRowFunction` | `'none'`, `'sum'`, `'min'`, `'max'`, `'average'`, `'count'`, `'countNums'`, `'stdDev'`, `'var'`, `'custom'` | `None` 0, `Sum` 1, `Min` 2, `Max` 3, `Average` 4, `Count` 5, `CountNumbers` 6, `StdDev` 7, `Var` 8, `Custom` 9 |
| `TableStyleElementType` | `TableStyleElement.type` | the OOXML text (`'wholeTable'`, `'headerRow'` and the rest) | `WholeTable` 0, `HeaderRow` 1, `TotalRow` 2 and so on in the order of the OOXML schema |
| `ChartTickLabelPosition` | `ChartAxis.tickLabelPosition` | `'nextTo'`, `'high'`, `'low'`, `'none'` | `NextTo` 0, `High` 1, `Low` 2, `None` 3 (absent is still `null`) |
| `ChartDomain` | `ChartData.domain` | `'category'`, `'xy'` | `Category` 0, `Xy` 1 |
| `WidthPlatform` | `WidthModel.platform` | `'win'`, `'mac'` | `Win` 0, `Mac` 1 |
| `IconSetName` | `CfIcon.iconSet` | the OOXML text (`'3Arrows'` and the rest) | the existing numbers 0 to 16, plus `ThreeStars`, `ThreeTriangles`, `FiveBoxes` and `NoIcons`, which only a custom icon level takes |

Other enum changes:

- `ChartAxis.position` is a `ChartAxisPosition` in place of `'b'`, `'t'`, `'l'` and `'r'`; `ChartLegendPosition` shares `Bottom`, `Top`, `Left` and `Right` with it.
- `PivotFilterType` is `PivotFilterKind`. Its relative-period members are spelled as `DatePeriod` and `DynamicFilterType` spell them (`Tomorrow` to `LastMonth`, `NextQuarter` to `YearToDate`, `Q1` to `Q4`, `M1` to `M12`; Python `TODAY`), and only the comparison kinds (`DateEqual`, `DateBetween`, `DateOlderThan` and the rest) keep the `Date` prefix.
- `ChartRole` gains `Title` and `AxisTitle`, and `unresolved.source` is a `ChartRole` in place of a string. `ChartPlotType.Extended` marks the chartex plots, and `extendedLayout` (`ChartExtendedLayout | null`) with `isExtended` replaces the former reading.
- `PageOrientation` has `Portrait` 0 and `Landscape` 1 (the former `Orientation` had `Default` 0, `Portrait` 1, `Landscape` 2; an absent `orientation` now prints portrait). `SheetViewMode` replaces the `view` attribute strings `''`, `pageBreakPreview` and `pageLayout`. `ExternalLinkKind`, `ChartBarDirection`, `CfDataBarDirection`, `CfDataBarAxisPosition`, `PhoneticType`, `PhoneticAlignment`, `PageOrder` (`Pagination.pageOrder`), `FunctionAvailability`, `ChartPointState` and `PaperSize` (Letter 1, Legal 5, A3 8, A4 9, A5 11, B4 12, B5 13, A6 70; `paperSize` stays a number so other codes round-trip) type values that were plain numbers or strings. The mask fields of pivot date grouping are `PivotDatePeriodMask` (an OR of `PivotDatePeriod` bits; Python `IntFlag`).
- An enum argument outside its set is `InvalidArgument`; `-1`, a non-integer and `NaN` are `RangeError`, and a string is `TypeError` (Python: `InvalidArgumentError` for an out-of-range number, `TypeError` for the others).
- Ten style tables are new (`BorderStyle`, `FillPattern`, `FontFamily`, `FontScheme`, `FontVerticalAlign`, `GradientType`, `HorizontalAlign`, `ReadingOrder`, `UnderlineStyle`, `VerticalAlign`; Python `IntEnum`s of the same names). The values are unchanged, so a caller passing the number keeps working.

### Result fields

A value that is not there reads `null` (Python `None`) instead of a sentinel. A comparison such as `field === -1` is silently false now.

| Before | Now |
| --- | --- |
| `-1` | `null`: `PivotField.axis`, `cacheFieldIndex`, `groupBaseIndex`, `PivotItem.cacheIndex`, `PivotDataField.showAsBaseField`, `showAsBaseItem`, `PivotCacheOptions.missingItemsLimit`, `DefinedName.scope`, `ValidationOutcome.ruleId` |
| `''` | `null`: `DefinedName.comment`, `Hyperlink.location`, `display` and `tooltip`, `PivotCell.numberFormat`, `PivotDataField.numberFormat`, `PivotField.customName` and `numberFormat`, the `PivotOptions` captions and alternative text, `PivotWorksheetSource.name`, the password, algorithm, hash and salt fields of `SheetProtection` and `WorkbookProtection`, `Slicer.style`, `TableStyleDefaults.tableStyleName` and `pivotStyleName` |
| A number or boolean next to a `has...` flag | A nullable field, and the flag is gone: `AutoFilterColumn.filterValue`, `dynamicValue`, `dynamicMaxValue`, `iconIndex`, `AutoFilterSortCondition.dxfIndex` and `iconIndex`, the `CellXf` alignment, wrap, locked and hidden fields, `ColumnLayout.widthChars`, `RowLayout.heightPt`, `SheetFormatDefaults.defaultColumnWidthChars` and `defaultRowHeightPt`, `PageSetup.orientation`, `ChartInput.legend`. `Table.hasStyleInfo` is removed |
| `PivotOptions.showEmptyCol`, `DataTable.colInput`, `Pagination.horizontalBreaks` | `showEmptyColumn`, `columnInput`, `rowBreaks` and `columnBreaks` as records; an AutoFilter top-10 pair is told apart as `topValue` and `filterValue` |
| `showDropDown` on a data validation | `showInCellDropdown` (Python `show_in_cell_dropdown`, C `fm_tristate_t show_in_cell_dropdown`), the opposite of the file's `showDropDown`. `visible` is the one field name on both a read record and its patch |
| A chart's `style` | One scale, 1 to 48; a file that carries only a `c14:style` of 100 + n reads as n |

### A1 addresses and block access

| Before | Now |
| --- | --- |
| `Sheet.get`, `Sheet.set`; cell arguments as `row, col` only; Python `row=` and `col=` keywords | Every method with a cell argument takes `(row, col)` or an A1 string (`ws.setValue('A1', 42)`; Python `ws.set_value("A1", 42)`), and every method with a rectangle argument takes `'A1:B2'` as well as a `CellRect`. A string with a sheet prefix, a range where one cell is expected, or text that is not an address is `InvalidArgument`. `Sheet.get` and `Sheet.set` are removed; Python `ws["A1"]` and `ws[row, col]` read and write native values, and coordinates are positional only |
| `setColumnWidth`, `insertRows`, `deleteRows` and the others with a first and last index | Also accept a span string such as `"B:D"` or `"2:5"` |
| The typed per-type writers of `PivotCache.addFieldSharedItem` and `setRecordValue` | One writer each, dispatched on the type of `value` |

### Behaviour under an unchanged name

| Before | Now |
| --- | --- |
| Formula text read back without `=` | A leading `=` where Excel shows one: `getFormulaR1C1`, `PivotCacheField.formula`, table totals-row formulas, calculated-item formulas, conditional-format and validation `formula1` and `formula2`, formula thresholds of colour scales, data bars and icon sets, array-formula text and `getLambdaText`; C reads carry it too. Ranges (chart titles and series, print areas) stay without it. Input accepts text with or without the `=` |
| A sparkline group read an absent `displayEmptyCellsAs` as gap | It reads as zero, the schema default, and leaves zero implicit on write; a file without the attribute draws blanks as zero, as Excel does |
| A missing chart, drawing object or pivot-cache id was `InvalidArgument` | `NotFound` on every function that takes one, `removeDrawing`, `Chart.getData` and `Chart.getPreview` included |
| A cell, row or column index outside the grid was accepted by the cell setters and by the phonetic, lambda-text, spill, hyperlink, comment, data-table, style and trace getters, `validateValue` and `Pivot.showDetails` | `InvalidArgument` on every function that takes one. Removing a page break outside the grid was `NotFound` |
| `setAutoFilter` typed with the read `AutoFilter` record; an omitted `top` on a top-10 column read as the bottom items | `setAutoFilter` takes an `AutoFilterInput` (required: `range`, each column's `columnOffset` and each sort condition's `range`); the record `getAutoFilter` returns is still accepted. An omitted `top` reads as `true` |
| A conditional-format rule with a used id was refused | It gets a fresh id. `addCfRule` takes a brace-wrapped GUID as `id`; text that is not a GUID is `InvalidArgument`, and an omitted, empty or used id is replaced by an upper-case one the engine generates |
| Names compared by ASCII case only, or exactly | Every named collection compares names by Unicode simple case folding, as sheet names did: defined names, tables, table styles, cell styles, protected ranges, pivots, slicers, people and GUID ids (accepted in either case, stored uppercase). `Budget` and `BUDGET` collide, `=ä` resolves a name `Ä`, and structured references and table column names fold the same way |
| `addSheet()` without a name (Python `add_sheet()`, C `NULL`) | It takes the profile's first sheet name without its trailing `1` and the smallest free number from 2, ignoring case: `Sheet2`, `Tabelle2`, `Feuil2` |
| A threaded comment without `id` or `created` | It gets a generated GUID and the pinned clock, else now; both are written to the file, and `addThreadedComment` returns the id |
| Drawing anchors and paint | The anchor merges per key; a kind left out of an add is the operation's default. A shape without paint of its own reads `null` for `fill` and `line`, and a patch that sets `null` removes it. A straight connector may have a zero width or height. `Slicer.update` and `Shape.update` accept the common keys (`description`, `hidden`, `anchor`, and `name` on a shape) and apply them first. A slicer's fallback shape carries the frame's id and name |
| A validation or sparkline group addressed by position | An id that stays valid across structural edits; ids are opaque strings and are assigned again when a workbook is loaded or a sheet is copied. A number still means a position (`IndexOutOfRange` past the end), and an unknown id is `NotFound`. `updateValidation` and `updateCfRule` accept the record a read returned, and a change of the rule's type is `InvalidArgument` |
| `convertColumnCharsToPt`, `convertColumnPtToChars` and `getColumnWidthPt` with `mode` before the other arguments | `mode` is the last argument; the old order throws `RangeError`, except that a `mode` of 0 or 1 in the first position can be misread |
| Python pivot options read an unset string as `""` | `None` |
| `updateHeaderFooter` cleared a text field for `""` only | `null` clears it too |
| Some patch methods ignored every unknown key, and `Pivot.updateField` refused `axis` | Every patch method takes the record its getter returns, ignoring the fields it cannot set, and throws `TypeError` for any other key; so does every setter that takes an input record (`setComment`, `addFont`, `setSelection`, `addChart` and the rest) |
| CLI `dump --view metadata` printed defined-name formulas without `=` | With a leading `=` |
| A drawing loaded from `.xlsb` (pictures and charts linked by one drawing record) was read-only and failed with `IoDrawingUnparseable` | It is editable like one from `.xlsx`: `addPicture`, `addChart` and the chart setters succeed, `copySheet` copies it, and row and column inserts move its anchors. A drawing the reader cannot lift stays read-only |
| Creating, resizing or renaming a table wrote workbooks Excel refused to open | `InvalidArgument` for what Excel refuses: a display name outside Excel's name syntax (`T1`, `R2D2`, `TRUE`, a leading digit, a space), a name a defined name of any scope already uses, and a range overlapping another table. Creating also refuses a range overlapping a PivotTable, a data table or a multi-cell array formula, or one that cuts through merged cells, and unmerges the merges it covers. Resizing refuses the same overlaps, any merged cell in the new range, a move of the first row, and a range with no data row under a header row. A new defined name outside that syntax or one a table uses is refused |
| A dynamic-array result whose spill range touches a table | `#SPILL!` (the anchor cell included), as in Excel; adding, resizing or removing a table, and row or column edits that move one, recalculate the spills it blocks or releases |
| `Chart.updatePoint` with no key removed the point's formatting | An empty patch changes nothing on every patch method, `Pivot.updateField`, `updateFieldItem` and `updateStyleOptions` included (an all-`KEEP` C patch is a no-op). A point whose override ends up with no fill, line or marker loses it |
| `PivotField.showDetail` | `true` only when every item and the field's default marker are expanded (`true` for a field without items); writing it expands or collapses all of them. `PivotDataField.aggregation` is optional on input and defaults to `PivotAggregation.Sum` |
| `Chart.setFilter` with an omitted list; `addChart` without `legend`; a literal series source | An omitted list hides nothing; an omitted `legend` places it at the bottom, as Excel inserts a chart, and `null` means no legend; a literal series source is written (it was rejected), a literal series name as `<c:tx><c:v>` |
| A sparkline `source` or `dateAxisRange` whose stored text does not parse | Reads `null`, and the stored text is kept on write |
| `getFunctionMetadata` without a localized entry | `localizedName` is present for every function and is the function's own `name` when there is no localized one |
| C: a pivot lookup by an unknown `cacheId` in `fm_sheet_add_pivot`, and an out-of-range pivot, field or item index in the update functions, were `FM_STATUS_INVALID_ARGUMENT` | `FM_STATUS_NOT_FOUND` for the cache id and `FM_STATUS_INDEX_OUT_OF_RANGE` (13) for the indices in `fm_sheet_update_pivot_field`, `fm_sheet_update_pivot_field_item` and `fm_sheet_update_pivot_style_options` |
| A JavaScript `Date` written to a General cell | The built-in short date (id 14, `m/d/yy` under en-US) at local midnight and the date and time (id 22) otherwise; a Python `date` takes 14, a `datetime` 22 and a `time` `h:mm:ss` (21) |
| `localizeFunctionName` with a name that has no localized form | `NotFound`; an unknown profile id stays `InvalidArgument`. A localSheetId outside the workbook is `SheetIndexOutOfRange`; a reference text that does not parse is `ParserInvalidReference`; a font size of zero or less is `InvalidArgument` in every binding |

### Keyword-only arguments (Python)

These parameters can no longer be passed by position.

| Method | Keyword-only parameters |
| --- | --- |
| `HyperlinkInput` (passed to `Sheet.set_hyperlink`) | `target`, `location`, `display`, `tooltip` |
| `Sheet.add_picture` | `name`, `description`, `anchor` |
| `Sheet.add_shape`, `Shape.update` | `anchor`, `preset_geometry` and the other shape fields |
| `Sheet.add_slicer`, `Slicer.update` | `anchor`, `row_height_pt` and the other slicer fields |
| `Chart.update_legend` | `position`, `overlay`, `hidden_entries` |
| `Pivot.update_grand_totals` | `rows`, `columns` |
| `Pivot.add_field_item` | `cache_index`, `visible` |
| `Sheet.update_threaded_comment` | `text`, `mentions`, `done` |
| `TableInput` (passed to `Sheet.add_table`) | `range`, `name`, `columns`, `style_name`, `header_row`, `totals_row` and the style toggles; `range` is a `SheetRect` and `columns` the column names |
| `Table.update` | `range`, `name`, `header_row`, `totals_row` |
| `Table.update_style_options` | `style_name` and the style toggles |
| `Workbook.update_table_style_defaults` | `table_style_name`, `pivot_style_name` |
| `Workbook.update_iterative` | `enabled`, `max_iterations`, `max_change` |
| `Workbook.get_theme_script_font` | `scheme`, `script` |

`Sheet.set_selection` takes a `SheetSelection`, and `get_border` returns and `add_border` takes a `Border` dataclass. `PrintTitles` keeps its name but holds `rows` and `columns` as `Span | None` in place of `has_rows`, `first_row`, `last_row`, `has_cols` and so on. `UNCHANGED` is a public name of the `formulon` package, and `__all__` lists public names only.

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
| `fg_argb`, `bg_argb`, `color_argb`, `CfColor`, `fill_rgb`, `line_rgb` | `fg`, `bg`, `color` as `Color` or `"#RRGGBB"` text; a shape's `fill` and `line` hold their colour |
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
| Tuple results (`PivotGrandTotals`, `SheetPrintTitles`, `SheetSelection`, `TableStyleDefaults`, `IterativeSettings`, `StyleBatchIndices`, and the tuples `get_display_text`, `format_value`, `evaluate_auto_filter`, `evaluate_table_auto_filter`, `get_cells_in_range` and `get_invalid_cells` returned) | Frozen dataclasses, as are `Cell`, `Table` and `DefinedName`. `get_display_text` and `format_value` return a `DisplayText`, `evaluate_auto_filter` and `evaluate_table_auto_filter` an `AutoFilterEval`, and `get_cells_in_range` and `get_invalid_cells` a `CellsInRange`. `get_comment_visible` returns `Optional[bool]`. `formulon/__init__.pyi` is removed; the package carries inline annotations and `py.typed` |
| `FormulonError` for an index past the end, a missing key, a bad argument or a closed workbook | `IndexOutOfRangeError` (also an `IndexError`), `NotFoundError` (also a `KeyError`), `InvalidArgumentError` and `AlreadyExistsError` (both also a `ValueError`) and `WorkbookClosedError`. Code that catches `FormulonError` keeps working; match on the class, not the message |
| `Workbook.is_valid`, `Workbook.save_as(...)`, `formulon.to_native(value)` for an Excel error value | `Workbook.closed`, `Workbook.save(format=...)`, and `to_native` returns an `ExcelError` for it |
| `Workbook.add_batch`, `rename_table`, `set_table_style_info`, `has_cell_phonetic_properties`; `save_with_diagnostics` | Removed (`PhoneticProperties.present` replaces the last); `save_with_diagnostics(dest)`. An explicit `save` `format` that contradicts a `.xlsx` or `.xlsb` extension raises `InvalidArgumentError` |
| Parameter names that differed from the declarations (`set_pinned_now(t)` and the rest) | `set_pinned_now(time)`, `get_person(id)` and `remove_person(id)`, `add_dxf(input)`, `set_dxf(dxf_index, input)`, `set_auto_filter(filter)`, `set_cell_phonetic(row, col, phonetic)`, `get_threaded_comment(id)`, `update_threaded_comment(id, ...)`, `remove_threaded_comment(id)`, `set_row_break(row, input)`, `set_column_break(col, input)`, `add_picture(bytes, input=None)`, `restore_drawing(bytes, ...)`, `add_shape(spec)`, `add_slicer(table, column, spec)`, `add_sparkline_group(spec)`, `add_protected_range(input)`, `Chart.set_point(plot, series_id, point_index, point)`, `Chart.add_series(plot, input)`. The calculated-item methods of `PivotCache` take `calculated_item_index`. Only a call that passes the argument by keyword breaks |
| `Slicer.update(name=...)`; `Sheet.update_cell_format(range, source=...)` | `Slicer.update` takes no `name`, because a slicer's name is fixed by its cache. `ws.update_cell_format("B1", **vars(ws.get_cell_format("A1")))` copies a format |
| `Sheet.set_row_break(row, ...)`, `Sheet.set_column_break(col, ...)` | Take a `PageBreakInput` (`first`, `last`, `manual`) or a read break |
| `Chart.get_preview(ChartPreviewOverridesInput(...))` | `Chart.get_preview(...)` with keyword-only arguments; `ChartPreviewOverridesInput` is removed |

### C and the command line

| Before | Now |
| --- | --- |
| Input and output records had no size field | Every record starts with `uint32_t struct_size`; set it with `FM_STRUCT_INIT(T)` in C or `fm_struct_init<T>()` in C++ |
| `fm_cf_color_t` and the `*_argb` fields of the chart and shape records | `fm_color_t`; a shape's paint is the `fill` and `line` records of `fm_shape_spec_t` |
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
| `fm_chart_spec_t.title` as a `const char*` | `int32_t has_title` and an `fm_chart_title_t title`, the shape `fm_sheet_set_chart_title` takes: `has_title == 0` is Excel's automatic title and a title of kind `NONE` is no title. A chart title of `''` is `InvalidArgument` in every binding; recompile |
| `fm_defined_name_input_t`; `fm_workbook_set_defined_name` took it | Removed. `fm_workbook_set_defined_name(wb, const fm_defined_name_t*)`, and `fm_workbook_get_defined_name(wb, name, local_sheet_id, out_present, out)` reports whether the name exists |
| `fm_sheet_add_table` and `fm_sheet_add_pivot` with separate scalar arguments, and `fm_workbook_parse_reference` with option arguments | One struct each: `fm_table_spec_t`, `fm_pivot_spec_t` and `fm_parse_reference_spec_t`. A table is added with its style toggles in one call |
| `fm_pagination_is_row_break_manual` and `fm_pagination_is_column_break_manual` | Removed. `fm_pagination_get_row_break_at(p, i, fm_row_break_t*)` and `fm_pagination_get_column_break_at(p, i, fm_column_break_t*)` fill a record that carries `manual` |
| The twelve per-property pivot field and item setters, among them `fm_sheet_set_pivot_field_sort` | Removed. `fm_sheet_update_pivot_field` with `fm_pivot_field_patch_t` (`sort_order`, `sort_by_field`, `show_detail` and the others, each with an `_op` of keep, clear or set) and `fm_sheet_update_pivot_field_item` with `fm_pivot_item_patch_t`. `fm_pivot_style_options_patch_t` takes the same form, and `fm_pivot_field_info_t` gains `show_detail` |
| `fm_sheet_set_pivot_field_date_group` with the grouping passed as separate arguments | `fm_sheet_set_pivot_field_date_group` takes `fm_pivot_date_group_spec_t` |
| `fm_filter_column_t` with `custom_count`, `operator1`, `value1`, `operator2` and `value2` | A list of `fm_filter_condition_t` (`operator`, `value`), one or two for a custom column |
| `fm_chart_insert_kind_t`, and the kind argument of `fm_sheet_set_chart_type` and `fm_chart_insert_t` | Removed. `fm_chart_spec_t.type` and `.bar_direction`; `fm_sheet_set_chart_type(wb, sheet, object_id, plot, type, bar_direction, grouping)`. A zero `bar_direction` is a column and is accepted for any type; `BAR` with a type other than bar is `FM_STATUS_INVALID_ARGUMENT` |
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
| `FM_ANCHOR_KIND_*`, `FM_ANCHOR_EDIT_AS_*` | `_DEFAULT` is 0 and the other members are 1 to 3 |
| A `-1` or `0xFFFFFFFF` meaning "none" in a record field: pivot `axis`, `cache_field_index`, `group_base_index`, `cache_index`, `show_as_base_field` and `show_as_base_item`, `fm_function_metadata_info_t.max_arity`, `fm_filter_column_t.dxf_index`, `fm_pivot_cache_options_t.missing_items_limit` | `has_<field>` with a `uint32_t` field, or `FM_PIVOT_AXIS_ABSENT` and `FM_CHART_EXTENDED_LAYOUT_ABSENT` for the two enum fields. The CF colour flags (`has_bar_border` and the `has_data_bar_*` colour flags) are removed: an absent colour is `FM_COLOR_KIND_NONE` |
| `<field>_engaged` fields (`fm_page_setup_t`, `fm_page_margins_t`, `fm_print_options_t`, `fm_cf_rule_t` and the others) | `has_<field>` |
| `-1` for the workbook scope of a defined name; `SIZE_MAX` for no excluded data field; the show-as base `Previous` and `Next` numbers | `FM_DEFINED_NAME_SCOPE_WORKBOOK`, `FM_PIVOT_DATA_FIELD_NONE`, `FM_PIVOT_SHOW_AS_BASE_PREVIOUS` and `FM_PIVOT_SHOW_AS_BASE_NEXT` |
| An empty chart title `text` or `formula` read as `""` | `NULL` for the field the title kind does not use |
| `FM_STATUS_SHEET_INDEX_OUT_OF_RANGE` (5050), `FM_STATUS_INVALID_SHEET_NAME` (5051), `FM_STATUS_SHEET_COUNT_LIMIT_EXCEEDED` (5053), `FM_STATUS_INDEX_OUT_OF_RANGE` (5054); `FM_STATUS_FN_OVERFLOW`, `FM_STATUS_SEC_RESOURCE_LIMIT` | (10), (11), (12) and (13); `FM_STATUS_FUNCTION_OVERFLOW` and `FM_STATUS_SECURITY_RESOURCE_LIMIT`. 5050 to 5054 are retired and never reused |
| `FM_STATUS_THREADED_COMMENT_INVALID` (9006) | Retired, never reassigned; the cases it covered return `FM_STATUS_INVALID_ARGUMENT` |
| `int32_t`, `uint32_t` and `size_t` in records | Enum fields are `int32_t`, series `c:idx` and xf indices `uint32_t`, positional indices `size_t`; `fm_drawing_placement_spec_t` begins with `struct_size` |
| A function that acts on a sheet without `sheet_index`; a count getter that returned the count; non-`const` handles in getters; the workbook-level paginate function | Every sheet function takes `size_t sheet_index`. Count getters return `fm_status_t` and write the count through `size_t* out_count`; getters take `const` handles; enum parameters and fields cross the ABI as `int32_t`; `fm_sheet_paginate` replaces the workbook-level paginate function. A NULL handle is `FM_STATUS_BINDING_NULL_POINTER` |
| An out-of-range sheet index returned `FM_STATUS_INVALID_ARGUMENT` | `FM_STATUS_SHEET_INDEX_OUT_OF_RANGE` (10). Every sheet-taking function checks the handle, then NULL pointers, then the sheet index, then the remaining arguments. An index past the end of any other collection (a `dxf_index` or `style_xf_index` past the end of its table included) is `FM_STATUS_INDEX_OUT_OF_RANGE`, removing a record by a natural key that does not exist is `FM_STATUS_NOT_FOUND`, and a successful call leaves `fm_get_last_error_message` empty. The message text no longer names C functions and is for display, not comparison |
| A NULL pointer or string inside a record where a value is required (the AutoFilter arrays, threaded-comment text and mentions, validation, sparkline items and collation fields) returned `FM_STATUS_BINDING_NULL_POINTER` | `FM_STATUS_INVALID_ARGUMENT`. Only a NULL top-level pointer argument (handle, record pointer, out parameter) is `FM_STATUS_BINDING_NULL_POINTER`. The message of an argument error leads with the C parameter or field (`max_iterations must be in 1..32767`), without a function name |
| A `max_iterations` outside 1 to 32767 was clamped | 1 to 32767 when set; 0 or a larger value is `FM_STATUS_INVALID_ARGUMENT` and is no longer stored as 32767 (`updateIterative`, `update_iterative`) |
| `split_x` and `split_y` in `fm_sheet_view_info_t` and `fm_sheet_view_patch_t` | `split_x_twips` and `split_y_twips` (with the `_op` companions on the patch). Sizes and layout are unchanged |
| The save-as function (`format`, `&bytes`, `&len`) | `fm_workbook_save(wb, FM_WORKBOOK_FORMAT_XLSX, &bytes, &len)`; `fm_workbook_save` takes the `int32_t format` that the removed function took |
| The scalar sheet-level formula evaluation function | Removed. Use `fm_sheet_evaluate_formula_array` and take the top-left cell of a result, as the bindings' `evaluateFormula` does |
| Record-taking add and set functions (`fm_sheet_set_hyperlink`, `fm_sheet_add_merge`, `fm_sheet_add_validation`, `fm_sheet_add_cf_rule`, `fm_workbook_add_font`, `fm_workbook_add_cell_xf` and the others) taking the record by value | `const T*`. A NULL record is `FM_STATUS_BINDING_NULL_POINTER` |
| `fm_sheet_set_row_height`, `fm_sheet_set_row_auto_height`, `fm_sheet_set_row_hidden`, `fm_sheet_set_row_outline`, `fm_sheet_set_row_collapsed` and `fm_sheet_reset_row_height` with a single row | An inclusive `(sheet_index, first, last, ...)` span like the column functions; `last < first` is `FM_STATUS_INVALID_ARGUMENT` |
| Separate range records for merges, print areas, conditional formats and viewports; A1 text for conditional-format, validation, protected-range and print-area ranges | One `fm_cell_rect_t` with inclusive 0-based corners. Inverted or out-of-grid corners are rejected instead of normalised. Those ranges take `fm_cell_rect_t` arrays, and table, chart and reference records carry `range` or a `SheetRect` |
| A natural-key lookup (defined name, table style, cell style, hyperlink, person, threaded comment, shape, slicer, drawing object, passthrough part, theme script font) that answered `NOT_FOUND`; adds that allocated an index without reporting it | `out_present = 0` for a missing key (`null` in JavaScript, `None` in Python). Adds that allocate an index (`fm_workbook_add_sheet`, `fm_sheet_add_validation`, `fm_workbook_add_cell_style_xf` and the others) take a trailing `size_t* out_index` |
| The per-cell array-result getter of the workbook; a slicer addressed by position | An owned `fm_value_array_t`; a slicer addressed by the object id `fm_sheet_add_slicer` returned |
| `fm_workbook_get_sheet_index` and the version number | `fm_workbook_get_sheet_index` finds a sheet by name; `fm_get_version_number` returns the version as one number, and `FM_CHECK_VERSION()` compares the header's with the library's |
| The pivot date-grouping record and the `date_*` members of `fm_pivot_field_info_t`; `fm_sheet_set_pivot_field_date_group` with a granularity and year arguments | A mask of `FM_PIVOT_PERIOD_*` bits, a calendar, an interval in days and start and end serials (NaN for automatic), in `fm_pivot_date_group_spec_t`. `fm_pivot_field_info_t` reports `date_periods`, `date_calendar`, `group_base_index`, `insert_blank_row` and `fill_down_labels`. The old "year and month" grouping is not Excel's months period, so it has no replacement. `fm_pivot_item_info_t` gains `caption` and `show_detail` at its end |
| `fm_pivot_filter_t` with a lower bound only; a short `fm_pivot_filter_kind_t` | `value_high_text` at its end, the upper bound of a label Between or Not Between filter; the kind covers every OOXML pivot filter type (label, value, top and bottom count, percent and sum, date comparison, relative period, quarter and month) with the existing numbers unchanged. `fm_pivot_field_info_t` gains `show_all` |
| The chart-display setter with separate `blanks_as` and `plot_vis_only` arguments | `fm_sheet_update_chart_display` takes an `fm_chart_display_patch_t` (keep, clear or set per field). Port a call by clearing a field whose old value was `ABSENT` and setting the others; `ABSENT` as a set value is `FM_STATUS_INVALID_ARGUMENT`. `fm_chart_info_t` gains `na_as_blank`, `fm_chart_preview_overrides_spec_t` gains `na_as_blank_op` and `na_as_blank`, and `fm_spill_info_t` gains `blocked`, each at its end |
| Enum constants without their type name; `plot_vis_only`; `fm_pivot_report_layout_t` as the layout handle; `col` for a concept; byte counts under other names; a picture added with another call | Every enum constant starts with its type name (`FM_PIVOT_FILTER_KIND_*`, `FM_PIVOT_FILTER_OPERAND_KIND_*`, `FM_SLICER_CROSS_FILTER_*`); `plot_visible_only`; the pivot layout handle is `fm_pivot_report_t` with `fm_pivot_report_*` functions; `col` only for coordinates and `column` for every concept; byte counts are `out_byte_count`; `fm_sheet_add_picture` with `fm_drawing_placement_spec_t` |
| An optional boolean in an input record as `int32_t` | `fm_tristate_t` in `_spec_t` inputs: `FM_TRISTATE_DEFAULT` (0) is Excel's default, `FM_TRISTATE_FALSE` 1, `FM_TRISTATE_TRUE` 2. Read records and `_patch_t` booleans stay `int32_t` 0 or 1. Data validation booleans and the two select flags of sheet protection use it |
| Per-feature enum typedefs and strings for closed sets; the icon-set typedef and its `FM_ICON_SET_*` constants | `fm_comparison_operator_t`, `fm_date_period_t`, `fm_blanks_as_t`, `fm_phonetic_type_t`, `fm_phonetic_alignment_t`, `fm_page_order_t`, `fm_effective_style_source_t`, `fm_theme_source_t`, `fm_table_totals_row_function_t`, `fm_table_style_element_type_t`, `fm_chart_tick_label_position_t` (absent is `FM_CHART_TICK_LABEL_POSITION_ABSENT`, -1), `fm_width_platform_t` and `fm_icon_set_name_t` (`FM_ICON_SET_NAME_*`); each field is an `int32_t` holding the typedef. The CF rule, operator, time-period and value-object fields, the validation type and operator and the icon set have typed enums too |
| A table function addressed through the workbook | Every C table function is `fm_sheet_*table*`; `fm_workbook_find_table` stays as the one workbook-wide lookup by name. `fm_table_style_options_t`, `fm_sheet_get_table_style_options`, `fm_sheet_update_table_style_options` and `fm_sheet_update_pivot_style_options` carry the style |
| `major` boolean of the theme script font | `int32_t scheme` (`FontScheme`); `FontScheme.None` and any other value are `FM_STATUS_INVALID_ARGUMENT` |
| A pointer returned by a function with no stated lifetime | Every function that returns a pointer states how long it stays valid: static (the process), transient (until the next `fm_*` call on the same thread or on the same handle) or owned (until the named destroy function). Code that kept a transient pointer across calls was already wrong |

### Command line

| Before | Now |
| --- | --- |
| Plain output escaped more or fewer characters; `paginate` printed print-area ranges in another notation | Plain output escapes only newline, carriage return, tab and backslash, so a value pastes back as written. `paginate` prints print-area ranges in A1 notation |
| `eval` with no formula; a failed open reported `1` | `eval` with no formula exits 64. Exit status: `0` success, `1` the engine refused the request (an empty or corrupt workbook included), `64` usage error, `66` an input file that is missing, unreadable or a directory, `73` an output file that cannot be created, `74` an I/O error while reading or writing a stream (a closed pipe on stdout included) |
| `eval --json` printed a bare value object for one cell and a bare array of arrays otherwise | `{"format":1,"rows":[[{"kind":...,"value":...}]]}` for every result, a single cell included. Every `--json` output that writes to stdout (`eval`, `dump`, `paginate`, `profiles`) is an object with `"format": 1`, and `profiles --json` lists the profile ids as JSON (the usage text no longer lists them) |
| `dump` text only; `--view` without a recalculation rule | `dump --json` prints the selected view: `{"format":1,"sheets":[{"name":...,"cells":[{"ref","kind","value","formula"?}]}]}` for every formula or non-blank cell, and `"format"` is the schema version. `--view formulas` reports cached values and `--view values` recalculates first. `--json` combines with `--view sheets` and `--view metadata` |
| `dump --view metadata` sections and JSON keys `defined_names` and `passthrough_parts` | `definedNames`, `tables` and `passthroughParts` |
| `paginate` keys `sheet=`, `pages=<count>`, `print_area`, `horizontal_breaks`, `vertical_breaks`; `--sheet` printed an index | `name`, `pageCount`, `printArea`, `rowBreaks`, `columnBreaks` and `pages`, one per line in plain output and the same keys in `--json`: `{"format":1,"sheets":[{"name":...,"pageCount":N,"printArea":[...],"rowBreaks":[...],"columnBreaks":[...],"pages":[{"range":...}]}]}`. A `--sheet` run prints the sheet name |
| A file named `-` and positional arguments after options | An input named `-` reads the workbook from standard input and `-o -` writes the result to standard output; both are refused with status 64 on a terminal, and a file really named `-` is written `./-`. Options take `--opt value` and `--opt=value`, `--opt=` is an empty value, a flag that takes no value rejects `=value` with status 64, and everything after `--` is positional |

## What was added

- `Sheet.insertCells(range, shift)` and `deleteCells(range, shift)` (Python `insert_cells`, `delete_cells`; C `fm_sheet_insert_cells`, `fm_sheet_delete_cells`) move the cells of a band with a `CellShift`: `Down` or `Right` insert, `Up` or `Left` delete. A whole-row or whole-column range behaves as `insertRows` or `insertColumns`. A shift that does not fit the call, or that cuts into a table, legacy array block, data table or PivotTable, is `InvalidArgument` or `PreconditionFailed` and leaves the workbook unchanged.
- `getValues(range)` returns a dense grid with `Blank` for empty cells, and `setValues(a1, values)` writes one. `hasDirtyCells()` (Python `has_dirty_cells()`) reports edits made since the last full `recalc`.
- A table, pivot, conditional-format rule, validation or protected range is addressed by position or by key (`removeTable('Sales')`, `removePivot('Pivot1')`).
- `Pivot.getPageFieldOrder()` and `setPageFieldOrder(indices)` (Python `get_page_field_order`, `set_page_field_order`; C `fm_sheet_get_pivot_page_field_order`, `fm_sheet_set_pivot_page_field_order`) read and write the page-axis order; the Values level is `InvalidArgument` there.
- `FormulonOptions.wasm` takes the module bytes or a `WebAssembly.Module`, for Workers and other hosts that cannot locate `formulon.wasm`.
- `convertCivilToSerial` and `convertSerialToCivil` (Python `convert_civil_to_serial` and `convert_serial_to_civil`) convert between a calendar date and time and an Excel serial, for either date system.
- Every drawing has `update(patch)` for its name, description, hidden flag and anchor; `Picture`, `Chart` and `Shape` have `setZOrder` and `snapshot`, and `Slicer` has `setZOrder`.
- `wb.sheetCount`, `wb.hasSheet(ref)`, `formulon.listProfileIds()`, `wb.listThemeScriptFonts(scheme)`, `ws.getVisibility()` / `setVisibility()`, `ws.updateValidation()` / `updateCfRule()`, `pivot.getField()` / `getDataField()` / `getFilter()`, `cache.getRecordValue()`, `ooxml.setFill()` / `setBorder()` / `setCellXf()` / `setDxf()` and, in C, `fm_sheet_set_value`.
- `getCellRectPt` and `getWidthModel` take an optional `mode` that defaults to `GeometryMode.Display`.
- `getTypedValue`, `getDate`, `getUsedRange`, `iterRows`, `getTabColor`, `setTabColor`, `enumName` and the `ExcelError` class in JavaScript, and the Python equivalents; a `Workbook` iterates its sheets, and `getMemoryUsage` is on the WebAssembly package as on the native one.
- `eval -` reads a formula from standard input, `eval --in FILE` evaluates against a workbook, `dump --range A1:B2` limits the dump, and `--local` accepts localized formula text.
- A WASM `Workbook` you forget to dispose may now be released at garbage collection, as the native package already does. See [API conventions](/guides/api-conventions#lifetime).
