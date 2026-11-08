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
| An unknown key in a patch was ignored | An unknown key throws `TypeError` at any depth |
| `null` for a key that cannot be cleared (`Shape.update` ignored it) | `TypeError`. `null` is accepted only for clearable keys, and for `fillKind` and `lineKind` it means unchanged |
| `Shape.update` or `Slicer.update` with anchor keys but no `anchorKind` (or `fromRow`) applied nothing | `TypeError` |
| `slicer.update({ name })` was `InvalidArgument` | The `name` key, and the other keys of a read-back record that cannot change, are ignored |
| `ChartDataSource.kind` was a string | A `ChartSourceKind` number: `None` 0, `Ref` 1, `Literal` 2 |
| `pivot.addFieldSharedItem(field, cacheIndex, false)` | `pivot.addFieldSharedItem(field, cacheIndex, { visible: false })` |
| `cache.setWorksheetSource({ present: true, ref, sheet })` and `{ present: false }` | `cache.setWorksheetSource({ ref, sheet })` and `cache.setWorksheetSource(null)` |
| `pivot.setAnchor(rect)` | The parameter is named `range`; the type is unchanged |

```js
import createFormulon from '@libraz/formulon'

const formulon = await createFormulon()
const wb = formulon.Workbook.createDefault()
try {
  const cache = wb.addPivotCache()
  cache.setWorksheetSource({ ref: 'A1:C10', sheet: 'Sheet1' })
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

### Python

| Before | Now |
| --- | --- |
| `shape.update(...)` and `slicer.update(...)` used `None` for "unchanged" | The arguments default to `formulon.UNCHANGED`. `None` clears `Slicer.update(style=None)`, means unchanged for `fill_kind` and `line_kind`, and is a `TypeError` elsewhere |
| Anchor keys without the key that triggers them applied nothing | `TypeError` |
| `picture.set_anchor(row=2, col=0)`, `add_picture(..., row=0, col=0)`, `add_chart(..., row=14, col=0)` | A `DrawingAnchor`: `picture.set_anchor(DrawingAnchor(row=2, col=0))`, `add_picture(data, anchor=DrawingAnchor(row=0, col=0))` |
| `ThemeColorsInput`, `ThemeScriptFontInput`, `PhoneticPropertiesInput` and `ChartPreviewOverridesInput` dataclasses | Keyword arguments: `set_theme_colors(colors=...)`, `set_theme_script_font(scheme=..., script=..., typeface=...)`, `set_cell_phonetic_properties(row, col, font_id=..., type=..., alignment=...)`, `chart.get_preview(source=..., ...)` |
| `set_selection(SheetSelection(...))` | `set_selection(active_row=..., active_col=..., ranges=...)` |
| `cache.set_worksheet_source(PivotWorksheetSource(...))` | `cache.set_worksheet_source(ref=..., sheet=..., name=...)`; `set_worksheet_source(None)` clears it |
| `set_field_date_group(field, periods, calendar, ...)` with positional arguments | The arguments after `field_index` are keyword-only |
| `update_sparkline_group(...)` and `update_protected_range(...)` | Keyword-only partial updates that default to `UNCHANGED`. `ranges=()` is `InvalidArgument`, and `ranges=UNCHANGED` keeps the stored ranges |
| Rectangle arguments passed by keyword under varying names | They are named `range` (`get_values(range)`, `add_merge(range)`, `set_cell_format(range, ...)`, and so on) or after the JavaScript field, as in `add_data_table(rect, ...)`. Only calls that pass the argument by keyword break |
| `TableProperties.header_row_count`, `totals_row_count` | `header_row`, `totals_row` (booleans) |
| `ChartDataSource.kind` as `"none"`, `"ref"` or `"literal"` | The `ChartSourceKind` `IntEnum` |
| `ProtectedRange` string fields (`password`, `algorithm_name`, `hash_value`, `salt_value`, `security_descriptor`) were `None` when absent | They are `""`, as in JavaScript |
| `formulon.LIB` | Removed from the package namespace. Use the package functions |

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
| `Workbook.load` accepted `Uint8Array` | It also accepts `ArrayBuffer` and typed-array views |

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
| An unparsable formula raised an invalid-argument error, or evaluated to `#NAME?` | `FormulaSyntaxError` (a `FormulonError` and an `InvalidArgumentError`) with `parse_error_code`, `start`, `end`, `line`, `column` |
| `parse_reference` returned `None` for bad text | It raises `FormulaSyntaxError` |
| Font, fill, border, DXF, XF and passthrough methods on `Workbook`; XML-fragment and XF-index methods on `Sheet` | The same names on `wb.ooxml` and `ws.ooxml` |
| `fg_argb`, `bg_argb`, `color_argb`, `CfColor`, `fill_rgb`, `line_rgb` | `fg`, `bg`, `color` as `Color` or `"#RRGGBB"` text; shapes use `fill_color` and `line_color` |
| `Cell`, `ExcelProfileId`, `get_excel_profile_id`, `set_excel_profile_id` | `RangeCell`, `ProfileId`, `get_profile_id`, `set_profile_id` |
| `wb.save("out.dat")` wrote XLSX | `save` picks the format from `.xlsx` or `.xlsb` and refuses any other extension unless `format=` is given |
| Python 3.9 | Python 3.10 or later |
| Corrupt or unsupported package errors shared one class | `InvalidFileError` covers a package that cannot be opened as a workbook |

### C and the command line

| Before | Now |
| --- | --- |
| Input and output records had no size field | Every record starts with `uint32_t struct_size`; set it with `FM_STRUCT_INIT(T)` in C or `fm_struct_init<T>()` in C++ |
| `fm_cf_color_t` and the `*_argb` fields of the chart and shape records | `fm_color_spec_t`; shape fields are `fill_color` and `line_color` |
| `fm_workbook_get_excel_profile_id`, `fm_workbook_set_excel_profile_id` | `fm_workbook_get_profile_id`, `fm_workbook_set_profile_id` |
| `fm_compare_text(a, b, profile_id, strength, out)` | `fm_compare_text(a, b, strength, profile_id, out)`; `fm_get_collation_classes` changes the same way |
| Formula entry failed with a generic invalid-argument status | A parser status (1000 to 1014); `fm_get_last_parse_error` returns the position |
| Statuses 7005 to 7007 | Removed; they are internal to the command line |
| `formulon --version` printed the number alone | It prints `formulon <version>` |
| `formulon eval` with a syntax error printed `#NAME?` | Exit status 65, with the position on standard error |
| `recalc -o out.dat` wrote XLSX | `.xlsx` or `.xlsb`, otherwise `--format xlsx\|xlsb` (exit 64) |

## What was added

- `FormulonOptions.wasm` takes the module bytes or a `WebAssembly.Module`, for Workers and other hosts that cannot locate `formulon.wasm`.
- `convertCivilToSerial` and `convertSerialToCivil` (Python `convert_civil_to_serial` and `convert_serial_to_civil`) convert between a calendar date and time and an Excel serial, for either date system.
- `Shape` has `rename`, `setZOrder` and `snapshot`, and `Slicer` has `setZOrder`.
- `getCellRectPt` and `getWidthModel` take an optional `mode` that defaults to `GeometryMode.Display`.
- `getTypedValue`, `getDate`, `getUsedRange`, `iterRows`, `getTabColor`, `setTabColor`, `enumName` and the `ExcelError` class in JavaScript, and the Python equivalents; a `Workbook` iterates its sheets, and `getMemoryUsage` is on the WebAssembly package as on the native one.
- `eval -` reads a formula from standard input, `eval --in FILE` evaluates against a workbook, `dump --range A1:B2` limits the dump, and `--local` accepts localized formula text.
- A WASM `Workbook` you forget to dispose may now be released at garbage collection, as the native package already does. See [API conventions](/guides/api-conventions#lifetime).
