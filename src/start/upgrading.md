---
description: How Formulon versions behave before 1.0, and the steps and renamed members for moving JavaScript and Python code to the 0.19 release.
---

# Upgrading

## Version policy

Formulon is before 1.0. A minor release (0.18 to 0.19) may change the API incompatibly. A patch release (0.19.0 to 0.19.1) does not. Every breaking change is listed under BREAKING in the [CHANGELOG](https://github.com/libraz/formulon/blob/main/CHANGELOG.md), together with a migration table of former and current names. Install an exact version and read the CHANGELOG entries between your version and the new one before you move.

## Moving to 0.19

The 0.19 release carries two sets of breaking changes. The first is the new naming, the `Sheet` handle classes and calls that throw instead of returning a status; the CHANGELOG describes it under Name migration and Sheet handles. The second makes patches, partial updates and argument shapes consistent across JavaScript and Python, and this page covers it. The rules behind it are on [API conventions](/start/api-rules). No alias remains for a removed form.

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

### Python

| Before | Now |
| --- | --- |
| `shape.update(...)` and `slicer.update(...)` used `None` for "unchanged" | The arguments default to `formulon.UNCHANGED`. `None` clears `Slicer.update(style=None)`, means unchanged for `fill_kind` and `line_kind`, and is a `TypeError` elsewhere |
| Anchor keys without the key that triggers them applied nothing | `TypeError` |
| `picture.set_anchor(row=2, col=0)`, `add_picture(..., row=0, col=0)`, `add_chart(..., row=14, col=0)` | A `DrawingAnchor`: `picture.set_anchor(DrawingAnchor(row=2, col=0))`, `add_picture(data, anchor=DrawingAnchor(row=0, col=0))` |
| `ThemeColorsInput`, `ThemeScriptFontInput`, `PhoneticPropertiesInput` and `ChartPreviewOverridesInput` dataclasses | Keyword arguments: `set_theme_colors(colors=...)`, `set_theme_script_font(major=..., script=..., typeface=...)`, `set_cell_phonetic_properties(row, col, font_id=..., type=..., alignment=...)`, `chart.get_preview(source=..., ...)` |
| `set_selection(SheetSelection(...))` | `set_selection(active_row=..., active_col=..., ranges=...)` |
| `cache.set_worksheet_source(PivotWorksheetSource(...))` | `cache.set_worksheet_source(ref=..., sheet=..., name=...)`; `set_worksheet_source(None)` clears it |
| `set_field_date_group(field, periods, calendar, ...)` with positional arguments | The arguments after `field_index` are keyword-only |
| `update_sparkline_group(...)` and `update_protected_range(...)` | Keyword-only partial updates that default to `UNCHANGED`. `ranges=()` is `InvalidArgument`, and `ranges=UNCHANGED` keeps the stored ranges |
| Rectangle arguments passed by keyword under varying names | They are named `range` (`get_values(range)`, `add_merge(range)`, `set_cell_format(range, ...)`, and so on) or after the JavaScript field, as in `add_data_table(rect, ...)`. Only calls that pass the argument by keyword break |
| `TableProperties.header_row_count`, `totals_row_count` | `header_row`, `totals_row` (booleans) |
| `ChartDataSource.kind` as `"none"`, `"ref"` or `"literal"` | The `ChartSourceKind` `IntEnum` |
| `ProtectedRange` string fields (`password`, `algorithm_name`, `hash_value`, `salt_value`, `security_descriptor`) were `None` when absent | They are `""`, as in JavaScript |
| `formulon.LIB` | Removed from the package namespace. Use the package functions |

## What was added

- `FormulonOptions.wasm` takes the module bytes or a `WebAssembly.Module`, for Workers and other hosts that cannot locate `formulon.wasm`.
- `convertCivilToSerial` and `convertSerialToCivil` (Python `convert_civil_to_serial` and `convert_serial_to_civil`) convert between a calendar date and time and an Excel serial, for either date system.
- `Shape` has `rename`, `setZOrder` and `snapshot`, and `Slicer` has `setZOrder`.
- `getCellRectPt` and `getWidthModel` take an optional `mode` that defaults to `GeometryMode.Display`.
- A WASM `Workbook` you forget to dispose may now be released at garbage collection, as the native package already does. See [API conventions](/start/api-rules#lifetime).
