---
description: Create and configure Excel PivotTables from a pivot cache, read the projected layout with pivot.getLayout(), and read a pivot definition back.
---

# PivotTables

A PivotTable has two separate parts: a **pivot cache** holding the source fields and records, and a **pivot table** that places and aggregates those fields on a worksheet. Create the cache first, give it a worksheet source, then create and configure the pivot table.

Formulon projects the configured cache into worksheet cells: the report is written at the pivot's anchor when the pivot is created or edited, and `pivot.getLayout()` reads the same projection as a list of cells. A change to the cache or its records marks the pivot as pending (`pivot.isProjectionPending()`), and `pivot.project()` writes the report again. `ws.addPivot(input)` returns a `Pivot` handle, and `ws.pivot(ref)` or `ws.listPivots()` return the same handle for an existing one: `ref` is the pivot's index (its position in `ws.listPivots()`), its name, or a `Pivot`, so `ws.pivot('SalesSummary').getLayout()` works. The first pivot with that name wins, and an unknown name throws `StatusCode.NotFound`. A handle follows its pivot when pivots are added or removed and survives an edit that fails; once the pivot is removed with `ws.removePivot(ref)`, every member but `sheet` throws `StatusCode.NotFound`. The cache is a `PivotCache` handle in the same way: `wb.addPivotCache()` returns it, `wb.pivotCache(id)` and `wb.listPivotCaches()` look it up. Formulon does not rebuild a pivot cache from a worksheet or run external connections. Populate a newly authored cache explicitly, and keep its declared worksheet source aligned with the source data.

Pivot item grouping, labels, and order use the workbook's active Excel profile. Mac profiles use their measured locale collation; Windows profiles use the Windows word sort measured on Windows Excel 365 ja-JP. The profile is runtime state and is not saved in the workbook. See [Text collation](/compatibility/text-collation).

Caption filters (`LabelContains`, `LabelBeginsWith`, and authored begins / ends / contains predicates with their negations) use SEARCH-style wildcard matching under the active profile's compare collation. Case, width, and kana fold one character at a time; `*` matches a run, `?` matches one character, and `~` escapes the next wildcard. A loaded pivot matches the stored wildcard pattern when it refreshes, and API label filters use the same rule.

## Create a simple summary

This example creates a `Region` / `Product` / `Sales` cache and configures a row hierarchy with a sum anchored at `E1`. The worksheet source and cache records contain the same header and data rows, so an Excel refresh has a consistent source. The engine writes the projected report into the sheet from the anchor, so `E1` reads `Row Labels`; `pivot.getLayout()` returns the same cells with their kind and depth for host rendering. `PivotAxis.Row` is `0`, `PivotAxis.Value` is `2`, and `PivotAggregation.Sum` is `0` when a host uses the C ABI directly.

::: code-group

```ts [JavaScript]
import createFormulon, { PivotAggregation, PivotAxis } from '@libraz/formulon'

const formulon = await createFormulon()
using wb = formulon.Workbook.createDefault()
const ws = wb.sheet(0)

ws.setValues('A1', [
  ['Region', 'Product', 'Sales'],
  ['East', 'Widget', 10],
  ['West', 'Gadget', 30],
])

const cache = wb.addPivotCache()
cache.setWorksheetSource({ range: 'A1:C3', sheet: 'Sheet1' })
for (const name of ['Region', 'Product', 'Sales']) cache.addField(name)
for (const [region, product, sales] of [['East', 'Widget', 10], ['West', 'Gadget', 30]]) {
  const record = cache.addRecord()
  cache.setRecordValue(record, 0, region)
  cache.setRecordValue(record, 1, product)
  cache.setRecordValue(record, 2, sales)
}

const pivot = ws.addPivot({ name: 'SalesSummary', cacheId: cache.cacheId, anchor: 'E1' })
const regionField = pivot.addField({ fieldIndex: 'Region', axis: PivotAxis.Row })
const productField = pivot.addField({ fieldIndex: 'Product', axis: PivotAxis.Row })
const salesField = pivot.addField({ fieldIndex: 'Sales', axis: PivotAxis.Value })
pivot.setRowFieldOrder([regionField, productField])
pivot.addDataField({
  name: 'Sum of Sales', fieldIndex: salesField, aggregation: PivotAggregation.Sum,
  numberFormat: '#,##0.00',
})

const layout = pivot.getLayout()
const labels = layout.cells.map((cell) => cell.value).filter(Boolean)
if (!labels.includes('East') || !labels.includes('West')) throw new Error('Pivot row labels are missing')
console.log(labels, ws.getValue('E1')) // E1 holds the projected header
```

```python [Python]
from formulon import (
    PivotAggregation, PivotAxis, PivotDataFieldInput, PivotFieldInput, PivotInput,
    PivotWorksheetSourceInput, Workbook,
)

with Workbook.create_default() as wb:
    ws = wb[0]
    ws.set_values('A1', [
        ['Region', 'Product', 'Sales'],
        ['East', 'Widget', 10],
        ['West', 'Gadget', 30],
    ])

    cache = wb.add_pivot_cache()
    cache.set_worksheet_source(PivotWorksheetSourceInput(range='A1:C3', sheet='Sheet1'))
    for name in ('Region', 'Product', 'Sales'):
        cache.add_field(name)
    for region, product, sales in [('East', 'Widget', 10), ('West', 'Gadget', 30)]:
        record = cache.add_record()
        cache.set_record_value(record, 0, region)
        cache.set_record_value(record, 1, product)
        cache.set_record_value(record, 2, sales)

    pivot = ws.add_pivot(PivotInput(name='SalesSummary', cache_id=cache.cache_id, anchor='E1'))
    region_field = pivot.add_field(PivotFieldInput(field_index='Region', axis=PivotAxis.ROW))
    product_field = pivot.add_field(PivotFieldInput(field_index='Product', axis=PivotAxis.ROW))
    sales_field = pivot.add_field(PivotFieldInput(field_index='Sales', axis=PivotAxis.VALUE))
    pivot.set_row_field_order([region_field, product_field])
    pivot.add_data_field(PivotDataFieldInput(
        name='Sum of Sales', field_index=sales_field, aggregation=PivotAggregation.SUM,
        number_format='#,##0.00',
    ))

    layout = pivot.get_layout()
    labels = [cell.value for cell in layout.cells if cell.value]
    if 'East' not in labels or 'West' not in labels:
        raise RuntimeError('Pivot row labels are missing')
    print(labels, ws['E1'])
```

:::

The pivot `anchor` is the top-left cell of the report: an A1 cell such as `'E1'`, or a zero-based `{ row: 0, col: 4 }` (Python `CellAddress`). A cache value is written with one call per cell, `cache.setRecordValue` (Python `set_record_value`), which picks the typed writer from the type of `value` (`number`, `string`, `boolean`, `null`, `Date` or an `ErrorValue`). A `Date` is stored as a date and a number as a number; Python takes `date` and `datetime` the same way. `cache.addFieldSharedItem(field, value)` works the same way for shared items. A layout cell's `value` is a native value, and a date label reads as its serial: `numberFormat` tells it is a date. `listFieldSharedItems()` entries carry `isDate` (Python `is_date`), and the `value` of a date item is its serial. The cache source is required before saving a newly authored pivot. A cache without it would produce a package Excel offers to repair, so `save()` fails instead. The anchor locates the projected report, which the engine writes into `E1` and the cells around it. Saving keeps the PivotTable definition and cache for Excel to render and refresh.

The focused snippets below are continuations. Insert them after the setup of the full example above, while its workbook is still open, or repeat the setup in a new live workbook.

### Address a cache item by index

Use `pivot.addFieldItem(field, { cacheIndex })` / `add_field_item(field, cache_index=...)` when a manual filter must bind to a cache shared-item index. This is the form that can express the blank member: an empty label passed to `pivot.addFieldItem()` is text matching and cannot identify the blank item. The index is the same zero-based space as the OOXML pivot item `x` attribute. An index that does not resolve yet is accepted and filters nothing, so populate the cache before evaluating the pivot when the item must match records.

::: code-group

```ts [JavaScript]
pivot.addFieldItem(/*fieldIndex*/ 0, { cacheIndex: 2 }, { visible: false })
```

```python [Python]
pivot.add_field_item(0, cache_index=2, visible=False)  # field_index=0
```

:::

## Try it

Pivot a small sales table below. The source rows sit in a read-only `formulon-cell` grid and the same rows are loaded into a pivot cache; choosing a row field, an optional column field and an aggregation rebuilds the pivot and renders the layout cells the engine returns. The result is drawn by the page, not written into the sheet.

<PivotDemo />

## Inspect the projected result

`pivot.getLayout()` / `get_layout()` returns the projected `range` (`null` when there is none) and `cells`; each cell has `row`, `col`, `value` (a tagged `Value`), `kind` (`PivotCellKind`), `depth`, `fieldName`, and `numberFormat`. It evaluates the pivot and writes nothing. The engine writes the report into the worksheet cells when the pivot is created or edited; after a cache or record change `pivot.isProjectionPending()` is `true` and the sheet cells are stale until `pivot.project()` runs. Saving preserves the PivotTable definition and cache for Excel to render and refresh.

The layout snippet follows the same live-workbook rule: run it while the workbook is open, or repeat the setup in a new workbook.

::: code-group

```ts [JavaScript]
const layout = pivot.getLayout()
for (const cell of layout.cells) console.log(cell.row, cell.col, cell.value)
```

```python [Python]
layout = pivot.get_layout()
for cell in layout.cells:
    print(cell.row, cell.col, cell.value)
```

:::

## Configure an existing pivot

Each structural setting is its own call on the `Pivot` handle; properties of a field or an item are changed with one patch call, `updateField` and `updateFieldItem`, in which an omitted key keeps its value and `null` clears a key that has a cleared form (`customName`, `numberFormat` and `sortByField` on a field, `caption` on an item). The whole patch is checked first and applied atomically, so a rejected key changes nothing, and an empty patch changes nothing. Fields and items are addressed by the index the add call returned; a field argument also takes the source name of the cache field (`'Region'`, matched case-insensitively), and so does the `fieldIndex` of `addField`, `addDataField` and a filter. Python uses the snake_case name unless the table shows otherwise.

| Task | JavaScript (`pivot`) |
| --- | --- |
| Compact, tabular, or outline form | `setReportLayout`, `getReportLayout` (Python: `set_report_layout`) |
| Grand totals, name, anchor | `updateGrandTotals`, `rename`, `setAnchor` |
| Field placement and order | `setFieldAxis`, `setRowFieldOrder`, `setColumnFieldOrder`, `setPageFieldOrder` |
| Sort and expansion | `updateField(field, { sortOrder, sortByField, showDetail })` |
| Subtotals | `setFieldSubtotalFunctions`, `updateField(field, { subtotalTop })` |
| Field properties | `updateField(field, { customName, numberFormat, defaultSubtotal, insertBlankRow, fillDownLabels, showAll, subtotalTop, sortOrder, sortByField, showDetail })` (Python: `update_field(field, custom_name=…)`) |
| Show or hide items | `addFieldItem`, `updateFieldItem(field, item, { visible, showDetail, caption })`, `clearFieldItems` |
| Value fields | `addDataField`, `setDataField`, `clearDataFields` |
| Label and value filters | `addFilter`, `listFilters`, `removeFilter`, `clearFilters` |
| Date grouping | `setFieldDateGroup` (`null` removes the grouping) |

### Read a definition back

A pivot's definition can be read back whether it was built in the session or loaded from a file. Each getter is a method of the `Pivot` handle; Python uses snake_case.

| Read | JavaScript | Python |
| --- | --- | --- |
| Pivots on a sheet | `ws.listPivots()` (handles) | `ws.list_pivots()` |
| Name, cache | `pivot.name`, `pivot.getCache()` | `pivot.name`, `pivot.get_cache()` |
| The definition as a record | `pivot.getProperties()` (`PivotProperties`: `name`, `cacheId`, `reportLayout`, `grandTotals`, `styleOptions`) | `pivot.get_properties()` |
| Grand totals | `getGrandTotals` (`rows`, `columns`) | `get_grand_totals` |
| Table style | `getStyleOptions` | `get_style_options` |
| Axis order | `getRowFieldOrder`, `getColumnFieldOrder`, `getPageFieldOrder` | `get_row_field_order`, `get_column_field_order`, `get_page_field_order` |
| Fields and items | `listFields`, `getField`, `listFieldItems`, `getFieldItem` | `list_fields`, `get_field`, `list_field_items`, `get_field_item` |
| Data fields | `listDataFields`, `getDataField` | `list_data_fields`, `get_data_field` |
| Filters | `listFilters`, `getFilter` | `list_filters`, `get_filter` |
| A cache cell | `cache.getRecordValue(recordIndex, fieldIndex)` | `cache.get_record_value` |

`getPageFieldOrder()` and `setPageFieldOrder(indices)` (Python `get_page_field_order`, `set_page_field_order`) read and write the page-axis fields the way the row and column orders do. The Values level is `InvalidArgument` there, and a saved file lists the page fields in this order.

`pivot.listFields()` reports each field's `axis` (`null` when it sits on none), sort, number format, date grouping and subtotals. `defaultSubtotal` / `default_subtotal` says whether the automatic subtotal shows and is `false` whenever custom functions are set; `subtotalFns` / `subtotal_fns` lists those functions in ascending `PivotAggregation` order. `pivot.listDataFields()` returns the same members as `PivotDataFieldInput`, with `showAsBaseField` / `showAsBaseItem` `null` when unset.

`pivot.updateStyleOptions(patch)` / `update_style_options()` set the table style name and the row-header, column-header, row-stripe, column-stripe and last-column toggles; an omitted key keeps its value. A new pivot takes the `pivotStyle` of the workbook's table-style defaults (`PivotStyleLight16` unless set) with row headers, column headers and the last column on. `getStyleOptions()` returns `null` (`None`) when the definition has no style element.

A data field added or replaced with no name is named from the profile's pivot wording, such as `Sum of Sales` under an English profile and `合計 / Sales` under `ja_JP`.

`pivot.updateField(fieldIndex, { sortOrder, sortByField })` (Python `update_field(field_index, sort_order=..., sort_by_field=...)`; C `fm_sheet_update_pivot_field`) takes a `PivotSortOrder`: `Manual` (`0`, Excel's default), `Ascending` (`1`), or `Descending` (`2`) — `PivotSortOrder.MANUAL` / `ASCENDING` / `DESCENDING` in Python and `FM_PIVOT_SORT_ORDER_MANUAL` / `_ASCENDING` / `_DESCENDING` in C; any other value is rejected. `Manual` keeps the field's items in the order they were added with `addFieldItem()` and takes no `sortByField`; a `Manual` order with a `sortByField` is `StatusCode.InvalidArgument`, and the order is saved as `sortType="manual"`. For the other orders a `null` or empty `sortByField` sorts by label. `showDetail` expands or collapses every item of the field; a read reports it as `true` only when every item and the default marker are expanded. An item added by label binds to the cache's shared item of that label, so its saved `<item x>` matches the cache.

`addField()` and `setFieldAxis()` keep the row and column field orders in step with the field's axis, so a field added on the row or column axis appears without a separate order call. A pivot's fields are positional over its cache's fields, so the index `addField()` returns is the cache field's position, and adding the same source name again updates that field. `setRowFieldOrder()` / `setColumnFieldOrder()` set the axis's whole membership: fields left out of the list leave the axis, and a duplicate index is rejected. `clearFields()` empties both orders and removes the fields.

`subtotalTop` defaults to `true` in the Python, Node, and WASM bindings, as in Excel: a group's subtotal sits on its own heading row. With `false`, compact and outline layouts head the group with a label-only row and close it with an `"<item> Total"` row in the locale's wording. A field with custom subtotal functions labels each subtotal row with the function name in the UI locale's wording (for example `East Max`) in Excel's fixed function order, and two or more functions place the subtotals below the group whatever `subtotalTop` says.

`PivotDataFieldInput.showAs` / `show_as` also supports `PercentOf`, `PercentOfRunningTotal`, `RankAscending`, and `RankDescending`. Set `showAsBaseField` / `show_as_base_field` and `showAsBaseItem` / `show_as_base_item` for modes that need a base item; `showAsBaseItem` is an item index or `PivotShowAsBase.Previous` / `PivotShowAsBase.Next` (Python `PivotShowAsBase.PREVIOUS` / `NEXT`), and both fields read `null` (Python `None`) when no base is set. Percent of Grand Total and Index divide by the whole-table aggregate when the grand totals are hidden. Loaded x14 `pivotShowAs` values and `subtotalHiddenItems` are preserved on save.

::: warning Filter authoring and round-tripping
A filter added with `pivot.addFilter()` affects `pivot.getLayout()` and `GETPIVOTDATA`, is written by `save()`, and is listed by `pivot.listFilters()` after a reload. A filter states its operand as `value`, a number for a value filter and a string for a label filter (a mismatch is rejected with `StatusCode.InvalidArgument`); the range types (`ValueBetween`, `LabelBetween`, `DateBetween` and their `Not` forms) take the upper bound in `valueHigh`, and no other type may set it. `listFilters()` returns `null` for an operand the filter does not have. Loaded `<filters>` blocks are preserved on save, including `valueEqual`, `valueNotEqual`, `valueGreaterThan`, `valueGreaterThanOrEqual`, `valueLessThan`, `valueLessThanOrEqual`, `valueBetween`, and `valueNotBetween`.
:::

### Group dates by an explicit day interval

`pivot.setFieldDateGroup(fieldIndex, { periods, calendar, intervalDays, start, end })` (Python `set_field_date_group(field_index, PivotDateGroupInput(...))`) groups a date field the way Excel's Group command does. `periods` is a mask of `PivotDatePeriod` bits (`Seconds`, `Minutes`, `Hours`, `Days`, `Months`, `Quarters`, `Years`), and each period becomes a group field appended to the pivot cache, finest first. `PivotDatePeriod.Days` with `intervalDays` above 1 is Excel's interval-based grouping; there is no separate week granularity, so use `intervalDays: 7` / `interval_days=7` for a seven-day bucket. The snippets below assume a separate pivot whose cache includes an `OrderDate` field; `dateField` is the index returned when that field is added. `calendar` defaults to `PivotCalendar.Gregorian` and `intervalDays` to `1`. A `start` or `end` that is left out lets the engine use the field's data minimum as Start and the data maximum plus one day as End; an explicit one is a `CivilTime` or a `Date` (Python `date` or `datetime`), read through its local fields. Labels use the bucket's date range; values below or above an explicit window are labelled `<start` or `>end`. A zero interval, an interval above 1 combined with any period but `Days`, a Start after End, an empty or unknown mask, or a field that holds anything but dates is rejected with `StatusCode.InvalidArgument`. `pivot.setFieldDateGroup(fieldIndex, null)` (Python `set_field_date_group(field_index, None)`) removes the grouping, and does nothing for a field that is not grouped.

The date field index is the integer returned by `pivot.addField()`:

::: code-group

```ts [JavaScript]
pivot.setFieldDateGroup(dateField, {
  periods: PivotDatePeriod.Days,
  calendar: PivotCalendar.Gregorian,
  intervalDays: 7,
})
```

```python [Python]
pivot.set_field_date_group(
    date_field,
    PivotDateGroupInput(periods=PivotDatePeriod.DAYS, calendar=PivotCalendar.GREGORIAN, interval_days=7),
)
```

:::

A pivot field or data-field number format is a format code such as `#,##0.00` or `0.0%`; pass the code itself. A built-in format is its code too. A string that is not a valid format code is rejected.

## Calculated fields and items

A calculated field is a cache field whose value is a formula over the other cache fields. `cache.addCalculatedField(name, formula)` (Python `add_calculated_field`) appends it as the last cache field and returns its index; the formula is in English canonical form, names cache fields only, and quotes a name with spaces as `'Net Amt'`. The new field is placed on a pivot like any other, by its name. `cache.setCalculatedFieldFormula(fieldIndex, formula)` replaces the formula, and `cache.removeCalculatedField(fieldIndex)` removes the field together with its data fields in every pivot.

A calculated item is a formula over items of one field. `cache.addCalculatedItem(fieldIndex, name, formula)` adds it to cache field `fieldIndex` and returns its position in solve order; the formula names items the field already holds as shared items, as `East`, `'North East'`, `Region[East]`, `Region[2]` or `Region[-1]`. `cache.listCalculatedItems()` lists the items in solve order (`fieldIndex`, `name`, `formula` with its leading `=`, `scoped`), `cache.setCalculatedItemFormula(index, formula)` and `cache.removeCalculatedItem(index)` change one, and `cache.moveCalculatedItem(index, newIndex)` reorders them. Python spells these `list_calculated_items`, `set_calculated_item_formula`, `remove_calculated_item` and `move_calculated_item`.

::: code-group

```ts [JavaScript]
cache.addCalculatedField('Bonus', 'Sales*0.1')
const bonusField = pivot.addField({ fieldIndex: 'Bonus', axis: PivotAxis.Value })
pivot.addDataField({ name: 'Sum of Bonus', fieldIndex: bonusField, aggregation: PivotAggregation.Sum })

cache.addFieldSharedItem(0, 'East')
cache.addFieldSharedItem(0, 'West')
cache.addCalculatedItem(0, 'Total', 'East+West')
console.log(cache.listCalculatedItems()[0].formula) // =Region[East]+Region[West]
```

```python [Python]
cache.add_calculated_field('Bonus', 'Sales*0.1')
bonus_field = pivot.add_field(PivotFieldInput(field_index='Bonus', axis=PivotAxis.VALUE))
pivot.add_data_field(PivotDataFieldInput(
    name='Sum of Bonus', field_index=bonus_field, aggregation=PivotAggregation.SUM,
))

cache.add_field_shared_item(0, 'East')
cache.add_field_shared_item(0, 'West')
cache.add_calculated_item(0, 'Total', 'East+West')
print(cache.list_calculated_items()[0].formula)  # =Region[East]+Region[West]
```

:::

The cache keeps the rest of its state behind the same handle. `cache.getRecordCount()` and `cache.clearRecords()` (Python `get_record_count`, `clear_records`) count and drop the records. `cache.listFieldSharedItems(fieldIndex)` and `cache.clearFieldSharedItems(fieldIndex)` read and drop one field's shared items. `cache.getWorksheetSource()` returns the source set with `setWorksheetSource`, or `null` (Python `None`) when the cache has none. `cache.getOptions()` / `cache.updateOptions(patch)` read and write `saveData`, `refreshOnLoad` and `missingItemsLimit` (`0` keeps no missing items, up to `1048576`; automatic is `null` in JavaScript and `-1` in Python); an omitted member keeps its value, and Python passes them as keyword arguments (`cache.update_options(refresh_on_load=True)`). `wb.removePivotCache(cache)` (Python `remove_pivot_cache`) removes a cache; it fails while a pivot still references it.

A pivot has its own options as well: `pivot.getOptions()` / `pivot.updateOptions(patch)` (Python `get_options` / `update_options`) cover the PivotTable Options, `pivot.updateField(fieldIndex, { showDetail })` expands or collapses a whole field, and `pivot.getDataFieldDefaultName(fieldIndex, aggregation)` returns the name a new data field would get. `pivot.showDetails('F2')` (or `showDetails(row, col)`; Python `show_details`) writes the records behind a data cell onto a new sheet inserted before the pivot's sheet and returns that sheet.

## Field names, grid bounds, and recalculation

Field names must resolve to one distinct pivot field. If a name is shared by distinct fields, filter authoring rejects the ambiguous name without mutating the existing filter; value filters also reject an unknown field name at authoring. `GETPIVOTDATA` returns `#REF!` when a field name is ambiguous.

Pivot anchors and their rendered spans must fit within the worksheet grid, so a new out-of-grid anchor is rejected. If a row or column insertion pushes an entire PivotTable off the grid, the engine removes that pivot. A `GETPIVOTDATA` formula that reads the removed pivot then returns `#REF!` after recalculation.

Pivot authoring edits — including cache-record, field, layout, filter, data-field, add, and remove operations — dirty formula cells that depend on pivot results and invalidate derived layout. `GETPIVOTDATA` observes the edited result at the next calculation, which is the next read in Auto calc mode or a `recalc()`. Recreating a removed pivot at its anchor wakes a dependent formula so it can recover on the next calculation.

## Boundaries

- A new cache is not automatically populated from its declared worksheet range. Add its fields and records explicitly.
- The source range is metadata required for a valid saved workbook; it does not schedule a cache refresh.
- External connections and PivotCache recalculation are outside Formulon's local calculation model.
- Existing PivotTables can be read, updated, projected, and preserved. XLSB `pivotCacheDefinition`, `pivotCacheRecords`, and pivot-table parts are evaluated when their record encoding is supported; an unmeasured encoding is skipped rather than guessed. Keep source-workbook compatibility checks in place when files contain features outside the documented model.

## Read next

- [Workbook operations](/workbook/operations) — the broader workbook editing surface.
- [File formats](/workbook/file-formats) — PivotTable and PivotCache preservation boundaries.
- [Compatibility non-goals](/compatibility/non-goals) — external connections and local-engine scope.
