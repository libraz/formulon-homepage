---
description: Create and configure Excel PivotTables from a pivot cache, read the projected layout with getPivotLayout(), and read a pivot definition back.
---

# PivotTables

A PivotTable has two separate parts: a **pivot cache** holding the source fields and records, and a **pivot table** that places and aggregates those fields on a worksheet. Create the cache first, give it a worksheet source, then create and configure the pivot table.

Formulon projects the configured cache into worksheet cells: the report is written at the pivot's anchor when the pivot is created or edited, and `ws.getPivotLayout(pivot)` reads the same projection as a list of cells. A change to the cache or its records marks the pivot as pending (`ws.isPivotProjectionPending(pivot)`), and `ws.projectPivot(pivot)` writes the report again. Every method that takes a `pivot` accepts the pivot's index (its position in `ws.listPivots()`) or its name, so `ws.getPivotLayout('SalesSummary')` works; the first pivot with that name wins, and an unknown name throws `StatusCode.NotFound`. Formulon does not rebuild a pivot cache from a worksheet or run external connections. Populate a newly authored cache explicitly, and keep its declared worksheet source aligned with the source data.

Pivot item grouping, labels, and order use the workbook's active Excel compatibility profile. Mac profiles use their measured locale collation; Windows profiles use the Windows word sort measured on Windows Excel 365 ja-JP. The profile is runtime state and is not saved in the workbook. See [Text collation](/compatibility/text-collation).

Caption filters (`LabelContains`, `LabelBeginsWith`, and authored begins / ends / contains predicates with their negations) use SEARCH-style wildcard matching under the active profile's compare collation. Case, width, and kana fold one character at a time; `*` matches a run, `?` matches one character, and `~` escapes the next wildcard. A loaded pivot matches the stored wildcard pattern when it refreshes, and API label filters use the same rule.

## Create a simple summary

This example creates a `Region` / `Product` / `Sales` cache and configures a row hierarchy with a sum anchored at `E1`. The worksheet source and cache records contain the same header and data rows, so an Excel refresh has a consistent source. The engine writes the projected report into the sheet from the anchor, so `E1` reads `Row Labels`; `getPivotLayout()` returns the same cells with their kind and depth for host rendering. `PivotAxis.Row` is `0`, `PivotAxis.Value` is `2`, and `PivotAggregation.Sum` is `0` when a host uses the C ABI directly.

::: code-group

```ts [JavaScript]
import createFormulon, { PivotAggregation, PivotAxis } from '@libraz/formulon'

const formulon = await createFormulon()
using wb = formulon.Workbook.createDefault()
const ws = wb.sheet(0)

const cacheId = wb.addPivotCache()
wb.setPivotCacheWorksheetSource(cacheId, { present: true, ref: 'A1:C3', sheet: 'Sheet1' })
ws.setValues('A1', [
  ['Region', 'Product', 'Sales'],
  ['East', 'Widget', 10],
  ['West', 'Gadget', 30],
])
wb.addPivotCacheField(cacheId, 'Region')
wb.addPivotCacheField(cacheId, 'Product')
wb.addPivotCacheField(cacheId, 'Sales')

const rows = [
  ['East', 'Widget', 10], ['West', 'Gadget', 30],
]
for (const [region, product, sales] of rows) {
  const record = wb.addPivotCacheRecord(cacheId)
  wb.setPivotCacheRecordValue(cacheId, record, 0, region)
  wb.setPivotCacheRecordValue(cacheId, record, 1, product)
  wb.setPivotCacheRecordValue(cacheId, record, 2, sales)
}

const pivot = ws.addPivot({ name: 'SalesSummary', cacheId, anchorRow: 0, anchorCol: 4 })
const regionField = ws.addPivotField(pivot, { sourceName: 'Region', axis: PivotAxis.Row })
const productField = ws.addPivotField(pivot, { sourceName: 'Product', axis: PivotAxis.Row })
const salesField = ws.addPivotField(pivot, { sourceName: 'Sales', axis: PivotAxis.Value })
ws.setPivotRowFieldOrder(pivot, [regionField, productField])
const fmt = wb.addNumFmt('#,##0.00')
ws.addPivotDataField(pivot, {
  name: 'Sum of Sales', fieldIndex: salesField, aggregation: PivotAggregation.Sum,
  numberFormat: String(fmt),
})
ws.updatePivotField(pivot, salesField, { numberFormat: String(fmt) })

const layout = ws.getPivotLayout(pivot)
const labels = layout.cells.map((cell) => cell.value.text).filter(Boolean)
if (!labels.includes('East') || !labels.includes('West')) throw new Error('Pivot row labels are missing')
console.log(labels, ws.getValue('E1').text) // E1 holds the projected header
```

```python [Python]
from formulon import (
    PivotAggregation, PivotAxis, PivotDataFieldInput, PivotFieldInput,
    PivotWorksheetSource, Workbook,
)

with Workbook.create_default() as wb:
    ws = wb[0]
    cache_id = wb.add_pivot_cache()
    wb.set_pivot_cache_worksheet_source(cache_id, PivotWorksheetSource(ref='A1:C3', sheet='Sheet1'))
    ws.set_values('A1', [
        ['Region', 'Product', 'Sales'],
        ['East', 'Widget', 10],
        ['West', 'Gadget', 30],
    ])
    wb.add_pivot_cache_field(cache_id, 'Region')
    wb.add_pivot_cache_field(cache_id, 'Product')
    wb.add_pivot_cache_field(cache_id, 'Sales')

    for region, product, sales in [('East', 'Widget', 10), ('West', 'Gadget', 30)]:
        record = wb.add_pivot_cache_record(cache_id)
        wb.set_pivot_cache_record_value(cache_id, record, 0, region)
        wb.set_pivot_cache_record_value(cache_id, record, 1, product)
        wb.set_pivot_cache_record_value(cache_id, record, 2, sales)

    pivot = ws.add_pivot(name='SalesSummary', cache_id=cache_id, anchor_row=0, anchor_col=4)
    region_field = ws.add_pivot_field(pivot, PivotFieldInput(source_name='Region', axis=PivotAxis.ROW))
    product_field = ws.add_pivot_field(pivot, PivotFieldInput(source_name='Product', axis=PivotAxis.ROW))
    sales_field = ws.add_pivot_field(pivot, PivotFieldInput(source_name='Sales', axis=PivotAxis.VALUE))
    ws.set_pivot_row_field_order(pivot, [region_field, product_field])
    fmt_id = wb.add_num_fmt('#,##0.00')
    ws.add_pivot_data_field(pivot, PivotDataFieldInput(
        name='Sum of Sales', field_index=sales_field, aggregation=PivotAggregation.SUM,
        number_format=str(fmt_id),
    ))
    ws.update_pivot_field(pivot, sales_field, number_format=str(fmt_id))

    layout = ws.get_pivot_layout(pivot)
    labels = [cell.value.text for cell in layout.cells if cell.value.text]
    if 'East' not in labels or 'West' not in labels:
        raise RuntimeError('Pivot row labels are missing')
    print(labels, ws.get_value('E1').text)
```

:::

All workbook coordinates are zero-based, so the pivot anchor `anchorRow: 0, anchorCol: 4` is `E1`. A cache value is written with one call per cell, `setPivotCacheRecordValue` (Python `set_pivot_cache_record_value`), which picks the typed writer from the type of `value` (`number`, `string`, `boolean`, `null`, or an `ErrorValue`); `{ date: true }` marks a number as a date serial and is a `TypeError` for any other type. `addPivotCacheFieldSharedItem(cacheId, field, value, { date })` works the same way for shared items. The cache source is required before saving a newly authored pivot. A cache without it would produce a package Excel offers to repair, so `save()` fails instead. The anchor locates the projected report, which the engine writes into `E1` and the cells around it. Saving keeps the PivotTable definition and cache for Excel to render and refresh.

The focused snippets below are continuations. Insert them after the setup of the full example above, while its workbook is still open, or repeat the setup in a new live workbook.

### Address a cache item by index

Use `ws.addPivotFieldSharedItem()` / `add_pivot_field_shared_item()` when a manual filter must bind to a cache shared-item index. This is the form that can express the blank member: an empty label passed to `ws.addPivotFieldItem()` is text matching and cannot identify the blank item. The index is the same zero-based space as the OOXML pivot item `x` attribute. An index that does not resolve yet is accepted and filters nothing, so populate the cache before evaluating the pivot when the item must match records.

::: code-group

```ts [JavaScript]
ws.addPivotFieldSharedItem(pivot, /*fieldIndex*/ 0, /*cacheIndex*/ 2, false)
```

```python [Python]
ws.add_pivot_field_shared_item(pivot, 0, 2, visible=False)  # field_index=0, cache_index=2
```

:::

## Try it

Pivot a small sales table below. The source rows sit in a read-only `formulon-cell` grid and the same rows are loaded into a pivot cache; choosing a row field, an optional column field and an aggregation rebuilds the pivot and renders the layout cells the engine returns. The result is drawn by the page, not written into the sheet.

<PivotDemo />

## Inspect the projected result

`ws.getPivotLayout(pivot)` / `get_pivot_layout()` returns the projected `rect` (`null` when there is none) and `cells`; each cell has `row`, `col`, `value`, `kind` (`PivotCellKind`), `depth`, `fieldName`, and `numberFormat`. It evaluates the pivot and writes nothing. The engine writes the report into the worksheet cells when the pivot is created or edited; after a cache or record change `ws.isPivotProjectionPending(pivot)` is `true` and the sheet cells are stale until `ws.projectPivot(pivot)` runs. Saving preserves the PivotTable definition and cache for Excel to render and refresh.

The layout snippet follows the same live-workbook rule: run it while the workbook is open, or repeat the setup in a new workbook.

::: code-group

```ts [JavaScript]
const layout = ws.getPivotLayout(pivot)
for (const cell of layout.cells) console.log(cell.row, cell.col, cell.value)
```

```python [Python]
layout = ws.get_pivot_layout(pivot)
for cell in layout.cells:
    print(cell.row, cell.col, cell.value)
```

:::

## Configure an existing pivot

Each structural setting is its own call on the `Sheet` handle that hosts the pivot, taking `(pivot, …)`; `pivot` is an index or a name. Properties of a field or an item are changed with one patch call, `updatePivotField` and `updatePivotItem`, in which an omitted key keeps its value and `null` clears a nullable one. Python uses the snake_case name unless the table shows otherwise.

| Task | JavaScript (`ws`) |
| --- | --- |
| Compact, tabular, or outline form | `setPivotReportLayout`, `getPivotReportLayout` (Python: `set_pivot_report_layout`) |
| Grand totals, name, anchor | `setPivotGrandTotals`, `setPivotName`, `setPivotAnchor` |
| Field placement and order | `setPivotFieldAxis`, `setPivotRowFieldOrder`, `setPivotColumnFieldOrder` |
| Sort | `setPivotFieldSort` |
| Subtotals | `addPivotFieldSubtotalFn`, `clearPivotFieldSubtotalFns`, `updatePivotField({ subtotalTop })` |
| Field properties | `updatePivotField(pivot, field, { customName, numberFormat, defaultSubtotal, insertBlankRow, fillDownLabels, showAll, subtotalTop })` (Python: `update_pivot_field(pivot, field, custom_name=…)`) |
| Show or hide items | `addPivotFieldItem`, `addPivotFieldSharedItem`, `updatePivotItem(pivot, field, item, { visible, showDetail, caption })`, `clearPivotFieldItems` |
| Value fields | `addPivotDataField`, `setPivotDataField`, `clearPivotDataFields` |
| Label and value filters | `addPivotFilter`, `listPivotFilters`, `removePivotFilter`, `clearPivotFilters` |
| Date grouping | `setPivotFieldDateGroup`, `clearPivotFieldDateGroup` |

### Read a definition back

A pivot's definition can be read back whether it was built in the session or loaded from a file. Each getter is a method of the `Sheet` handle and takes `pivot`, an index or a name; Python uses snake_case.

| Read | JavaScript (`ws`) | Python |
| --- | --- | --- |
| Pivots on a sheet, name, cache id | `listPivots` (each `{ name, cacheId }`), `getPivotName`, `getPivotCacheId` | `list_pivots`, `get_pivot_name`, `get_pivot_cache_id` |
| Grand totals | `getPivotGrandTotals` (`rows`, `columns`) | `get_pivot_grand_totals` |
| Table style | `getPivotStyleInfo` | `get_pivot_style_info` |
| Axis order | `getPivotRowFieldOrder`, `getPivotColumnFieldOrder` | `get_pivot_row_field_order`, `get_pivot_column_field_order` |
| Fields and items | `listPivotFields`, `listPivotFieldItems`, `getPivotFieldItem` | `list_pivot_fields`, `list_pivot_field_items`, `get_pivot_field_item` |
| Data fields | `listPivotDataFields` | `list_pivot_data_fields` |
| Filters | `listPivotFilters` | `list_pivot_filters` |

`listPivotFields()` reports each field's `axis` (`null` when it sits on none), sort, number format, date grouping and subtotals. `defaultSubtotal` / `default_subtotal` says whether the automatic subtotal shows and is `false` whenever custom functions are set; `subtotalFns` / `subtotal_fns` lists those functions in ascending `PivotAggregation` order. `listPivotDataFields()` returns the same members as `PivotDataFieldInput`, with `showAsBaseField` / `showAsBaseItem` `null` when unset.

`ws.setPivotStyleInfo(pivot, patch)` / `set_pivot_style_info()` set the table style name and the row-header, column-header, row-stripe, column-stripe and last-column toggles; an omitted key keeps its value. A new pivot starts as `PivotStyleLight16` with row headers, column headers and the last column on. `getPivotStyleInfo()` returns `null` (`None`) when the definition has no style element.

A data field added or replaced with no name is named from the profile's pivot wording, such as `Sum of Sales` under an English profile and `合計 / Sales` under `ja_JP`.

`ws.setPivotFieldSort(pivot, fieldIndex, order, { byField })` (Python `set_pivot_field_sort(pivot, field_index, order, by_field=None)`; C `fm_sheet_set_pivot_field_sort`) takes a `PivotSortOrder`: `Descending` (`0`), `Ascending` (`1`), or `Manual` (`2`) — `PivotSortOrder.DESCENDING` / `ASCENDING` / `MANUAL` in Python and `FM_PIVOT_SORT_DESCENDING` / `_ASCENDING` / `_MANUAL` in C; any other value is rejected. `Manual` keeps the field's items in the order they were added with `addPivotFieldItem()` and takes no by-field key; it is saved as `sortType="manual"`. For the other orders an empty by-field key sorts by label. An item added by label binds to the cache's shared item of that label, so its saved `<item x>` matches the cache.

`addPivotField()` and `setPivotFieldAxis()` keep the row and column field orders in step with the field's axis, so a field added on the row or column axis appears without a separate order call. A pivot's fields are positional over its cache's fields, so the index `addPivotField()` returns is the cache field's position, and adding the same source name again updates that field. `setPivotRowFieldOrder()` / `setPivotColumnFieldOrder()` set the axis's whole membership: fields left out of the list leave the axis, and a duplicate index is rejected. `clearPivotFields()` empties both orders and removes the fields.

`subtotalTop` defaults to `true` in the Python, Node, and WASM bindings, as in Excel: a group's subtotal sits on its own heading row. With `false`, compact and outline layouts head the group with a label-only row and close it with an `"<item> Total"` row in the locale's wording. A field with custom subtotal functions labels each subtotal row with the function name in the UI locale's wording (for example `East Max`) in Excel's fixed function order, and two or more functions place the subtotals below the group whatever `subtotalTop` says.

`PivotDataFieldInput.showAs` / `show_as` also supports `PercentOf`, `PercentOfRunningTotal`, `RankAscending`, and `RankDescending`. Set `showAsBaseField` / `show_as_base_field` and `showAsBaseItem` / `show_as_base_item` for modes that need a base item. Percent of Grand Total and Index divide by the whole-table aggregate when the grand totals are hidden. Loaded x14 `pivotShowAs` values and `subtotalHiddenItems` are preserved on save.

::: warning Filter authoring and round-tripping
A filter added with `ws.addPivotFilter()` affects `getPivotLayout()` and `GETPIVOTDATA`, is written by `save()`, and is listed by `listPivotFilters()` after a reload. A filter needs a `valueKind` (`Int`, `Double`, or `Text`) for the value it carries; one without it is rejected. Loaded `<filters>` blocks are preserved on save, including `valueEqual`, `valueNotEqual`, `valueGreaterThan`, `valueGreaterThanOrEqual`, `valueLessThan`, `valueLessThanOrEqual`, `valueBetween`, and `valueNotBetween`.
:::

### Group dates by an explicit day interval

`ws.setPivotFieldDateGroup(pivot, fieldIndex, { periods, calendar, intervalDays, start, end })` groups a date field the way Excel's Group command does. `periods` is a mask of `PivotDatePeriod` bits (`Seconds`, `Minutes`, `Hours`, `Days`, `Months`, `Quarters`, `Years`), and each period becomes a group field appended to the pivot cache, finest first. `PivotDatePeriod.Days` with `intervalDays` above 1 is Excel's interval-based grouping; there is no separate week granularity, so use `intervalDays: 7` / `interval_days=7` for a seven-day bucket. The snippets below assume a separate pivot whose cache includes an `OrderDate` field; `dateField` is the index returned when that field is added. `calendar` defaults to `PivotCalendar.Gregorian`, `intervalDays` to `1`, and `start` / `end` to `NaN`, which lets the engine use the field's data minimum as Start and the data maximum plus one day as End; an explicit `start` or `end` is an Excel serial. Labels use the bucket's date range; values below or above an explicit window are labelled `<start` or `>end`. A zero interval, an interval above 1 combined with any period but `Days`, a Start after End, an empty or unknown mask, or a field that holds anything but dates is rejected with `StatusCode.InvalidArgument`.

The date field index is the integer returned by `addPivotField()` / `add_pivot_field()`:

::: code-group

```ts [JavaScript]
ws.setPivotFieldDateGroup(pivot, dateField, {
  periods: PivotDatePeriod.Days,
  calendar: PivotCalendar.Gregorian,
  intervalDays: 7,
})
```

```python [Python]
ws.set_pivot_field_date_group(
    pivot, date_field, PivotDatePeriod.DAYS, PivotCalendar.GREGORIAN,
    interval_days=7,
)
```

:::

Pivot field and data-field number formats use a decimal `numFmtId` string, not a format code. Use a built-in ID or register a code with `wb.addNumFmt()` / `add_num_fmt()` first, as in the examples above; any other non-empty string is rejected and the ID is written to the pivot part.

## Field names, grid bounds, and recalculation

Field names must resolve to one distinct pivot field. If a name is shared by distinct fields, filter authoring rejects the ambiguous name without mutating the existing filter; value filters also reject an unknown field name at authoring. `GETPIVOTDATA` returns `#REF!` when a field name is ambiguous.

Pivot anchors and their rendered spans must fit within the worksheet grid, so a new out-of-grid anchor is rejected. If a row or column insertion pushes an entire PivotTable off the grid, the engine removes that pivot. A `GETPIVOTDATA` formula that reads the removed pivot then returns `#REF!` after recalculation.

Pivot authoring edits — including cache-record, field, layout, filter, data-field, add, and remove operations — dirty formula cells that depend on pivot results and invalidate derived layout. After `recalc()`, `GETPIVOTDATA` observes the edited result. Recreating a removed pivot at its anchor wakes a dependent formula so it can recover on the next recalculation.

## Boundaries

- A new cache is not automatically populated from its declared worksheet range. Add its fields and records explicitly.
- The source range is metadata required for a valid saved workbook; it does not schedule a cache refresh.
- External connections and PivotCache recalculation are outside Formulon's local calculation model.
- Existing PivotTables can be read, updated, projected, and preserved. XLSB `pivotCacheDefinition`, `pivotCacheRecords`, and pivot-table parts are evaluated when their record encoding is supported; an unmeasured encoding is skipped rather than guessed. Keep source-workbook compatibility checks in place when files contain features outside the documented model.

## Read next

- [Workbook operations](/workbook/operations) — the broader workbook editing surface.
- [File formats](/workbook/file-formats) — PivotTable and PivotCache preservation boundaries.
- [Compatibility non-goals](/compatibility/non-goals) — external connections and local-engine scope.
