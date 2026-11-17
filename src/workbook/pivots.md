---
description: Create and configure Excel PivotTables from a pivot cache, read the projected layout with pivot.getLayout(), and read a pivot definition back.
---

# PivotTables

A PivotTable has two separate parts: a **pivot cache** holding the source fields and records, and a **pivot table** that places and aggregates those fields on a worksheet. Create the cache, give it a worksheet source and refresh it, then create and configure the pivot table.

Formulon projects the configured cache into worksheet cells: the report is written at the pivot's anchor when the pivot is created or edited, and `pivot.getLayout()` reads the same projection as a list of cells. A change to the cache or its records marks the pivot as pending (`pivot.isProjectionPending()`), and `pivot.project()` writes the report again. `ws.addPivot(input)` returns a `Pivot` handle, and `ws.pivot(ref)` or `ws.listPivots()` return the same handle for an existing one: `ref` is the pivot's index (its position in `ws.listPivots()`), its name, or a `Pivot`, so `ws.pivot('SalesSummary').getLayout()` works. The first pivot with that name wins, and an unknown name throws `StatusCode.NotFound`. A handle follows its pivot when pivots are added or removed and survives an edit that fails; once the pivot is removed with `ws.removePivot(ref)`, every member but `sheet` throws `StatusCode.NotFound`. The cache is a `PivotCache` handle in the same way: `wb.addPivotCache()` returns it, `wb.pivotCache(id)` and `wb.listPivotCaches()` look it up. `cache.refresh()` rebuilds a cache from its worksheet source, as Excel's Refresh does (see [Refresh the cache](#refresh)). Refreshing from external data connections is a non-goal.

Pivot item grouping, labels, and order use the workbook's active Excel profile. Mac profiles use their measured locale collation; Windows profiles use the Windows word sort measured on Windows Excel 365 ja-JP. The profile is runtime state and is not saved in the workbook. See [Text collation](/compatibility/text-collation).

Caption filters (`LabelContains`, `LabelBeginsWith`, and authored begins / ends / contains predicates with their negations) use SEARCH-style wildcard matching under the active profile's compare collation. Case, width, and kana fold one character at a time; `*` matches a run, `?` matches one character, and `~` escapes the next wildcard. A loaded pivot matches the stored wildcard pattern when it refreshes, and API label filters use the same rule.

## Create a simple summary

This example creates a `Region` / `Product` / `Sales` cache and configures a row hierarchy with a sum anchored at `E1`. A pivot has one field per cache field, in the cache's order, so a field is addressed by its source name or its position in the cache, and `pivot.setFieldAxis(field, axis)` places it. `cache.refresh()` reads the header row of the source as the field names and every row below it as a record. The engine writes the projected report into the sheet from the anchor, so `E1` reads `Row Labels`; `pivot.getLayout()` returns the same cells with their kind and depth for host rendering. `PivotAxis.Row` is `0`, `PivotAxis.Value` is `2`, and `PivotAggregation.Sum` is `0` when a host uses the C ABI directly.

::: code-group

```js run [JavaScript]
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
cache.setWorksheetSource({ range: 'Sheet1!A1:C3' })
cache.refresh() // reads the fields and records from A1:C3

const pivot = ws.addPivot({ name: 'SalesSummary', cacheId: cache.cacheId, anchor: 'E1' })
pivot.setFieldAxis('Region', PivotAxis.Row)
pivot.setFieldAxis('Product', PivotAxis.Row)
pivot.setFieldAxis('Sales', PivotAxis.Value)
pivot.addDataField({
  name: 'Sum of Sales', fieldIndex: 'Sales', aggregation: PivotAggregation.Sum,
  numberFormat: '#,##0.00',
})

const layout = pivot.getLayout()
console.log(cache.listFields().map((field) => field.name)) // [ 'Region', 'Product', 'Sales' ]
console.log(ws.getValue('E1')) // Row Labels
console.log(layout.cells.map((cell) => cell.value).join(' | '))
// Row Labels | Sum of Sales | East | 10 | Widget | 10 | West | 30 | Gadget | 30 | Grand Total | 40
```

```python run [Python]
from formulon import (
    PivotAggregation, PivotAxis, PivotDataFieldInput, PivotInput,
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
    cache.set_worksheet_source(PivotWorksheetSourceInput(range='Sheet1!A1:C3'))
    cache.refresh()  # reads the fields and records from A1:C3

    pivot = ws.add_pivot(PivotInput(name='SalesSummary', cache_id=cache.cache_id, anchor='E1'))
    pivot.set_field_axis('Region', PivotAxis.ROW)
    pivot.set_field_axis('Product', PivotAxis.ROW)
    pivot.set_field_axis('Sales', PivotAxis.VALUE)
    pivot.add_data_field(PivotDataFieldInput(
        name='Sum of Sales', field_index='Sales', aggregation=PivotAggregation.SUM,
        number_format='#,##0.00',
    ))

    layout = pivot.get_layout()
    print([field.name for field in cache.list_fields()])  # ['Region', 'Product', 'Sales']
    print(ws['E1'])  # Row Labels
    print(' | '.join(str(cell.value) for cell in layout.cells))
# Row Labels | Sum of Sales | East | 10.0 | Widget | 10.0 | West | 30.0 | Gadget | 30.0 | Grand Total | 40.0
```

:::

The pivot `anchor` is the top-left cell of the report: an A1 cell such as `'E1'`, or a zero-based `{ row: 0, col: 4 }` (Python `CellAddress`). A layout cell's `value` is a native value, and a date label reads as its serial: `numberFormat` tells it is a date. The cache source is required before saving a newly authored pivot. A cache without it would produce a package Excel offers to repair, so `save()` fails instead. The anchor locates the projected report, which the engine writes into `E1` and the cells around it. Saving keeps the PivotTable definition and cache for Excel to render and refresh.

## Refresh the cache {#refresh}

`cache.setWorksheetSource(source)` (Python `set_worksheet_source(PivotWorksheetSourceInput(...))`) names where the cache reads from: a `range`, either a sheet-qualified A1 range such as `'Sheet1!A1:C3'`, a `SheetRect`, or an unqualified range with `sheet`; or a `name`, which is a defined name or a table of this workbook. Setting the source reads nothing. `cache.refresh()` rebuilds the fields and records from it and writes the report of every pivot on the cache again, as Excel's Refresh does. Pending cells are calculated first, and the cache, the pivots and their report cells change together or not at all. After a refresh, `cache.listFields()` reports each field's `name` and its type flags: `containsNumber`, `containsInteger`, `containsString`, `containsBlank`, `containsDate`, `containsMixedTypes`, `containsSemiMixedTypes` and `containsNonDate` (Python `contains_number` and so on).

`refresh()` throws `StatusCode.PreconditionFailed` when the source does not resolve: no source, an external or non-worksheet source, a missing sheet, name or table, or a `#REF!` or dynamic name. It throws `StatusCode.SecurityResourceLimit` when (rows − 1) × columns of the source exceeds the record cell limit.

A refresh types dates as Excel does. A date filter on a field that is no longer all dates (plain numbers, or a mix) is discarded, and every row shows. A date group whose base field is no longer all dates is removed together with its group fields and their axis placements, and a missing or unreadable date-group bound is recomputed to the automatic one. When the dates move past the bounds of a group by years or by days in intervals longer than one day, a refresh rebuilds the group's items as grouping does, and the pivot field keeps the items whose label survives, in their order, followed by the new ones.

`cache.getWorksheetSource()` returns the source with `range` as a `SheetRect`, whose `sheet` is a sheet index, so `wb.sheet(range.sheet).name` gives the name to show. The record a read returns passes back to `setWorksheetSource` as is:

::: code-group

```js run [JavaScript]
import createFormulon, { PivotAggregation, PivotAxis } from '@libraz/formulon'

const formulon = await createFormulon()
using wb = formulon.Workbook.createDefault()
const ws = wb.sheet(0)
ws.setValues('A1', [['Region', 'Sales'], ['East', 10], ['West', 30]])
const cache = wb.addPivotCache()
cache.setWorksheetSource({ range: 'Sheet1!A1:B3' })
cache.refresh()
const pivot = ws.addPivot({ name: 'SalesSummary', cacheId: cache.cacheId, anchor: 'D1' })
pivot.setFieldAxis('Region', PivotAxis.Row)
pivot.addDataField({ fieldIndex: 'Sales', aggregation: PivotAggregation.Sum })

const source = cache.getWorksheetSource()
console.log(wb.sheet(source.range.sheet).name, source.range.rect.lastRow) // Sheet1 2

// A source read back passes to setWorksheetSource as is.
const copy = wb.addPivotCache()
copy.setWorksheetSource(source)
copy.refresh()
console.log(copy.getRecordCount()) // 2
```

```python run [Python]
from formulon import (
    PivotAggregation, PivotAxis, PivotDataFieldInput, PivotInput,
    PivotWorksheetSourceInput, Workbook,
)

with Workbook.create_default() as wb:
    ws = wb[0]
    ws.set_values('A1', [['Region', 'Sales'], ['East', 10], ['West', 30]])
    cache = wb.add_pivot_cache()
    cache.set_worksheet_source(PivotWorksheetSourceInput(range='Sheet1!A1:B3'))
    cache.refresh()
    pivot = ws.add_pivot(PivotInput(name='SalesSummary', cache_id=cache.cache_id, anchor='D1'))
    pivot.set_field_axis('Region', PivotAxis.ROW)
    pivot.add_data_field(PivotDataFieldInput(field_index='Sales', aggregation=PivotAggregation.SUM))

    source = cache.get_worksheet_source()
    print(wb.sheet(source.range.sheet).name, source.range.rect.last_row)  # Sheet1 2

    # A source read back passes to set_worksheet_source as is.
    copy = wb.add_pivot_cache()
    copy.set_worksheet_source(source)
    copy.refresh()
    print(copy.get_record_count())  # 2
```

:::

`wb.formatReference(range)` writes the source as A1 text with its sheet name. This example needs an engine release that accepts a `SheetRect` in `formatReference`, so it is not run yet.

<!-- pending-engine: W11 -->
::: code-group

```js no-run [JavaScript]
import createFormulon, { PivotAggregation, PivotAxis } from '@libraz/formulon'

const formulon = await createFormulon()
using wb = formulon.Workbook.createDefault()
const ws = wb.sheet(0)
ws.setValues('A1', [['Region', 'Sales'], ['East', 10], ['West', 30]])
const cache = wb.addPivotCache()
cache.setWorksheetSource({ range: 'Sheet1!A1:B3' })
cache.refresh()
const pivot = ws.addPivot({ name: 'SalesSummary', cacheId: cache.cacheId, anchor: 'D1' })
pivot.setFieldAxis('Region', PivotAxis.Row)
pivot.addDataField({ fieldIndex: 'Sales', aggregation: PivotAggregation.Sum })

const source = cache.getWorksheetSource()
// @ts-expect-error
if (source?.range) console.log(wb.formatReference(source.range)) // Sheet1!A1:B3
```

```python no-run [Python]
from formulon import (
    PivotAggregation, PivotAxis, PivotDataFieldInput, PivotInput,
    PivotWorksheetSourceInput, Workbook,
)

with Workbook.create_default() as wb:
    ws = wb[0]
    ws.set_values('A1', [['Region', 'Sales'], ['East', 10], ['West', 30]])
    cache = wb.add_pivot_cache()
    cache.set_worksheet_source(PivotWorksheetSourceInput(range='Sheet1!A1:B3'))
    cache.refresh()
    pivot = ws.add_pivot(PivotInput(name='SalesSummary', cache_id=cache.cache_id, anchor='D1'))
    pivot.set_field_axis('Region', PivotAxis.ROW)
    pivot.add_data_field(PivotDataFieldInput(field_index='Sales', aggregation=PivotAggregation.SUM))

    print(wb.format_reference(cache.get_worksheet_source().range))  # Sheet1!A1:B3
```

:::

A cache does not follow its source by itself. After the source cells change, the pivot shows the old figures until `refresh()` runs again. This cache reads from a defined name:

::: code-group

```js run [JavaScript]
import createFormulon, { PivotAggregation, PivotAxis } from '@libraz/formulon'

const formulon = await createFormulon()
using wb = formulon.Workbook.createDefault()
const ws = wb.sheet(0)
ws.setValues('A1', [['Region', 'Sales'], ['East', 10], ['West', 30]])
wb.setDefinedName({ name: 'SalesData', formula: 'Sheet1!$A$1:$B$3' })

const cache = wb.addPivotCache()
cache.setWorksheetSource({ name: 'SalesData' })
cache.refresh()
const pivot = ws.addPivot({ name: 'ByRegion', cacheId: cache.cacheId, anchor: 'D1' })
pivot.setFieldAxis('Region', PivotAxis.Row)
pivot.addDataField({ fieldIndex: 'Sales', aggregation: PivotAggregation.Sum })
console.log(ws.getValue('E2')) // 10

ws.setValue('B2', 25)
console.log(ws.getValue('E2')) // 10
cache.refresh() // re-reads SalesData and rewrites the report
console.log(ws.getValue('E2')) // 25
```

```python run [Python]
from formulon import (
    DefinedNameInput, PivotAggregation, PivotAxis, PivotDataFieldInput, PivotInput,
    PivotWorksheetSourceInput, Workbook,
)

with Workbook.create_default() as wb:
    ws = wb[0]
    ws.set_values('A1', [['Region', 'Sales'], ['East', 10], ['West', 30]])
    wb.set_defined_name(DefinedNameInput('SalesData', 'Sheet1!$A$1:$B$3'))

    cache = wb.add_pivot_cache()
    cache.set_worksheet_source(PivotWorksheetSourceInput(name='SalesData'))
    cache.refresh()
    pivot = ws.add_pivot(PivotInput(name='ByRegion', cache_id=cache.cache_id, anchor='D1'))
    pivot.set_field_axis('Region', PivotAxis.ROW)
    pivot.add_data_field(PivotDataFieldInput(field_index='Sales', aggregation=PivotAggregation.SUM))
    print(ws['E2'])  # 10.0

    ws['B2'] = 25
    print(ws['E2'])  # 10.0
    cache.refresh()  # re-reads SalesData and rewrites the report
    print(ws['E2'])  # 25.0
```

:::

### Where the source resolves now {#source-range}

`cache.getWorksheetSourceRange()` (Python `get_worksheet_source_range()`) returns the sheet and rectangle the source resolves to now, which is the range `refresh()` reads: a table's header row through its last data row, without the totals row, a defined name's current range, or the range as written. It returns `null` when the source does not resolve: no source, a source of another kind or in another workbook, a table or name that is missing or does not name one rectangle on one sheet, or a missing sheet. A deleted table or name leaves the source as that name, so `getWorksheetSource().name` still reports it while this call returns `null`.

Deleting the sheet a cache reads keeps the cache, its records and every pivot on it, as Excel does. The source still names the deleted sheet, and `refresh()` fails with `StatusCode.PreconditionFailed`.

Cell formats and pivot chart formats that a loaded PivotTable carries follow the items and value fields they name, as Excel's do. After a refresh a format moves with its item to the item's new position. A format on an item the refresh removes (`missingItemsLimit` 0) or on a field whose source column is gone is removed; one on an item kept as missing stays. Removing a value field, by refresh, by deleting a calculated field or by taking it out of the values area, removes the formats on it and moves the formats of later value fields down. Removing a grouping removes the formats on its group fields, and for a numeric grouping those on the field itself. `pivot.clearFields()` removes every cell format and leaves the chart formats.

### Refresh on open {#refresh-on-load}

A cache whose `refreshOnLoad` option (`cache.getOptions()`) is on in an opened `.xlsx` or `.xlsb` is refreshed from its source before the workbook is first read, edited, calculated or saved, as Excel refreshes it on open. A profile set right after the load (`setProfileId`, Python `set_profile_id`) applies first, so blank-header field names and date-group labels follow it. A cache whose refresh fails, for example because its source sheet is gone, keeps the records the file stored. A cache built through the API is saved with `refreshOnLoad` on unless a refresh filled its records, so the reopened book shows what its source holds rather than records written by hand.

## Build a cache by hand

A cache can also be filled without a worksheet range: `cache.addField(name)` adds a field, `cache.addRecord()` a record, and `cache.setRecordValue(record, field, value)` (Python `set_record_value`) writes one cell, picking the typed writer from the type of `value` (`number`, `string`, `boolean`, `null`, `Date` or an `ErrorValue`). A `Date` is stored as a date and a number as a number; Python takes `date` and `datetime` the same way. `cache.addFieldSharedItem(field, value)` works the same way for shared items. `listFieldSharedItems()` entries carry `isDate` (Python `is_date`), and the `value` of a date item is its serial. A cache built by hand still needs a worksheet source before a pivot that uses it can be saved.

A value the field already holds is refused with `StatusCode.AlreadyExists` (Python `AlreadyExistsError`):

::: code-group

```js run [JavaScript]
import createFormulon, { FormulonError, StatusCode } from '@libraz/formulon'

const formulon = await createFormulon()
using wb = formulon.Workbook.createDefault()
const cache = wb.addPivotCache()
cache.addField('Region')
console.log(cache.addFieldSharedItem(0, 'East')) // 0
try {
  cache.addFieldSharedItem(0, 'East')
} catch (e) {
  if (!(e instanceof FormulonError)) throw e
  console.log(formulon.enumName(StatusCode, e.code)) // AlreadyExists
}
```

```python run [Python]
from formulon import AlreadyExistsError, Workbook

with Workbook.create_default() as wb:
    cache = wb.add_pivot_cache()
    cache.add_field("Region")
    print(cache.add_field_shared_item(0, "East"))  # 0
    try:
        cache.add_field_shared_item(0, "East")
    except AlreadyExistsError as e:
        print(e.code.name)  # ALREADY_EXISTS
```

:::

The example below builds a cache with its shared items listed explicitly and hides the blank member through the item bound to its index.

::: code-group

```js run [JavaScript]
import createFormulon, { PivotAggregation, PivotAxis } from '@libraz/formulon'

const formulon = await createFormulon()
using wb = formulon.Workbook.createDefault()
const ws = wb.sheet(0)
const rows = [['Region', 'Sales'], ['East', 10], ['West', 30], [null, 5]]
ws.setValues('A1', rows)
const cache = wb.addPivotCache()
cache.setWorksheetSource({ range: 'Sheet1!A1:B4' })
for (const name of rows[0]) cache.addField(name)
for (const item of ['East', 'West', null]) cache.addFieldSharedItem(0, item) // index 2 is the blank
for (const row of rows.slice(1)) {
  const record = cache.addRecord()
  row.forEach((value, field) => cache.setRecordValue(record, field, value))
}
const pivot = ws.addPivot({ name: 'SalesSummary', cacheId: cache.cacheId, anchor: 'D1' })
pivot.setFieldAxis('Region', PivotAxis.Row)
pivot.addDataField({ fieldIndex: 'Sales', aggregation: PivotAggregation.Sum })
const labels = () => pivot.getLayout().cells.map((cell) => cell.value).join(' | ')
const before = labels()
// Region is on an axis, so it lists its items; find the one bound to shared item 2.
const blank = pivot.listFieldItems(0).findIndex((item) => item.cacheIndex === 2)
pivot.updateFieldItem(/*fieldIndex*/ 0, blank, { visible: false })
console.log(before)
console.log(labels())
// Row Labels | Sum of Sales | East | 10 | West | 30 | (blank) | 5 | Grand Total | 45
// Row Labels | Sum of Sales | East | 10 | West | 30 | Grand Total | 40
```

```python run [Python]
from formulon import (
    PivotAggregation, PivotAxis, PivotDataFieldInput, PivotInput,
    PivotWorksheetSourceInput, Workbook,
)

with Workbook.create_default() as wb:
    ws = wb[0]
    rows = [['Region', 'Sales'], ['East', 10], ['West', 30], [None, 5]]
    ws.set_values('A1', rows)
    cache = wb.add_pivot_cache()
    cache.set_worksheet_source(PivotWorksheetSourceInput(range='Sheet1!A1:B4'))
    for name in rows[0]:
        cache.add_field(name)
    for item in ('East', 'West', None):
        cache.add_field_shared_item(0, item)  # index 2 is the blank
    for row in rows[1:]:
        record = cache.add_record()
        for field, value in enumerate(row):
            cache.set_record_value(record, field, value)
    pivot = ws.add_pivot(PivotInput(name='SalesSummary', cache_id=cache.cache_id, anchor='D1'))
    pivot.set_field_axis('Region', PivotAxis.ROW)
    pivot.add_data_field(PivotDataFieldInput(field_index='Sales', aggregation=PivotAggregation.SUM))
    def labels():
        return ' | '.join(str(cell.value) for cell in pivot.get_layout().cells)

    before = labels()
    # Region is on an axis, so it lists its items; find the one bound to shared item 2.
    blank = next(i for i, item in enumerate(pivot.list_field_items(0)) if item.cache_index == 2)
    pivot.update_field_item(0, blank, visible=False)  # field_index=0
    print(before)
    print(labels())
# Row Labels | Sum of Sales | East | 10.0 | West | 30.0 | (blank) | 5.0 | Grand Total | 45.0
# Row Labels | Sum of Sales | East | 10.0 | West | 30.0 | Grand Total | 40.0
```

:::

### Address a cache item by index

A field placed on an axis lists its items at once, in display order, and each item carries the `cacheIndex` of its shared item. `pivot.updateFieldItem(field, item, { visible })` (Python `update_field_item(field, item, visible=...)`) hides or shows one of them, where `item` is its position in `listFieldItems(field)`; this is how the blank member is reached, because an empty label is text matching and cannot identify it. `pivot.addFieldItem(field, { cacheIndex })` / `add_field_item(field, cache_index=...)` binds a manual-filter item to a shared-item index the field does not list yet, and fails with `StatusCode.AlreadyExists` (Python `AlreadyExistsError`) for one it lists. The index is the same zero-based space as the OOXML pivot item `x` attribute. Populate the cache before evaluating the pivot when the item must match records.

After `refresh()`, a field that joins an axis gets shared items and `listFieldSharedItems` gives the index of each one; a field on no axis has none. An index that does not resolve is accepted when it is added and filters nothing, and the item is left out when the workbook is saved:

::: code-group

```js run [JavaScript]
import createFormulon, { PivotAggregation, PivotAxis } from '@libraz/formulon'

const formulon = await createFormulon()
using wb = formulon.Workbook.createDefault()
const ws = wb.sheet(0)
ws.setValues('A1', [['Region', 'Sales'], ['East', 10], ['West', 30], [null, 5]])
const cache = wb.addPivotCache()
cache.setWorksheetSource({ range: 'Sheet1!A1:B4' })
cache.refresh()
const pivot = ws.addPivot({ name: 'SalesSummary', cacheId: cache.cacheId, anchor: 'D1' })
pivot.setFieldAxis('Region', PivotAxis.Row)
pivot.addDataField({ fieldIndex: 'Sales', aggregation: PivotAggregation.Sum })

// Region is on an axis, so it has shared items.
const items = cache.listFieldSharedItems(0).map((item) => item.value)
console.log(items) // [ 'East', 'West', null ]
const blank = pivot.listFieldItems(0).findIndex((item) => item.cacheIndex === items.indexOf(null))
pivot.updateFieldItem(/*fieldIndex*/ 0, blank, { visible: false })
console.log(JSON.stringify(ws.getValues('D1:E4')))

// There is no shared item 9: the item is accepted, and left out on save.
pivot.addFieldItem(0, { cacheIndex: 9 }, { visible: false })
const listsNine = (p) => p.listFieldItems(0).some((item) => item.cacheIndex === 9)
using reloaded = formulon.Workbook.load(wb.save())
console.log(listsNine(pivot), listsNine(reloaded.sheet(0).pivot(0)))
// [["Row Labels","Sum of Sales"],["East",10],["West",30],["Grand Total",40]]
// true false
```

```python run [Python]
from formulon import (
    PivotAggregation, PivotAxis, PivotDataFieldInput, PivotInput,
    PivotWorksheetSourceInput, Workbook,
)

with Workbook.create_default() as wb:
    ws = wb[0]
    ws.set_values('A1', [['Region', 'Sales'], ['East', 10], ['West', 30], [None, 5]])
    cache = wb.add_pivot_cache()
    cache.set_worksheet_source(PivotWorksheetSourceInput(range='Sheet1!A1:B4'))
    cache.refresh()
    pivot = ws.add_pivot(PivotInput(name='SalesSummary', cache_id=cache.cache_id, anchor='D1'))
    pivot.set_field_axis('Region', PivotAxis.ROW)
    pivot.add_data_field(PivotDataFieldInput(field_index='Sales', aggregation=PivotAggregation.SUM))

    # Region is on an axis, so it has shared items.
    items = [item.value for item in cache.list_field_shared_items(0)]
    print(items)  # ['East', 'West', None]
    blank = next(i for i, item in enumerate(pivot.list_field_items(0)) if item.cache_index == items.index(None))
    pivot.update_field_item(0, blank, visible=False)  # field_index=0
    print(ws.get_values('D1:E4'))

    # There is no shared item 9: the item is accepted, and left out on save.
    pivot.add_field_item(0, cache_index=9, visible=False)
    data = wb.save()
    in_session = any(item.cache_index == 9 for item in pivot.list_field_items(0))

with Workbook.load(data) as reloaded:
    print(in_session, any(item.cache_index == 9 for item in reloaded[0].pivot(0).list_field_items(0)))
# [['Row Labels', 'Sum of Sales'], ['East', 10.0], ['West', 30.0], ['Grand Total', 40.0]]
# True False
```

:::

## Try it

Pivot a small sales table below. The source rows sit in a read-only `formulon-cell` grid and the same rows are loaded into a pivot cache; choosing a row field, an optional column field and an aggregation rebuilds the pivot and renders the layout cells the engine returns. The result is drawn by the page, not written into the sheet.

<PivotDemo />

## Inspect the projected result

The examples from here on start with a shorter setup: a `Region` / `Sales` cache refreshed from `A1:B3` and a pivot that sums `Sales` by `Region`.

`pivot.getLayout()` / `get_layout()` returns the projected `range` (`null` when there is none) and `cells`; each cell has `row`, `col`, `value` (a native value), `kind` (`PivotCellKind`), `depth`, `fieldName`, `numberFormat`, and `expansion`. `expansion` is the expand / collapse button Excel draws beside a row or column item label: `PivotCellExpansion.Collapsed` (`1`) when the item's inner-field items are hidden, `Expanded` (`0`) when they show, and `null` for a cell with no button, which is an innermost-field label, a subtotal, a grand total, a header or a data cell. Python reports `PivotCellExpansion.COLLAPSED` / `EXPANDED` / `None`; C reports `fm_pivot_cell_info_t::expansion`, with `FM_PIVOT_CELL_EXPANSION_ABSENT` (`-1`) for no button. It evaluates the pivot and writes nothing. The engine writes the report into the worksheet cells when the pivot is created or edited; after a cache or record change `pivot.isProjectionPending()` is `true` and the sheet cells are stale until `pivot.project()` or `cache.refresh()` runs. Saving preserves the PivotTable definition and cache for Excel to render and refresh.

::: code-group

```js run [JavaScript]
import createFormulon, { PivotAggregation, PivotAxis } from '@libraz/formulon'

const formulon = await createFormulon()
using wb = formulon.Workbook.createDefault()
const ws = wb.sheet(0)
ws.setValues('A1', [['Region', 'Sales'], ['East', 10], ['West', 30]])
const cache = wb.addPivotCache()
cache.setWorksheetSource({ range: 'Sheet1!A1:B3' })
cache.refresh()
const pivot = ws.addPivot({ name: 'SalesSummary', cacheId: cache.cacheId, anchor: 'D1' })
pivot.setFieldAxis('Region', PivotAxis.Row)
pivot.addDataField({ fieldIndex: 'Sales', aggregation: PivotAggregation.Sum })

const layout = pivot.getLayout()
for (const cell of layout.cells) console.log(cell.row, cell.col, cell.value)
// 0 3 Row Labels
// 0 4 Sum of Sales
// 1 3 East
// 1 4 10
// 2 3 West
// 2 4 30
// 3 3 Grand Total
// 3 4 40
```

```python run [Python]
from formulon import (
    PivotAggregation, PivotAxis, PivotDataFieldInput, PivotInput,
    PivotWorksheetSourceInput, Workbook,
)

with Workbook.create_default() as wb:
    ws = wb[0]
    ws.set_values('A1', [['Region', 'Sales'], ['East', 10], ['West', 30]])
    cache = wb.add_pivot_cache()
    cache.set_worksheet_source(PivotWorksheetSourceInput(range='Sheet1!A1:B3'))
    cache.refresh()
    pivot = ws.add_pivot(PivotInput(name='SalesSummary', cache_id=cache.cache_id, anchor='D1'))
    pivot.set_field_axis('Region', PivotAxis.ROW)
    pivot.add_data_field(PivotDataFieldInput(field_index='Sales', aggregation=PivotAggregation.SUM))

    layout = pivot.get_layout()
    for cell in layout.cells:
        print(cell.row, cell.col, cell.value)
# 0 3 Row Labels
# 0 4 Sum of Sales
# 1 3 East
# 1 4 10.0
# 2 3 West
# 2 4 30.0
# 3 3 Grand Total
# 3 4 40.0
```

:::

## Configure an existing pivot

Each structural setting is its own call on the `Pivot` handle; properties of a field or an item are changed with one patch call, `updateField` and `updateFieldItem`, in which an omitted key keeps its value and `null` clears a key that has a cleared form (`customName`, `numberFormat` and `sortByField` on a field, `caption` on an item). An item `caption` of `''` is an empty label, which Excel stores, while `null` removes the rename; for a field's `customName` and `numberFormat`, `''` means the same as `null`. The whole patch is checked first and applied atomically, so a rejected key changes nothing, and an empty patch changes nothing. Items are addressed by the index `addFieldItem` returned, and a field by its position in the cache; a field argument also takes the source name of the cache field (`'Region'`, resolved as [names are](/workbook/operations#names-merges-hyperlinks-and-outlines)), and so does the `fieldIndex` of `addDataField` and a filter. Python uses the snake_case name unless the table shows otherwise.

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
| Numeric grouping | `setFieldNumericGroup` (`null` removes the grouping) |

### Read a definition back

A pivot's definition can be read back whether it was built in the session or loaded from a file. Each getter is a method of the `Pivot` handle; Python uses snake_case.

| Read | JavaScript | Python |
| --- | --- | --- |
| Pivots on a sheet | `ws.listPivots()` (handles) | `ws.list_pivots()` |
| Name, cache | `pivot.name`, `pivot.cache()` | `pivot.name`, `pivot.cache()` |
| The definition as a record | `pivot.getProperties()` (`PivotProperties`: `name`, `cacheId`, `reportLayout`, `grandTotals`, `styleOptions`) | `pivot.get_properties()` |
| Grand totals | `getGrandTotals` (`rows`, `columns`) | `get_grand_totals` |
| Table style | `getStyleOptions` | `get_style_options` |
| Axis order | `getRowFieldOrder`, `getColumnFieldOrder`, `getPageFieldOrder` | `get_row_field_order`, `get_column_field_order`, `get_page_field_order` |
| Fields and items | `listFields`, `getField`, `listFieldItems`, `getFieldItem` | `list_fields`, `get_field`, `list_field_items`, `get_field_item` |
| Data fields | `listDataFields`, `getDataField` | `list_data_fields`, `get_data_field` |
| Filters | `listFilters`, `getFilter` | `list_filters`, `get_filter` |
| Grouping | `getFieldDateGroup`, `getFieldNumericGroup` | `get_field_date_group`, `get_field_numeric_group` |
| Cache fields and their type flags | `cache.listFields()` | `cache.list_fields()` |
| A cache cell | `cache.getRecordValue(recordIndex, fieldIndex)` | `cache.get_record_value` |

`getPageFieldOrder()` and `setPageFieldOrder(indices)` (Python `get_page_field_order`, `set_page_field_order`) read and write the page-axis fields the way the row and column orders do. The Values level is `InvalidArgument` there, and a saved file lists the page fields in this order. A page field with one item visible and the others hidden (`updateFieldItem(field, item, { visible: false })`) shows `(Multiple Items)` above the report, as Excel does, unless the file marks the field as allowing multiple selection; then it shows the item's name.

`pivot.listFields()` reports each field's `axis` (`null` when it sits on none), sort, number format and subtotals, and `groupBaseIndex` (`group_base_index`): for a group field, the index of the field it groups, otherwise `null`. `getFieldDateGroup(field)` and `getFieldNumericGroup(field)` read the grouping itself, `null` for a field that is not grouped that way. `defaultSubtotal` / `default_subtotal` says whether the automatic subtotal shows and is `false` whenever custom functions are set; `subtotalFunctions` / `subtotal_functions` lists those functions in ascending `PivotAggregation` order. `pivot.listDataFields()` returns the same members as `PivotDataFieldInput`, with `showAsBaseField` / `showAsBaseItem` `null` when unset.

`pivot.updateStyleOptions(patch)` / `update_style_options()` set the table style name (`styleName`; `null` writes the style element without a name) and the row-header, column-header, row-stripe, column-stripe and last-column toggles; an omitted key keeps its value, and `null` for a toggle throws `TypeError`. A new pivot takes the `pivotStyleName` of the workbook's table-style defaults (`PivotStyleLight16` unless set) with row headers, column headers and the last column on. `getStyleOptions()` returns `null` (`None`) when the definition has no style element.

A data field added or replaced with no name is named from the profile's pivot wording, such as `Sum of Sales` under an English profile and `合計 / Sales` under `ja_JP`. A name of `''` is kept as an empty caption, as Excel stores it. A name that repeats another data field's name, or a field's source or custom name, fails with `StatusCode.AlreadyExists` and changes nothing; an empty or blank caption counts as a name, so a second data field captioned `''` or `' '` is refused as Excel refuses it, while a data field may keep the caption it already has.

`pivot.updateField(fieldIndex, { sortOrder, sortByField })` (Python `update_field(field_index, sort_order=..., sort_by_field=...)`; C `fm_sheet_update_pivot_field`) takes a `PivotSortOrder`: `Manual` (`0`, Excel's default), `Ascending` (`1`), or `Descending` (`2`) — `PivotSortOrder.MANUAL` / `ASCENDING` / `DESCENDING` in Python and `FM_PIVOT_SORT_ORDER_MANUAL` / `_ASCENDING` / `_DESCENDING` in C; any other value is rejected. `Manual` keeps the field's items in the order they were added with `addFieldItem()` and takes no `sortByField`. A field placed on an axis already lists its items, so for a custom order call `clearFieldItems(field)` and add them again in the order wanted; `Ascending` or `Descending` still sorts them. A `Manual` order with a `sortByField` is `StatusCode.InvalidArgument`, and the order is saved as `sortType="manual"`. For the other orders a `null` or empty `sortByField` sorts by label. A `sortByField` that names a value field of the PivotTable sorts the items by that field's totals; the order is read from `.xlsx` and `.xlsb`, kept on refresh, and saved to both formats as Excel saves it. An ascending or descending sort, by label or by a value field, is written to `.xlsb` under the Windows and Mac profiles alike. One that names no value field of the PivotTable fails with `StatusCode.NotFound`. `showDetail` expands or collapses every item of the field; a read reports it as `true` only when every item and the default marker are expanded. An item collapsed through `updateField` or `updateFieldItem` keeps its own row with its totals and drops the rows of the inner fields beneath it, so the report takes fewer rows; this holds for a PivotTable loaded from a file and for one built or refreshed through the API, and the collapse is saved to `.xlsx` and `.xlsb`. An item added by label binds to the cache's shared item of that label, so its saved `<item x>` matches the cache.

`setFieldAxis()` keeps the row and column field orders in step with the field's axis, so a field moved onto the row or column axis appears without a separate order call, and `null` takes it off every axis along with its data fields and filters. A pivot's fields are positional over its cache's fields, so a field's index is the cache field's position. `setRowFieldOrder()` / `setColumnFieldOrder()` set the axis's whole membership: fields left out of the list leave the axis, and a duplicate index is rejected. `clearFields()` takes every field off its axis and empties the orders; the fields themselves stay.

`subtotalTop` defaults to `true` in the Python, Node, and WASM bindings, as in Excel: a group's subtotal sits on its own heading row. With `false`, compact and outline layouts head the group with a label-only row and close it with an `"<item> Total"` row in the locale's wording. A field with custom subtotal functions labels each subtotal row with the function name in the UI locale's wording (for example `East Max`) in Excel's fixed function order, and two or more functions place the subtotals below the group whatever `subtotalTop` says.

`PivotDataFieldInput.showAs` / `show_as` also supports `PercentOf`, `PercentOfRunningTotal`, `RankAscending`, and `RankDescending`. Set `showAsBaseField` / `show_as_base_field` and `showAsBaseItem` / `show_as_base_item` for modes that need a base item; `showAsBaseItem` is an item index or `PivotShowAsBase.Previous` / `PivotShowAsBase.Next` (Python `PivotShowAsBase.PREVIOUS` / `NEXT`), and both fields read `null` (Python `None`) when no base is set. The same holds for a data field loaded from a file. The example below needs an engine release that reads a loaded base this way, so it is not run yet. Percent of Grand Total and Index divide by the whole-table aggregate when the grand totals are hidden. Loaded x14 `pivotShowAs` values and `subtotalHiddenItems` are preserved on save.

<!-- pending-engine: W10 -->
::: code-group

```js no-run [JavaScript]
import createFormulon, { PivotAggregation, PivotAxis } from '@libraz/formulon'

const formulon = await createFormulon()
using wb = formulon.Workbook.createDefault()
const ws = wb.sheet(0)
ws.setValues('A1', [['Region', 'Sales'], ['East', 10], ['West', 30]])
const cache = wb.addPivotCache()
cache.setWorksheetSource({ range: 'Sheet1!A1:B3' })
cache.refresh()
const pivot = ws.addPivot({ name: 'SalesSummary', cacheId: cache.cacheId, anchor: 'D1' })
pivot.setFieldAxis('Region', PivotAxis.Row)
pivot.addDataField({ fieldIndex: 'Sales', aggregation: PivotAggregation.Sum })

using loaded = formulon.Workbook.load(wb.save())
const field = loaded.sheet(0).pivot(0).listDataFields()[0]
console.log(field.showAsBaseField, field.showAsBaseItem) // null null
```

```python no-run [Python]
from formulon import (
    PivotAggregation, PivotAxis, PivotDataFieldInput, PivotInput,
    PivotWorksheetSourceInput, Workbook,
)

with Workbook.create_default() as wb:
    ws = wb[0]
    ws.set_values('A1', [['Region', 'Sales'], ['East', 10], ['West', 30]])
    cache = wb.add_pivot_cache()
    cache.set_worksheet_source(PivotWorksheetSourceInput(range='Sheet1!A1:B3'))
    cache.refresh()
    pivot = ws.add_pivot(PivotInput(name='SalesSummary', cache_id=cache.cache_id, anchor='D1'))
    pivot.set_field_axis('Region', PivotAxis.ROW)
    pivot.add_data_field(PivotDataFieldInput(field_index='Sales', aggregation=PivotAggregation.SUM))

    data = wb.save()

with Workbook.load(data) as loaded:
    field = loaded[0].pivot(0).list_data_fields()[0]
    print(field.show_as_base_field, field.show_as_base_item)  # None None
```

:::

::: warning Filter authoring and round-tripping
A filter added with `pivot.addFilter()` affects `pivot.getLayout()` and `GETPIVOTDATA`, is written by `save()`, and is listed by `pivot.listFilters()` after a reload. A filter states its operand as `value`, a number for a value filter and a string for a label filter (a mismatch is rejected with `StatusCode.InvalidArgument`); the range types (`ValueBetween`, `LabelBetween`, `DateBetween` and their `Not` forms) take the upper bound in `valueHigh`, and no other type may set it. `listFilters()` returns `null` for an operand the filter does not have. Loaded `<filters>` blocks are preserved on save, including `valueEqual`, `valueNotEqual`, `valueGreaterThan`, `valueGreaterThanOrEqual`, `valueLessThan`, `valueLessThanOrEqual`, `valueBetween`, and `valueNotBetween`.
:::

### Group dates by an explicit day interval

`pivot.setFieldDateGroup(fieldIndex, { periods, calendar, intervalDays, start, end })` (Python `set_field_date_group(field_index, PivotDateGroupInput(...))`) groups a date field the way Excel's Group command does. `periods` is a mask of `PivotDatePeriod` bits (`Seconds`, `Minutes`, `Hours`, `Days`, `Months`, `Quarters`, `Years`), and each period becomes a group field appended to the pivot cache, finest first. `PivotDatePeriod.Days` with `intervalDays` above 1 is Excel's interval-based grouping; there is no separate week granularity, so use `intervalDays: 7` / `interval_days=7` for a seven-day bucket. The snippet below builds a pivot whose cache has an `OrderDate` field; `dateField` is the field's cache position or source name. `calendar` defaults to `PivotCalendar.Gregorian` and `intervalDays` to `1`. A `start` or `end` that is left out lets the engine use the field's data minimum as Start and the data maximum plus one day as End; an explicit one is a `CivilTime` or a `Date` (Python `date` or `datetime`), read through its local fields. Labels use the bucket's date range; values below or above an explicit window are labelled `<start` or `>end`. `autoStart` / `autoEnd` set to `true` make a bound follow the field's data whatever `start` or `end` holds, and `false` requires the bound. A zero interval, an interval above 1 combined with any period but `Days`, a Start after End, or an empty or unknown mask is rejected with `StatusCode.InvalidArgument`. The field must hold only dates, values from date-formatted cells or given as `Date` (Python `date` or `datetime`); plain numbers are `StatusCode.PreconditionFailed` even when they are valid serials, so group them with `setFieldNumericGroup` instead. `pivot.setFieldDateGroup(fieldIndex, null)` (Python `set_field_date_group(field_index, None)`) removes the grouping, and does nothing for a field that is not grouped.

`pivot.getFieldDateGroup(field)` (Python `get_field_date_group`) reads the grouping back as a `PivotDateGroup`: the members of the input with the stored bounds as `CivilTime` records (Python naive `datetime`), plus `autoStart` and `autoEnd`, which are `true` while a bound follows the field's data. A bound holds its stored value even then. `setFieldDateGroup` takes the record back as it is.

The date field is addressed by its cache position or source name:

::: code-group

```js run [JavaScript]
import createFormulon, { PivotAggregation, PivotAxis, PivotCalendar, PivotDatePeriod } from '@libraz/formulon'

const formulon = await createFormulon()
using wb = formulon.Workbook.createDefault()
const ws = wb.sheet(0)
ws.setValues('A1', [
  ['OrderDate', 'Sales'],
  [new Date(2026, 0, 5), 10], [new Date(2026, 0, 9), 20], [new Date(2026, 0, 14), 30],
])
const cache = wb.addPivotCache()
cache.setWorksheetSource({ range: 'Sheet1!A1:B4' })
cache.refresh()
const pivot = ws.addPivot({ name: 'ByWeek', cacheId: cache.cacheId, anchor: 'D1' })
pivot.setFieldAxis('OrderDate', PivotAxis.Row)
pivot.addDataField({ fieldIndex: 'Sales', aggregation: PivotAggregation.Sum })

const dateField = 'OrderDate'
pivot.setFieldDateGroup(dateField, {
  periods: PivotDatePeriod.Days,
  calendar: PivotCalendar.Gregorian,
  intervalDays: 7,
})
const group = pivot.getFieldDateGroup(dateField)
console.log(group.intervalDays, group.autoStart, group.autoEnd) // 7 true true
console.log(JSON.stringify(ws.getValues('D1:E4')))
// [["Row Labels","Sum of Sales"],["1/5/26 - 1/11/26",30],["1/12/26 - 1/15/26",30],["Grand Total",60]]
```

```python run [Python]
from datetime import date

from formulon import (
    PivotAggregation, PivotAxis, PivotCalendar, PivotDataFieldInput, PivotDateGroupInput, PivotDatePeriod,
    PivotInput, PivotWorksheetSourceInput, Workbook,
)

with Workbook.create_default() as wb:
    ws = wb[0]
    ws.set_values('A1', [
        ['OrderDate', 'Sales'],
        [date(2026, 1, 5), 10], [date(2026, 1, 9), 20], [date(2026, 1, 14), 30],
    ])
    cache = wb.add_pivot_cache()
    cache.set_worksheet_source(PivotWorksheetSourceInput(range='Sheet1!A1:B4'))
    cache.refresh()
    pivot = ws.add_pivot(PivotInput(name='ByWeek', cache_id=cache.cache_id, anchor='D1'))
    pivot.set_field_axis('OrderDate', PivotAxis.ROW)
    pivot.add_data_field(PivotDataFieldInput(field_index='Sales', aggregation=PivotAggregation.SUM))

    date_field = 'OrderDate'
    pivot.set_field_date_group(
        date_field,
        PivotDateGroupInput(periods=PivotDatePeriod.DAYS, calendar=PivotCalendar.GREGORIAN, interval_days=7),
    )
    group = pivot.get_field_date_group(date_field)
    print(group.interval_days, group.auto_start, group.auto_end)  # 7 True True
    print(ws.get_values('D1:E4'))
# [['Row Labels', 'Sum of Sales'], ['1/5/26 - 1/11/26', 30.0], ['1/12/26 - 1/15/26', 30.0], ['Grand Total', 60.0]]
```

:::

### Group numbers into ranges

`pivot.setFieldNumericGroup(field, { interval, start, end })` (Python `set_field_numeric_group(field, PivotNumericGroupInput(...))`) groups a number field into ranges of `interval`, as Excel's Group command does for numbers. The items are `<start` for values below `start`, then one range per `interval` from `start` while the range starts at most at `end` (`0-99`, `100-199` for an interval of 100 from 0), then `>` the first bound past the last range. Those integer-form labels need whole settings and whole source values; when any source value is fractional, the ranges read `0-100`, `100-200` and so on, as Excel labels them. The interval and the bounds may be fractional, and the labels use the workbook locale's decimal separator: an interval of 0.5 from 0 gives `0-0.5`, `0.5-1` and so on, and `0-0,5`, `0,5-1` under de_DE. An omitted `start` or `end` follows the field's smallest or largest value, and `autoStart` / `autoEnd` work as for a date group. A non-positive or non-finite interval or bound, or a start after the end, is `StatusCode.InvalidArgument`, and a field holding anything but numbers is `StatusCode.PreconditionFailed`. `getFieldNumericGroup(field)` (Python `get_field_numeric_group`) reads the grouping back as a `PivotNumericGroup` with `autoStart` / `autoEnd`, which `setFieldNumericGroup` takes back as it is, and `setFieldNumericGroup(field, null)` removes it. A numeric grouping in a loaded file, which Excel stores on the grouped field itself, is evaluated, filtered and refreshed the same way, and is written back to `.xlsx` and `.xlsb`.

A grouping is written into the report cells when it is set:

::: code-group

```js run [JavaScript]
import createFormulon, { PivotAggregation, PivotAxis } from '@libraz/formulon'

const formulon = await createFormulon()
using wb = formulon.Workbook.createDefault()
const ws = wb.sheet(0)
ws.setValues('A1', [['Region', 'Sales'], ['East', 40], ['West', 85], ['East', 120], ['West', 160]])
const cache = wb.addPivotCache()
cache.setWorksheetSource({ range: 'Sheet1!A1:B5' })
cache.refresh()
const pivot = ws.addPivot({ name: 'BySize', cacheId: cache.cacheId, anchor: 'D1' })
pivot.setFieldAxis('Sales', PivotAxis.Row)
pivot.addDataField({ fieldIndex: 'Region', aggregation: PivotAggregation.Count })

pivot.setFieldNumericGroup('Sales', { interval: 100, start: 0, end: 199 })
console.log(pivot.getFieldNumericGroup('Sales')) // { interval: 100, start: 0, end: 199, autoStart: false, autoEnd: false }
// The report cells hold the groups.
console.log(JSON.stringify(ws.getValues('D1:E4')))
// [["Row Labels","Count of Region"],["0-99",2],["100-199",2],["Grand Total",4]]
```

```python run [Python]
from formulon import (
    PivotAggregation, PivotAxis, PivotDataFieldInput, PivotInput, PivotNumericGroupInput,
    PivotWorksheetSourceInput, Workbook,
)

with Workbook.create_default() as wb:
    ws = wb[0]
    ws.set_values('A1', [['Region', 'Sales'], ['East', 40], ['West', 85], ['East', 120], ['West', 160]])
    cache = wb.add_pivot_cache()
    cache.set_worksheet_source(PivotWorksheetSourceInput(range='Sheet1!A1:B5'))
    cache.refresh()
    pivot = ws.add_pivot(PivotInput(name='BySize', cache_id=cache.cache_id, anchor='D1'))
    pivot.set_field_axis('Sales', PivotAxis.ROW)
    pivot.add_data_field(PivotDataFieldInput(field_index='Region', aggregation=PivotAggregation.COUNT))

    pivot.set_field_numeric_group('Sales', PivotNumericGroupInput(interval=100, start=0, end=199))
    print(pivot.get_field_numeric_group('Sales'))
    # The report cells hold the groups.
    print(ws.get_values('D1:E4'))
# PivotNumericGroup(interval=100.0, start=0.0, end=199.0, auto_start=False, auto_end=False)
# [['Row Labels', 'Count of Region'], ['0-99', 2.0], ['100-199', 2.0], ['Grand Total', 4.0]]
```

:::

A pivot field or data-field number format is a format code such as `#,##0.00` or `0.0%`; pass the code itself. A built-in format is its code too. A string that is not a valid format code is rejected.

## Calculated fields and items

A calculated field is a cache field whose value is a formula over the other cache fields. `cache.addCalculatedField(name, formula)` (Python `add_calculated_field`) appends it as the last cache field and returns its index; the formula is in English canonical form, names cache fields only, and quotes a name with spaces as `'Net Amt'`. The new field is placed on a pivot like any other, by its name. `cache.setCalculatedFieldFormula(fieldIndex, formula)` replaces the formula, and `cache.removeCalculatedField(fieldIndex)` removes the field together with its data fields in every pivot.

A calculated item is a formula over items of one field. `cache.addCalculatedItem(fieldIndex, name, formula)` adds it to cache field `fieldIndex` and returns its position in solve order; the formula names items the field already holds as shared items, as `East`, `'North East'`, `Region[East]`, `Region[2]` or `Region[-1]`. `cache.listCalculatedItems()` lists the items in solve order (`fieldIndex`, `name`, `formula` with its leading `=`, `scoped`), `cache.setCalculatedItemFormula(index, formula)` and `cache.removeCalculatedItem(index)` change one, and `cache.moveCalculatedItem(index, newIndex)` reorders them. Python spells these `list_calculated_items`, `set_calculated_item_formula`, `remove_calculated_item` and `move_calculated_item`.

::: code-group

```js run [JavaScript]
import createFormulon, { PivotAggregation, PivotAxis } from '@libraz/formulon'

const formulon = await createFormulon()
using wb = formulon.Workbook.createDefault()
const ws = wb.sheet(0)
ws.setValues('A1', [['Region', 'Sales'], ['East', 10], ['West', 30]])
const cache = wb.addPivotCache()
cache.setWorksheetSource({ range: 'Sheet1!A1:B3' })
cache.refresh()
const pivot = ws.addPivot({ name: 'SalesSummary', cacheId: cache.cacheId, anchor: 'D1' })
pivot.setFieldAxis('Region', PivotAxis.Row)
pivot.addDataField({ fieldIndex: 'Sales', aggregation: PivotAggregation.Sum })

cache.addCalculatedField('Bonus', 'Sales*0.1')
pivot.setFieldAxis('Bonus', PivotAxis.Value)
pivot.addDataField({ name: 'Sum of Bonus', fieldIndex: 'Bonus', aggregation: PivotAggregation.Sum })

cache.addCalculatedItem(0, 'Total', 'East+West')
console.log(cache.listCalculatedItems()[0].formula) // =Region[East]+Region[West]
console.log(pivot.getLayout().cells.map((cell) => cell.value).join(' | '))
// Row Labels | Sum of Sales | Sum of Bonus | East | 10 | 1 | Total | 40 | 4 | West | 30 | 3 | Grand Total | 80 | 8
```

```python run [Python]
from formulon import (
    PivotAggregation, PivotAxis, PivotDataFieldInput, PivotInput,
    PivotWorksheetSourceInput, Workbook,
)

with Workbook.create_default() as wb:
    ws = wb[0]
    ws.set_values('A1', [['Region', 'Sales'], ['East', 10], ['West', 30]])
    cache = wb.add_pivot_cache()
    cache.set_worksheet_source(PivotWorksheetSourceInput(range='Sheet1!A1:B3'))
    cache.refresh()
    pivot = ws.add_pivot(PivotInput(name='SalesSummary', cache_id=cache.cache_id, anchor='D1'))
    pivot.set_field_axis('Region', PivotAxis.ROW)
    pivot.add_data_field(PivotDataFieldInput(field_index='Sales', aggregation=PivotAggregation.SUM))

    cache.add_calculated_field('Bonus', 'Sales*0.1')
    pivot.set_field_axis('Bonus', PivotAxis.VALUE)
    pivot.add_data_field(PivotDataFieldInput(
        name='Sum of Bonus', field_index='Bonus', aggregation=PivotAggregation.SUM,
    ))

    cache.add_calculated_item(0, 'Total', 'East+West')
    print(cache.list_calculated_items()[0].formula)  # =Region[East]+Region[West]
    print(' | '.join(str(cell.value) for cell in pivot.get_layout().cells))
# Row Labels | Sum of Sales | Sum of Bonus | East | 10.0 | 1.0 | Total | 40.0 | 4.0 | West | 30.0 | 3.0 | Grand Total | 80.0 | 8.0
```

:::

The cache keeps the rest of its state behind the same handle. `cache.getRecordCount()` and `cache.clearRecords()` (Python `get_record_count`, `clear_records`) count and drop the records. `cache.listFieldSharedItems(fieldIndex)` and `cache.clearFieldSharedItems(fieldIndex)` read and drop one field's shared items. `cache.getWorksheetSource()` returns the source set with `setWorksheetSource`, or `null` (Python `None`) when the cache has none. `cache.getOptions()` / `cache.updateOptions(patch)` read and write `saveData`, `refreshOnLoad` and `missingItemsLimit` (`0` keeps no missing items, up to `1048576`; automatic is `null` in JavaScript and `-1` in Python); an omitted member keeps its value, and Python passes them as keyword arguments (`cache.update_options(refresh_on_load=True)`). `wb.removePivotCache(cache)` (Python `remove_pivot_cache`) removes a cache; it fails while a pivot still references it.

A pivot has its own options as well: `pivot.getOptions()` / `pivot.updateOptions(patch)` (Python `get_options` / `update_options`) cover the PivotTable Options, `pivot.updateField(fieldIndex, { showDetail })` expands or collapses a whole field, and `pivot.getDataFieldDefaultName(fieldIndex, aggregation)` returns the name a new data field would get. `pivot.showDetails('F2')` (or `showDetails(row, col)`; Python `show_details`) writes the records behind a data cell onto a new sheet inserted before the pivot's sheet and returns that sheet.

## Field names, grid bounds, and recalculation

Field names must resolve to one distinct pivot field. If a name is shared by distinct fields, filter authoring rejects the ambiguous name without mutating the existing filter; value filters also reject an unknown field name at authoring. `GETPIVOTDATA` returns `#REF!` when a field name is ambiguous.

A new pivot must fit within the worksheet grid, and a row or column insert that would push a PivotTable past the grid edge fails with `StatusCode.PreconditionFailed`. An edit that grows a report past the edge leaves it blocked, as described in [When a report is blocked](#blocked-report).

Pivot authoring edits — including cache-record, field, layout, filter, data-field, add, and remove operations — dirty formula cells that depend on pivot results and invalidate derived layout. `GETPIVOTDATA` observes the edited result at the next calculation, which is the next read in Auto calc mode or a `recalc()`. Recreating a removed pivot at its anchor wakes a dependent formula so it can recover on the next calculation.

## When a report is blocked {#blocked-report}

A report needs every cell its layout covers. An edit of a pivot (a field, an item, an option, a filter, a grouping), a `cache.refresh()` or a `pivot.project()` whose report would grow over an occupied cell, or past the sheet edge, is still applied, but the report is not drawn: its old cells are cleared, the anchor holds `#SPILL!` and keeps its format, and the occupant stays as it is. A value, a `=""` formula, any cell of a merge, a legacy array formula, a data table's result cells, a table, a spill range and another pivot's report all occupy a cell. A cell holding only a format does not, and loses that format when the report is drawn over it. A `GETPIVOTDATA` formula that reads a blocked report returns `#REF!`.

`pivot.getSpill()` (Python `get_spill`) returns the report's range, its page-field rows above the anchor included, as the same record `ws.getSpill()` returns at the anchor; the report's other cells read `null` there. `anchor` is the report's anchor cell, below the page-field rows `range` includes. A drawn report reads `{ anchor, blocked: false, cause: null, range }` with the range it was last drawn over. A blocked report reads `{ anchor, blocked: true, cause, range }` with the range it needs, clipped to the grid when it runs past the sheet edge. `cause` is `SpillCause.Occupied`, `SpillCause.Merged` or `SpillCause.BeyondEdge` (Python `OCCUPIED`, `MERGED`, `BEYOND_EDGE`): a range running past the edge is `BeyondEdge` whatever lies inside the grid, and otherwise the first obstruction in row-major order decides. Saved to XLSX or XLSB, a blocked report keeps its blocked form, so a loaded one is blocked again, its anchor reading `#SPILL!`, and is drawn once the range comes free. `isProjectionPending()` is `false` for a blocked report, and `getLayout()` returns the layout it would draw.

The report is drawn at the next calculation after the range comes free: the next read under `CalcMode.Auto`, or `wb.recalc()` under `CalcMode.Manual`. A format-only change, such as removing a merge, starts no calculation. When two reports refreshed together meet, the one growing into the other's current report is blocked; when only their new ranges overlap, the one created first is drawn.

::: code-group

```js run [JavaScript]
import createFormulon, { PivotAggregation, PivotAxis, SpillCause } from '@libraz/formulon'

const formulon = await createFormulon()
using wb = formulon.Workbook.createDefault()
const ws = wb.sheet(0)
ws.setValues('A1', [['Region', 'Sales'], ['East', 10], ['West', 30], ['North', 5]])
const cache = wb.addPivotCache()
cache.setWorksheetSource({ range: 'Sheet1!A1:B3' })
cache.refresh()
const pivot = ws.addPivot({ name: 'SalesSummary', cacheId: cache.cacheId, anchor: 'D1' })
pivot.setFieldAxis('Region', PivotAxis.Row)
pivot.addDataField({ fieldIndex: 'Sales', aggregation: PivotAggregation.Sum })
ws.setFormula('G1', '=GETPIVOTDATA("Sales",D1,"Region","East")')
ws.setText('D5', 'note') // the row below Grand Total

// A third region needs one more row, and D5 is taken.
cache.setWorksheetSource({ range: 'Sheet1!A1:B4' })
cache.refresh()
console.log(String(ws.getValue('D1')), String(ws.getValue('G1'))) // #SPILL! #REF!
const spill = pivot.getSpill()
console.log(spill.blocked, formulon.enumName(SpillCause, spill.cause), spill.range.lastRow) // true Occupied 4
console.log(pivot.isProjectionPending()) // false

ws.setBlank('D5')
console.log(ws.getValue('D5'), ws.getValue('G1'), pivot.getSpill().blocked) // Grand Total 10 false
```

```python run [Python]
from formulon import (
    PivotAggregation, PivotAxis, PivotDataFieldInput, PivotInput,
    PivotWorksheetSourceInput, Workbook,
)

with Workbook.create_default() as wb:
    ws = wb[0]
    ws.set_values('A1', [['Region', 'Sales'], ['East', 10], ['West', 30], ['North', 5]])
    cache = wb.add_pivot_cache()
    cache.set_worksheet_source(PivotWorksheetSourceInput(range='Sheet1!A1:B3'))
    cache.refresh()
    pivot = ws.add_pivot(PivotInput(name='SalesSummary', cache_id=cache.cache_id, anchor='D1'))
    pivot.set_field_axis('Region', PivotAxis.ROW)
    pivot.add_data_field(PivotDataFieldInput(field_index='Sales', aggregation=PivotAggregation.SUM))
    ws.set_formula('G1', '=GETPIVOTDATA("Sales",D1,"Region","East")')
    ws['D5'] = 'note'  # the row below Grand Total

    # A third region needs one more row, and D5 is taken.
    cache.set_worksheet_source(PivotWorksheetSourceInput(range='Sheet1!A1:B4'))
    cache.refresh()
    print(ws['D1'], ws['G1'])  # #SPILL! #REF!
    spill = pivot.get_spill()
    print(spill.blocked, spill.cause.name, spill.range.last_row)  # True OCCUPIED 4
    print(pivot.is_projection_pending())  # False

    ws.set_blank('D5')
    print(ws['D5'], ws['G1'], pivot.get_spill().blocked)  # Grand Total 10.0 False
```

:::

A pivot with no field yet is drawn as Excel's empty placeholder: a bordered frame 3 columns wide and 18 rows high from the anchor, with no values. So `ws.addPivot` fails with `StatusCode.PreconditionFailed`, and creates nothing, when that range is occupied or runs past the sheet edge. `pivot.setAnchor(cell)` moves a report as Excel's cut and paste does: in the destination, values, formulas, merges, spill cells, and legacy array formulas or data tables lying wholly inside are overwritten, and a table there is deleted. The move fails with `PreconditionFailed`, changing nothing, when the destination covers another pivot, meets an array formula or data table crossing its edge, or runs past the sheet edge.


## Boundaries

- A cache is rebuilt from its worksheet source only when `refresh()` runs. Setting the source, editing the source cells and `project()` do not read it again.
- Inserting or deleting rows, columns or cells anywhere on the sheet of a range source marks the cache's source as edited, and a save then leaves out Excel's `dataSourceClean` flag, as Excel does. For a defined-name source, only a row or column insert or delete that changes the extent of the name marks it. The mark lasts until the next refresh; a load, a cache built through the API and a refresh each start unmarked. A table source, and an edit on another sheet, never mark it. A number, text, boolean, error or blank written into a cell of a range or defined-name source marks it too, including the writes a host makes to sort the source, and so does an AutoFilter set over such a source.
- Refreshing from external data connections is outside Formulon's local calculation model.
- Existing PivotTables can be read, updated, projected, and preserved. PivotTables loaded from `.xlsb` are read into the model like those of an `.xlsx` file; one the reader cannot read stays as stored, so an `.xlsb` save keeps it and an `.xlsx` save leaves it out and counts it in `deferredFeatureCount`. An `.xlsb` save writes an unchanged PivotTable loaded from `.xlsb` as Excel saved it, and one loaded from `.xlsx`, built through the API, edited or refreshed from the model; a PivotTable with a feature the engine does not write to `.xlsb` yet, such as a PivotChart over it, is left out with its cache and the other PivotTables on that cache and counted in `deferredFeatureCount` ([XLSB](/workbook/file-formats#xlsb)). Keep source-workbook compatibility checks in place when files contain features outside the documented model.

## Read next

- [Workbook operations](/workbook/operations) — the broader workbook editing surface.
- [File formats](/workbook/file-formats) — PivotTable and PivotCache preservation boundaries.
- [Compatibility non-goals](/compatibility/non-goals) — external connections and local-engine scope.
