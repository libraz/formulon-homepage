---
description: Create an Excel PivotTable from a pivot cache, read the projected layout with pivot.getLayout(), and see when a report is blocked.
---

# PivotTables

A PivotTable has two separate parts: a **pivot cache** holding the source fields and records, and a **pivot table** that places and aggregates those fields on a worksheet. Create the cache, give it a worksheet source and refresh it, then create and configure the pivot table.

<CellFeatureDemo feature="pivots" />

## What you can do

- Build a PivotTable from a pivot cache with a worksheet source: [Create a simple summary](#create-a-simple-summary).
- Read the projected report as a list of cells with `pivot.getLayout()`: [Handles and projection](#handles-and-projection).
- Write the report again after a change to the cache with `pivot.project()`: [Handles and projection](#handles-and-projection).
- Filter labels by caption with wildcard matching: [Caption filters](#caption-filters).
- See when a report is blocked and when it is drawn again: [When a report is blocked](#blocked-report).
- Move a report and handle an empty pivot: [Empty pivots and moving a report](#empty-pivots-and-moving-a-report).

## Handles and projection

Formulon projects the configured cache into worksheet cells. The report is written at the pivot's anchor when the pivot is created or edited, and `pivot.getLayout()` reads the same projection as a list of cells.

A change to the cache or its records marks the pivot as pending (`pivot.isProjectionPending()`), and `pivot.project()` writes the report again.

| Call | Does |
| --- | --- |
| `ws.addPivot(input)` | Returns a `Pivot` handle. |
| `ws.pivot(ref)` or `ws.listPivots()` | Return the same handle for an existing pivot. |
| `ws.removePivot(ref)` | Removes the pivot. Every member of its handle but `sheet` then throws `StatusCode.NotFound`. |
| `wb.addPivotCache()` | Returns a `PivotCache` handle. |
| `wb.pivotCache(id)` and `wb.listPivotCaches()` | Look a cache up. |
| `cache.refresh()` | Rebuilds a cache from its worksheet source, as Excel's Refresh does (see [Refresh the cache](/workbook/pivot-caches#refresh)). |

`ref` is the pivot's index (its position in `ws.listPivots()`), its name, or a `Pivot`, so `ws.pivot('SalesSummary').getLayout()` works. The first pivot with that name wins, and an unknown name throws `StatusCode.NotFound`.

A handle follows its pivot when pivots are added or removed and survives an edit that fails.

Refreshing from external data connections is a non-goal.

## Text matching

Pivot item grouping, labels, and order use the workbook's active Excel profile. Mac profiles use their measured locale collation; Windows profiles use the Windows word sort measured on Windows Excel 365 ja-JP. The profile is runtime state and is not saved in the workbook. See [Text collation](/compatibility/text-collation).

### Caption filters

Caption filters (`LabelContains`, `LabelBeginsWith`, and authored begins / ends / contains predicates with their negations) use SEARCH-style wildcard matching under the active profile's compare collation.

- Case, width, and kana fold one character at a time.
- `*` matches a run.
- `?` matches one character.
- `~` escapes the next wildcard.

A loaded pivot matches the stored wildcard pattern when it refreshes, and API label filters use the same rule.

## Create a simple summary

This example creates a `Region` / `Product` / `Sales` cache and configures a row hierarchy with a sum anchored at `E1`.

A pivot has one field per cache field, in the cache's order, so a field is addressed by its source name or its position in the cache, and `pivot.setFieldAxis(field, axis)` places it. `cache.refresh()` reads the header row of the source as the field names and every row below it as a record.

The engine writes the projected report into the sheet from the anchor, so `E1` reads `Row Labels`. `pivot.getLayout()` returns the same cells with their kind and depth for host rendering.

`PivotAxis.Row` is `0`, `PivotAxis.Value` is `2`, and `PivotAggregation.Sum` is `0` when a host uses the C ABI directly.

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

The pivot `anchor` is the top-left cell of the report: an A1 cell such as `'E1'`, or a zero-based `{ row: 0, col: 4 }` (Python `CellAddress`). The anchor locates the projected report, which the engine writes into `E1` and the cells around it.

A layout cell's `value` is a native value, and a date label reads as its serial: `numberFormat` tells it is a date.

The cache source is required before saving a newly authored pivot. A cache without it would produce a package Excel offers to repair, so `save()` fails instead. Saving keeps the PivotTable definition and cache for Excel to render and refresh.

## Try it

Pivot a small sales table below. The source rows sit in a read-only `formulon-cell` grid and the same rows are loaded into a pivot cache; choosing a row field, an optional column field and an aggregation rebuilds the pivot and renders the layout cells the engine returns. The result is drawn by the page, not written into the sheet.

<PivotDemo />

## Inspect the projected result

The examples from here on start with a shorter setup: a `Region` / `Sales` cache refreshed from `A1:B3` and a pivot that sums `Sales` by `Region`.

`pivot.getLayout()` / `get_layout()` returns the projected `range` (`null` when there is none) and `cells`. Each cell has these members:

| Member | Holds |
| --- | --- |
| `row`, `col` | The cell's position. |
| `value` | A native value. |
| `kind` | A `PivotCellKind`. |
| `depth` | The depth. |
| `fieldName` | The field name. |
| `numberFormat` | The number format. |
| `expansion` | The expand / collapse button state, below. |

`expansion` is the expand / collapse button Excel draws beside a row or column item label.

| `expansion` | Meaning |
| --- | --- |
| `PivotCellExpansion.Collapsed` (`1`) | The item's inner-field items are hidden. |
| `Expanded` (`0`) | The inner-field items show. |
| `null` | A cell with no button: an innermost-field label, a subtotal, a grand total, a header or a data cell. |

Python reports `PivotCellExpansion.COLLAPSED` / `EXPANDED` / `None`. C reports `fm_pivot_cell_info_t::expansion`, with `FM_PIVOT_CELL_EXPANSION_ABSENT` (`-1`) for no button.

`getLayout()` evaluates the pivot and writes nothing. The engine writes the report into the worksheet cells when the pivot is created or edited. After a cache or record change `pivot.isProjectionPending()` is `true` and the sheet cells are stale until `pivot.project()` or `cache.refresh()` runs. Saving preserves the PivotTable definition and cache for Excel to render and refresh.

<DiagramGrid :regions="[
  { range: 'D1:E4', label: 'range: the projected report, anchored at D1', tone: 'outline' },
  { range: 'D1:E1', label: 'Header: the Row Labels and data-field captions', tone: 'alt' },
  { range: 'D2:D3', label: 'RowLabel: one cell per row item', tone: 'card' },
  { range: 'E2:E3', label: 'Data: the aggregated values', tone: 'card' },
  { range: 'D4:E4', label: 'GrandTotal: the grand-total row', tone: 'alt' }
]" :marks="[
  { cell: 'D2', text: 'East' }, { cell: 'E2', text: '10' },
  { cell: 'D3', text: 'West' }, { cell: 'E3', text: '30' },
  { cell: 'E4', text: '40' }
]" label="The Region / Sales pivot anchored at D1 covers D1:E4. Row 1 holds the Header cells, rows 2 and 3 a RowLabel and a Data cell each, and row 4 the GrandTotal cells." caption="Each region is a PivotCellKind. Every cell here has expansion null: the row labels are innermost-field labels, so Excel draws no button." />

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

## Field names, grid bounds, and recalculation

Field names must resolve to one distinct pivot field. If a name is shared by distinct fields, filter authoring rejects the ambiguous name without mutating the existing filter; value filters also reject an unknown field name at authoring. `GETPIVOTDATA` returns `#REF!` when a field name is ambiguous.

A new pivot must fit within the worksheet grid, and a row or column insert that would push a PivotTable past the grid edge fails with `StatusCode.PreconditionFailed`. An edit that grows a report past the edge leaves it blocked, as described in [When a report is blocked](#blocked-report).

Pivot authoring edits — including cache-record, field, layout, filter, data-field, add, and remove operations — dirty formula cells that depend on pivot results and invalidate derived layout. `GETPIVOTDATA` observes the edited result at the next calculation, which is the next read in Auto calc mode or a `recalc()`. Recreating a removed pivot at its anchor wakes a dependent formula so it can recover on the next calculation.

## When a report is blocked {#blocked-report}

A report needs every cell its layout covers. An edit of a pivot (a field, an item, an option, a filter, a grouping), a `cache.refresh()` or a `pivot.project()` whose report would grow over an occupied cell, or past the sheet edge, is still applied, but the report is not drawn:

- Its old cells are cleared.
- The anchor holds `#SPILL!` and keeps its format.
- The occupant stays as it is.

A value, a `=""` formula, any cell of a merge, a legacy array formula, a data table's result cells, a table, a spill range and another pivot's report all occupy a cell. A cell holding only a format does not, and loses that format when the report is drawn over it.

A `GETPIVOTDATA` formula that reads a blocked report returns `#REF!`.

### Reading a blocked report

`pivot.getSpill()` (Python `get_spill`) returns the report's range, its page-field rows above the anchor included, as the same record `ws.getSpill()` returns at the anchor; the report's other cells read `null` there. `anchor` is the report's anchor cell, below the page-field rows `range` includes.

| Report | Record |
| --- | --- |
| Drawn | `{ anchor, blocked: false, cause: null, range }`, with the range it was last drawn over. |
| Blocked | `{ anchor, blocked: true, cause, range }`, with the range it needs, clipped to the grid when it runs past the sheet edge. |

`cause` is `SpillCause.Occupied`, `SpillCause.Merged` or `SpillCause.BeyondEdge` (Python `OCCUPIED`, `MERGED`, `BEYOND_EDGE`). A range running past the edge is `BeyondEdge` whatever lies inside the grid, and otherwise the first obstruction in row-major order decides.

Saved to XLSX or XLSB, a blocked report keeps its blocked form, so a loaded one is blocked again, its anchor reading `#SPILL!`, and is drawn once the range comes free. `isProjectionPending()` is `false` for a blocked report, and `getLayout()` returns the layout it would draw.

### When the report is drawn again

The report is drawn at the next calculation after the range comes free: the next read under `CalcMode.Auto`, or `wb.recalc()` under `CalcMode.Manual`. A format-only change, such as removing a merge, starts no calculation.

When two reports refreshed together meet, the one growing into the other's current report is blocked. When only their new ranges overlap, the one created first is drawn.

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

### Empty pivots and moving a report

A pivot with no field yet is drawn as Excel's empty placeholder: a bordered frame 3 columns wide and 18 rows high from the anchor, with no values. So `ws.addPivot` fails with `StatusCode.PreconditionFailed`, and creates nothing, when that range is occupied or runs past the sheet edge.

`pivot.setAnchor(cell)` moves a report as Excel's cut and paste does. In the destination, values, formulas, merges, spill cells, and legacy array formulas or data tables lying wholly inside are overwritten, and a table there is deleted. The move fails with `PreconditionFailed`, changing nothing, when the destination:

- covers another pivot
- meets an array formula or data table crossing its edge
- runs past the sheet edge


## Boundaries

- A cache is rebuilt from its worksheet source only when `refresh()` runs. Setting the source, editing the source cells and `project()` do not read it again.
- Inserting or deleting rows, columns or cells anywhere on the sheet of a range source marks the cache's source as edited, and a save then leaves out Excel's `dataSourceClean` flag, as Excel does.
  - For a defined-name source, only a row or column insert or delete that changes the extent of the name marks it.
  - The mark lasts until the next refresh; a load, a cache built through the API and a refresh each start unmarked.
  - A table source, and an edit on another sheet, never mark it.
  - A number, text, boolean, error or blank written into a cell of a range or defined-name source marks it too, including the writes a host makes to sort the source, and so does an AutoFilter set over such a source.
- Refreshing from external data connections is outside Formulon's local calculation model.
- Existing PivotTables can be read, updated, projected, and preserved.
  - PivotTables loaded from `.xlsb` are read into the model like those of an `.xlsx` file. One the reader cannot read stays as stored, so an `.xlsb` save keeps it and an `.xlsx` save leaves it out and counts it in `deferredFeatureCount`.
  - An `.xlsb` save writes an unchanged PivotTable loaded from `.xlsb` as Excel saved it, and one loaded from `.xlsx`, built through the API, edited or refreshed from the model.
  - A PivotTable with a feature the engine does not write to `.xlsb` yet, such as a PivotChart over it, is left out with its cache and the other PivotTables on that cache and counted in `deferredFeatureCount` ([XLSB](/workbook/xlsb)).
  - Keep source-workbook compatibility checks in place when files contain features outside the documented model.

## Read next

- [Sheets, cells and structure](/workbook/operations) — the broader workbook editing surface.
- [File formats](/workbook/file-formats) — PivotTable and PivotCache preservation boundaries.
- [Compatibility non-goals](/compatibility/non-goals) — external connections and local-engine scope.
- [Pivot caches](/workbook/pivot-caches) — worksheet sources, refresh, and building a cache by hand.
- [Configure PivotTable fields](/workbook/pivot-fields) — field placement, filters, grouping, and calculated fields.
