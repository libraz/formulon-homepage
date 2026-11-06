---
description: Read, create, and edit Excel charts in .xlsx and .xlsb workbooks, and resolve each series against current cell values. Formulon does not render charts.
---

# Charts

This page covers the engine's chart model. For a browser UI that draws and edits charts, use the [formulon-cell chart guide and demo](/cell/charts).

A chart is a drawing object on a sheet. Formulon reads charts from Excel-saved workbooks, creates new ones from a cell range, edits their typed properties, and resolves their series against the current cell values. It does not render charts; the data and structure API is meant for a viewer, an editor UI, or a script that needs to know what a chart plots.

Charts saved by Excel in `.xlsx` and `.xlsb` files load for typed reads and edits. Saving a workbook refreshes chart caches from the current stored cell values, even when the chart definition is untouched.

A chart loaded from `.xlsb` is edited like an XLSX chart. Only a sheet drawing the reader cannot lift stays retained verbatim, and `addChart` and the edit methods on that sheet throw `StatusCode.IoDrawingUnparseable`. Charts of the extended chart family (`isChartex`) are read-only, and a PivotChart accepts only the edits that do not change its series, such as appearance and title.

## Addressing a chart

A chart is addressed by its `objectId` on the `Sheet` handle that hosts it. `ws.listDrawingObjects()` reports every anchored object; a chart is the entry whose kind is `DrawingObjectKind.Chart`, and its `objectId` is the id every chart method takes. `ws.addChart` returns the id of a new chart.

Moving, resizing, restacking, snapshotting and removing a chart use the drawing methods that also cover pictures: `ws.setDrawingAnchor`, `setDrawingZOrder`, `snapshotDrawing`, `restoreDrawing`, and `removeDrawingObject`. See [Comments and images](/workbook/comments-images#drawing-anchors).

Within a chart, a plot group is addressed by its index in `plots`, a series by its `index` (the `c:idx` value, stable across edits), and an axis by its `id`.

## Reading a chart

| Method | Returns |
| --- | --- |
| `ws.getChart(objectId)` | The typed `Chart`, or `null` when the sheet has no such chart |
| `ws.getChartData(objectId)` | `ChartData`: series resolved against the current cell values; throws `FormulonError` with `StatusCode.NotFound` for an unknown chart; `getChartPreview` and `removeDrawingObject` do the same for an unknown id |
| `ws.getChartPreview(objectId, overrides)` | The same, as if `overrides` were applied; the workbook is unchanged |

`chart` carries the name, description, title, legend, `blanksAs`, `plotVisibleOnly`, `plots`, `axes`, hidden categories, and `source`. `source` records the range, direction, and header flags the series were split from, or is `null` when the series do not share one. Each plot has its type, grouping, and per-series references, fill, line, marker, data points and data labels. A chart type outside the seven creatable kinds, such as radar, stock or surface, is still readable: `ChartPlotType` covers every plot group, and `isChartex`, `isPivotChart` and `onChartsheet` tell the special forms apart.

`data` resolves each series into numbers by Excel's rules. `domain` is `category` or `xy`; `categories` holds the labels, `series` holds `values` with one `states` entry per point (`Value`, `Gap` or `Connect`, from `ChartPointState`), and `unresolved` lists references that did not resolve. Each resolved series also carries `xFormatCode` (`x_format_code` in Python), the number format of its x values. `getChartPreview` accepts `source`, `direction`, `headerRow`, `headerColumn`, `blanksAs`, `plotVisibleOnly` and `naAsBlank`, so an editor can show what a different source range would plot before committing it.

## Creating a chart

`ws.addChart(options)` builds a chart over an A1 rectangle and returns the new `objectId` (Python `ws.add_chart(kind, source, ...)`). The kind is one of the seven creatable `ChartInsertKind` values: `Column`, `Bar`, `Line`, `Area`, `Pie`, `Scatter` and `Doughnut`.

| Option | Meaning |
| --- | --- |
| `kind`, `source` | Required. `source` is sheet-qualified or on `sheet`. |
| `grouping` | `Clustered`, `Stacked`, `PercentStacked` or `Standard`; applies to column, bar, line and area. |
| `direction` | `Columns`, `Rows` or `Auto`, which follows Excel. |
| `headerRow`, `headerColumn` | Omitted follows Excel's header detection. |
| `title` | Omitted gives Excel's automatic title; an empty string gives no title. |
| `legend` | A `ChartLegendPosition`. The default is `Bottom`; `None` omits the legend. |
| `placement` | An `ImageInsertInput` as for `addImage`: `name`, `description` (object name and alternative text), and `anchor`. The default is a two-cell anchor, and a zero `widthEmu` or `heightEmu` means Excel's default frame. |

The new chart has its series caches filled from the cells it reads.

## Editing a chart

Every edit throws `FormulonError` on failure and returns nothing, except `addChartSeries`, which returns the new series' `index`. All of them are methods of the `Sheet` handle.

| Method | Edits |
| --- | --- |
| `setChartType(objectId, plot, kind, grouping?)` | Replaces a plot group's type while keeping each series' references, idx and order. Series colors, lines and point formatting follow Excel's type-change rules. |
| `setChartTitle(objectId, title)` | Accepts title text, `null` to remove the title, or a title object. |
| `setChartLegend(objectId, patch)` | `patch` is `{ position, overlay, hiddenSeries }`; an omitted key keeps its value, so `{ position: ChartLegendPosition.Right }` leaves `overlay` alone. `null` removes the legend. A chart with no legend gets one from the patch, with Excel's defaults (`Right`, `false`, `[]`) for the keys left out. `position` and `hiddenSeries` cannot be `null`. Python: `set_chart_legend(object_id, position=..., overlay=...)` and `set_chart_legend(object_id, None)`. |
| `setChartAxis(objectId, axisId, patch)` | Visibility, title, `min`, `max`, `majorUnit`, `numberFormat`, `majorGridlines`, `reversed`, `logBase`, `crosses` with `crossesAt`, and `tickLabelPosition`. |
| `setChartDisplay(objectId, patch)` | `blanksAs`, `plotVisibleOnly`, and `naAsBlank`: how blanks plot, whether hidden cells are skipped, and whether `#N/A` draws as blank. |
| `setChartSeries(objectId, plot, seriesIndex, patch)` | A series' references, fill, line, marker, smoothing and data labels. |
| `setChartPoint(objectId, plot, seriesIndex, pointIndex, patch)` | One data point's fill, line and marker; `null` clears its formatting. |
| `setChartPlot(objectId, plot, patch)` | `gapWidth`, `overlap`, `firstSliceAngle`, `varyColors` and `holeSize`. |
| `setChartFilter(objectId, hiddenSeries, hiddenCategories)` | Replaces the chart filter. |
| `setChartSource(objectId, { source, direction, headerRow?, headerColumn? })` | Rebuilds every series from a new range, keeping the chart kind and each series' formatting by index, and clears the filter. |
| `addChartSeries(objectId, plot, patch)` | Appends a series; the patch must set `values` (`y` for a scatter plot). |
| `removeChartSeries(objectId, plot, seriesIndex)` | Removes a series. |

In a patch, an `undefined` field means keep and `null` means clear. In Python the patch fields are keyword-only arguments (`ws.set_chart_plot(object_id, 0, gap_width=80)`) that default to `UNCHANGED`, which means keep, and `None` means clear; a nested field such as `fill` is a `TypedDict` that follows the same rule. A field the plot type does not have is rejected, and `holeSize` (10 to 90) applies to doughnut plots only. On an axis, a `null` `logBase` makes the axis linear, `crosses: ChartAxisCrosses.At` reads `crossesAt`, and `tickLabelPosition` is `nextTo`, `low`, `high` or `none`, with `null` restoring the default. Colors are ARGB integers (`0xAARRGGBB`).

`setChartTitle` accepts text, `null`, or `{ kind, text?, formula? }` (`ChartTitle` in Python). Use `ChartTitleKind.Auto` to return the chart to Excel's automatic title. The `title` patch on `setChartAxis` accepts the same title object. Marker symbols include `x`, `star`, `plus`, `dot` and `dash`; `picture` markers can be read but cannot be set with a marker patch.

An empty string for a series' `name`, `categories` or `x` removes that reference; an empty `values`, `y` or `size` is rejected.

## Saving and structural edits

On save, the series caches are refreshed from the current stored cell values. Saving never recalculates, so a workbook in manual calculation mode writes the values it currently stores.

Inserting or deleting rows and columns, renaming a sheet, and deleting a sheet all rewrite the references inside charts, the same way they rewrite formulas.

## Example

The example builds a small table, inserts a column chart, restyles it, and reads back the resolved data.

::: code-group

```js [JavaScript]
import createFormulon, { ChartInsertKind, ChartLegendPosition } from '@libraz/formulon'

const formulon = await createFormulon()
using wb = formulon.Workbook.createDefault()
const ws = wb.sheet(0)
const rows = [['Quarter', 'Sales'], ['Q1', 120], ['Q2', 150], ['Q3', 90], ['Q4', 180]]
ws.setValues('A1', rows)

const objectId = ws.addChart({
  kind: ChartInsertKind.Column,
  source: 'A1:B5',
  title: 'Sales by quarter',
  legend: ChartLegendPosition.Right,
  placement: { anchor: { row: 6, col: 0 } },
})

const chart = ws.getChart(objectId)
const seriesIdx = chart.plots[0].series[0].index
ws.setChartSeries(objectId, 0, seriesIdx, { fill: { color: 0xff2f6fed } })
ws.setChartAxis(objectId, chart.axes[1].id, { title: 'Units', min: 0 })
ws.setChartPlot(objectId, 0, { gapWidth: 80 })

const data = ws.getChartData(objectId)
console.log(data.categories.labels, Array.from(data.series[0].values)) // [ 'Q1', 'Q2', 'Q3', 'Q4' ] [ 120, 150, 90, 180 ]
```

```python [Python]
from formulon import ChartInsertKind, ChartLegendPosition, Workbook

rows = [['Quarter', 'Sales'], ['Q1', 120], ['Q2', 150], ['Q3', 90], ['Q4', 180]]
with Workbook.create_default() as wb:
    ws = wb[0]
    ws.set_values('A1', rows)

    object_id = ws.add_chart(
        ChartInsertKind.COLUMN, 'A1:B5',
        title='Sales by quarter', legend=ChartLegendPosition.RIGHT, row=6, col=0,
    )

    chart = ws.get_chart(object_id)
    series_idx = chart.plots[0].series[0].index
    ws.set_chart_series(object_id, 0, series_idx, fill={'color': 0xFF2F6FED})
    ws.set_chart_axis(object_id, chart.axes[1].id, title='Units', min=0)
    ws.set_chart_plot(object_id, 0, gap_width=80)

    data = ws.get_chart_data(object_id)
    print(data.categories.labels, data.series[0].values)  # ['Q1', 'Q2', 'Q3', 'Q4'] [120.0, 150.0, 90.0, 180.0]
```

:::

The C calls are `fm_sheet_add_chart`, `fm_sheet_get_chart`, `fm_sheet_get_chart_data`, `fm_sheet_get_chart_preview`, `fm_sheet_set_chart_type`, `fm_sheet_set_chart_title`, `fm_sheet_set_chart_legend`, `fm_sheet_set_chart_axis`, `fm_sheet_set_chart_display`, `fm_sheet_set_chart_series`, `fm_sheet_set_chart_point`, `fm_sheet_set_chart_plot`, `fm_sheet_set_chart_filter`, `fm_sheet_set_chart_source`, `fm_sheet_add_chart_series`, and `fm_sheet_remove_chart_series`. WASM and Native Node use the matching camelCase methods; Python uses snake_case.
