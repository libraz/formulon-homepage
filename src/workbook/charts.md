---
description: Read, create, and edit Excel charts in .xlsx and .xlsb workbooks, and resolve each series against current cell values. Formulon does not render charts.
---

# Charts

A chart is a drawing object on a sheet. Formulon reads charts from Excel-saved workbooks, creates new ones from a cell range, edits their typed properties, and resolves their series against the current cell values.

<CellFeatureDemo feature="charts" />

In the sheet above, formulon-cell draws the charts the engine holds. The engine itself does not render charts. Its data and structure API is meant for a viewer, an editor UI, or a script that needs to know what a chart plots. This page covers that engine model. For a browser UI that draws and edits charts, use the [formulon-cell chart guide and demo](/cell/charts).

## What you can do

- Create a chart over a cell range with one call: [Creating a chart](#creating-a-chart).
- Change the plot type, titles, axes, markers and series references: [Editing a chart](#editing-a-chart).
- Set the fill and line of series, points and chart elements: [Paint](#paint).
- Read what a chart plots, resolved against the current cell values: [Reading a chart](#reading-a-chart).
- Address charts on worksheets and chartsheets: [Addressing a chart](#addressing-a-chart).
- Keep chart references in step with structural edits and saves: [Saving and structural edits](#saving-and-structural-edits).

## Example

The example builds a small table, inserts a column chart, restyles it, and reads back the resolved data.

::: code-group

```js run [JavaScript]
import createFormulon, { ChartAxisKind, ChartBarDirection, ChartLegendPosition, ChartPlotType } from '@libraz/formulon'

const formulon = await createFormulon()
using wb = formulon.Workbook.createDefault()
const ws = wb.sheet(0)
const rows = [['Quarter', 'Sales'], ['Q1', 120], ['Q2', 150], ['Q3', 90], ['Q4', 180]]
ws.setValues('A1', rows)

const chart = ws.addChart({
  type: ChartPlotType.Bar,
  barDirection: ChartBarDirection.Column,
  range: 'A1:B5',
  title: 'Sales by quarter',
  legend: ChartLegendPosition.Right,
  anchor: { fromRow: 6, fromCol: 0 },
})

const props = chart.getProperties()
const seriesId = props.plots[0].series[0].seriesId
chart.updateSeries(0, seriesId, { fill: { color: '#2F6FED' } })
chart.updateAxis({ kind: ChartAxisKind.Value }, { title: 'Units', min: 0 })
chart.updatePlot(0, { gapWidthPct: 80 })

const data = chart.getData()
console.log(data.categories.labels, Array.from(data.series[0].values)) // [ 'Q1', 'Q2', 'Q3', 'Q4' ] [ 120, 150, 90, 180 ]
```

```python run [Python]
from formulon import ChartAxisKind, ChartBarDirection, ChartInput, ChartLegendPosition, ChartPlotType, DrawingAnchorInput, Workbook

rows = [['Quarter', 'Sales'], ['Q1', 120], ['Q2', 150], ['Q3', 90], ['Q4', 180]]
with Workbook.create_default() as wb:
    ws = wb[0]
    ws.set_values('A1', rows)

    chart = ws.add_chart(ChartInput(
        type=ChartPlotType.BAR, bar_direction=ChartBarDirection.COLUMN, range='A1:B5',
        title='Sales by quarter', legend=ChartLegendPosition.RIGHT,
        anchor=DrawingAnchorInput(from_row=6, from_col=0),
    ))

    props = chart.get_properties()
    series_id = props.plots[0].series[0].series_id
    chart.update_series(0, series_id, fill={'color': '#2F6FED'})
    chart.update_axis(ChartAxisKind.VALUE, title='Units', min=0)
    chart.update_plot(0, gap_width_pct=80)

    data = chart.get_data()
    print(data.categories.labels, data.series[0].values)  # ['Q1', 'Q2', 'Q3', 'Q4'] [120.0, 150.0, 90.0, 180.0]
```

:::

The C calls are `fm_sheet_add_chart`, `fm_sheet_get_chart`, `fm_sheet_get_chart_data`, `fm_sheet_get_chart_preview`, `fm_sheet_set_chart_type`, `fm_sheet_set_chart_title`, `fm_sheet_set_chart_legend`, `fm_sheet_update_chart_legend`, `fm_sheet_update_chart_axis`, `fm_sheet_update_chart_display`, `fm_sheet_update_chart_series`, `fm_sheet_update_chart_point`, `fm_sheet_update_chart_plot`, `fm_sheet_set_chart_filter`, `fm_sheet_set_chart_source`, `fm_sheet_add_chart_series`, and `fm_sheet_remove_chart_series`. WASM and Native Node expose them as methods of the `Chart` handle (`chart.setTitle`, `chart.getData`), and Python as the snake_case methods of its `Chart` class.

## Addressing a chart

A chart is a `Chart` handle, a subclass of `Drawing`. `ws.addChart` returns one, `ws.chart(id)` looks one up by `objectId` (or by a `Drawing`), and `ws.listCharts()` lists them; the sheet keeps one handle per object, so every lookup of the same chart returns the same object. `ws.listDrawings()` reports every anchored object, charts and pictures included, and a chart is the entry whose `kind` is `DrawingObjectKind.Chart`. Once the chart is removed with `ws.removeDrawing`, every member of its handle but `sheet`, `objectId` and `kind` throws `StatusCode.NotFound`.

Moving, resizing, restacking and snapshotting a chart use the members it shares with pictures: `chart.update({ name, description, hidden, anchor })`, `setZOrder` and `snapshot`, with `ws.restoreDrawing` and `ws.removeDrawing` on the sheet. See [Comments and images](/workbook/comments-images#drawing-anchors).

### Chartsheets

A chartsheet is a sheet whose `ws.kind` is `SheetKind.Chartsheet`. `ws.getChart()` (Python `get_chart()`) returns its chart, the handle `ws.chart(objectId)` gives for it, and `null` on any other sheet or on a chartsheet without a chart.

`SheetKind` also has `Worksheet`, `Dialogsheet`, `Macrosheet` and `Other`. A sheet that is not a worksheet has no cells, and keeps its tab, name and visibility and its part through a save.

A macro sheet loaded from `.xlsx` or `.xlsm` is the exception for formulas: a worksheet formula that refers to it reads the values the file stores there, its own formulas are not loaded or recalculated, and a 3-D span leaves it out.

In C these are `fm_sheet_get_kind` and `fm_sheet_get_chartsheet_chart`.

### Sheet members on a chartsheet

Most `Sheet` members need a worksheet. On any other kind they throw `StatusCode.InvalidArgument` (Python `InvalidArgumentError`, C `FM_STATUS_INVALID_ARGUMENT`) with a message naming the sheet's kind.

`kind`, `getVisibility` and `setVisibility` work on every sheet. A chartsheet also answers what its own part stores: its view, tab color, page setup, margins, header and footer, and its chart through `getChart`. Its lists of worksheet content, such as cells, merges and tables, come back empty.

The setters for what the part stores apply to a chartsheet as follows:

| Setter | On a chartsheet |
| --- | --- |
| [`updateView`](/workbook/presentation#display-state), `setTabColor` | Apply. A colour or a clear set with `setTabColor` is written into the chartsheet's part by a save in both `.xlsx` and `.xlsb` |
| `ooxml.setSheetPrXml` | Applies the `published` and `codeName` attributes and the `<tabColor>` child of `<sheetPr>`, which both formats save; any other attribute or child throws `StatusCode.InvalidArgument` naming it |
| `updatePageMargins`, `updateHeaderFooter`, `updatePageSetup`, `ooxml.setPageMarginsXml`, `ooxml.setHeaderFooterXml`, `ooxml.setPageSetupXml` | Apply; the values survive an `.xlsx` and an `.xlsb` save |
| `updatePageSetup`, `ooxml.setPageSetupXml` with `scalePct`, `fitToWidth`, `fitToHeight` or `fitToPage` | Refused with `StatusCode.InvalidArgument`, because a chartsheet stores only a paper size and an orientation. The message names the field (`Sheet.updatePageSetup patch.scalePct states the scale, which a chartsheet does not store`) |
| `updatePrintOptions`, `ooxml.setPrintOptionsXml` | Throw `StatusCode.InvalidArgument`; print options stay worksheet-only |
| Any other setter for something the part stores | Succeeds only when it restates what the getter reports |

A save writes a chartsheet page setup that states no `orientation` as portrait, in `.xlsx` and `.xlsb`.

### Chartsheet protection

`getChartsheetProtection()` (Python `get_chartsheet_protection()`) returns `allowEditContent`, `allowEditObjects` and the stored password state (`algorithmName`, `hashValue`, `saltValue`, `spinCount`, `legacyPasswordHash`). It returns `null` on a worksheet and on a chartsheet whose part states no protection.

`setChartsheetProtection(protection)` (Python `set_chartsheet_protection()`, C `fm_sheet_set_chartsheet_protection`) replaces it with a record shaped like the one the getter returns. Every key is optional, and an omitted `allowEditContent` or `allowEditObjects` is `false`.

Protection cannot be removed:

| Call | Result |
| --- | --- |
| `null`, or a record that protects nothing (no hash, no legacy password, both flags `true`), on an unprotected chartsheet or one that already has that protection | Does nothing |
| The same call on any other protected chartsheet | Throws `StatusCode.InvalidArgument` (`Chartsheet protection cannot be removed`) |
| `setChartsheetProtection` on a worksheet | Throws `StatusCode.InvalidArgument` |

A worksheet's protection is `getSheetProtection` and `setSheetProtection`, and `getSheetProtection` still refuses a chartsheet.

An `.xlsx` chartsheet with a bare `sheetProtection` element reads with both flags `true`. After an `.xlsb` save the same sheet reads `null`, since that format states protection only through a set flag or a password hash.

### Referencing a chartsheet

A chartsheet is not a reference target:

| Reference | Result |
| --- | --- |
| A typed formula whose cell or range reference names one, such as `=Chart1!A1`, in a cell, defined name, conditional format or data validation | `StatusCode.ParserInvalidReference` |
| A reference that reaches a chartsheet through `INDIRECT`, or one in a formula loaded from a file | `#REF!`; the loaded text is kept |
| `SHEETS` over a 3-D span | Counts every tab between its ends, a chartsheet included |
| Other functions over the span | Read no cells from a chartsheet inside it and raise no error for it |

### Addressing inside a chart

Within a chart, a plot group is addressed by its index in `plots`, a series by its `seriesId` (the `c:idx` value, stable across edits), and an axis by its `id`.

## Reading a chart

### Charts loaded from a file

Charts saved by Excel in `.xlsx` and `.xlsb` files load for typed reads and edits. Saving a workbook refreshes chart caches from the current stored cell values, even when the chart definition is untouched.

A chart loaded from `.xlsb` is edited like an XLSX chart. Only a sheet drawing the reader cannot lift stays retained verbatim, and `ws.addChart` and the edit methods of that sheet's charts throw `StatusCode.IoDrawingUnparseable`. Charts of the extended chart family (`isExtended`) are read-only, and a PivotChart accepts only the edits that do not change its series, such as appearance and title.

| Method of `chart` | Returns |
| --- | --- |
| `getProperties()` | The typed `ChartProperties` |
| `getData()` | `ChartData`: series resolved against the current cell values |
| `getPreview(overrides)` | The same, as if `overrides` were applied; the workbook is unchanged |

`ws.chart(99)` throws `FormulonError` with `StatusCode.NotFound` when the sheet has no object 99, and with `StatusCode.InvalidArgument` when the object is not a chart.

`ChartProperties` carries these fields:

| Field | Meaning |
| --- | --- |
| Name and display | The name, description, title, legend, `blanksAs`, `plotVisibleOnly`, and `axes` |
| `chartArea`, `plotArea` | `ChartAreaPaint` records, `{ fill, line }`, each `null` when the file states none and the chart style draws it |
| `plots` | Each plot has its type, grouping, and per-series references, fill, line, marker, data points and data labels |
| `filter` | The `{ hiddenSeries, hiddenCategories }` the chart filter hides, two empty lists when unfiltered |
| `source` | A `ChartSource` that records the `range` (a `SheetRect`), direction, and header flags the series were split from, or `null` when the series do not share one |

A chart type outside the six creatable kinds, such as radar, stock or surface, is still readable: `ChartPlotType` covers every plot group, and `isExtended`, `isPivotChart` and `onChartsheet` tell the special forms apart.

`data` resolves each series into numbers by Excel's rules:

| Field | Meaning |
| --- | --- |
| `domain` | A `ChartDomain` (`Category` or `Xy`) |
| `categories` | The labels |
| `series` | `values` with one `states` entry per point (`Value`, `Gap` or `Connect`, from `ChartPointState`). Each resolved series also carries `xNumberFormat` (`x_number_format` in Python), the number format of its x values (`null` outside the XY domain; Python `None`) |
| `unresolved` | References that did not resolve |

`getPreview` accepts `range`, `direction`, `headerRow`, `headerColumn`, `blanksAs`, `plotVisibleOnly` and `naAsBlank`, so an editor can show what a different source range would plot before committing it.

## Creating a chart

`ws.addChart(options)` builds a chart over a range and returns the new `Chart` (Python `ws.add_chart(ChartInput(...))`). The `type` is a `ChartPlotType`, one of `Bar`, `Line`, `Area`, `Pie`, `Doughnut` and `Scatter`; any other plot type fails with `StatusCode.InvalidArgument`. A column chart is `Bar` with `barDirection: ChartBarDirection.Column`, which is also the default.

| Option | Meaning |
| --- | --- |
| `type`, `range` | Required. `range` is a `SheetRect` or an A1 range; an unqualified range resolves on the receiving sheet. |
| `barDirection` | A `ChartBarDirection`, `Column` or `Bar`; for the `Bar` type only, and an explicit value with another type throws `TypeError`. |
| `grouping` | `Clustered`, `Stacked`, `PercentStacked` or `Standard`; applies to bar, line and area. |
| `direction` | `Columns`, `Rows` or `Auto`, which follows Excel. |
| `headerRow`, `headerColumn` | Omitted follows Excel's header detection. |
| `title` | Omitted gives Excel's automatic title and `null` gives no title; empty text is rejected with `StatusCode.InvalidArgument`. |
| `legend` | A `ChartLegendPosition`. The default is `Bottom`; `null` (Python `None`) omits the legend. |
| `name`, `description`, `hidden`, `anchor` | The `DrawingPlacementInput` keys, as for `addPicture`, at the top level of the options: object name and alternative text, visibility, and placement. An omitted `anchor.kind` is a two-cell anchor, and a zero `widthEmu` or `heightEmu` means Excel's default frame. |

The new chart has its series caches filled from the cells it reads.

<ChartDemo />

## Editing a chart

Every edit throws `FormulonError` on failure and returns nothing, except `addSeries`, which returns the new series' `seriesId`. All of them are methods of the `Chart` handle.

| Method | Edits |
| --- | --- |
| `setType(plot, type, { barDirection?, grouping? })` | Replaces a plot group's type while keeping each series' references, idx and order. `type` is one of the creatable types above, `barDirection` applies to `Bar` only and `grouping` to bar, line and area. `getProperties().plots[plot]` passes as `type`, `barDirection` and `grouping`. Series colors, lines and point formatting follow Excel's type-change rules. |
| `setTitle(title)` | Accepts title text, `null` to remove the title, or a title object. |
| `updateLegend(patch)` | `patch` is `{ position, overlay, hiddenEntries }`; an omitted key keeps its value, so `{ position: ChartLegendPosition.Right }` leaves `overlay` alone. `hiddenEntries` holds the `c:idx` values of the legend entries to hide, which are independent of the series the chart filter hides. A chart with no legend gets one from the patch, with Excel's defaults (`Right`, `false`, `[]`) for the keys left out. No key can be `null`. Python: `chart.update_legend(position=..., overlay=..., hidden_entries=...)`. |
| `setLegend(legend)` | Replaces the legend with a `ChartLegend` record, such as the one `getProperties().legend` returns, or removes it for `null`. Python: `chart.set_legend(None)`. |
| `updateAxis(axis, patch)` | `axis` is an axis id or `{ kind, plot? }` (a `ChartAxisKind`, plot 0 by default). Visibility, title, `min`, `max`, `majorUnit`, `minorUnit`, `numberFormat`, `sourceLinked`, `majorGridlines`, `minorGridlines`, `position` (a `ChartAxisPosition`), `reversed`, `logBase`, `crosses` with `crossesAt`, and `tickLabelPosition` (a `ChartTickLabelPosition`). |
| `updateDisplay(patch)` | `blanksAs` (a `BlanksAs`: `Zero`, `Gap` or `Span`), `plotVisibleOnly`, and `naAsBlank`: how blanks plot, whether hidden cells are skipped, and whether `#N/A` draws as blank; `style`, the chart style 1 to 48; and `chartArea` and `plotArea`, each `{ fill?, line? }` merged into the area's own paint (see [Paint](#paint)). |
| `updateSeries(plot, seriesId, patch)` | A series' references, fill, line, marker, smoothing and data labels. |
| `updatePoint(plot, seriesId, pointIndex, patch)` | One data point's fill, line and marker, merged into the override. An empty patch changes nothing, and a point whose override ends up empty loses it. |
| `setPoint(plot, seriesId, pointIndex, point)` | Replaces the override with a `ChartPoint` record, or removes it for `null`. |
| `updatePlot(plot, patch)` | `gapWidthPct`, `overlapPct`, `firstSliceAngleDeg`, `varyColors` and `holeSizePct`. |
| `setFilter({ hiddenSeries?, hiddenCategories? })` | Replaces the chart filter; an omitted list hides nothing. The `filter` of `getProperties()` passes as is. |
| `setSource({ range, direction, headerRow?, headerColumn? })` | Rebuilds every series from a new range (a `SheetRect` or an A1 range on the chart's sheet), keeping the chart kind and each series' formatting by index, and clears the filter. |
| `addSeries(plot, patch)` | Appends a series; the patch must set `values` (`y` for a scatter plot). |
| `removeSeries(plot, seriesId)` | Removes a series. |

### Patch rules

In a patch, an `undefined` field means keep and `null` clears a field that has a cleared form:

| Patch | Keys `null` clears |
| --- | --- |
| An axis | `title`, `min`, `max`, `majorUnit`, `minorUnit`, `numberFormat`, `logBase` and `tickLabelPosition` |
| A series | `name`, `categories`, `x`, `fill`, `line`, `marker` and `labels` |
| `updateDisplay` | `blanksAs`, `plotVisibleOnly`, `naAsBlank` and `style` |

`null` on any other key, such as a plot's `varyColors` or the legend's `overlay`, is a `TypeError`, and an empty patch changes nothing.

In Python the patch fields are keyword-only arguments (`chart.update_plot(0, gap_width_pct=80)`) that default to `UNCHANGED`, which means keep. `None` clears the same keys `null` does and raises `TypeError` on any other, so `update_plot`, which has no clearable key, refuses it everywhere. A nested field such as `fill` is a `TypedDict` that follows the same rule.

`chartArea` and `plotArea` refuse `null` themselves; `null` for their `fill` or `line` removes that paint. A field the plot type does not have is rejected, and `holeSizePct` (10 to 90) applies to doughnut plots only.

On an axis:

- A `null` bound makes it automatic.
- A `null` `logBase` makes the axis linear.
- `crosses: ChartAxisCrosses.At` reads `crossesAt`.
- `tickLabelPosition` is a `ChartTickLabelPosition` (`NextTo`, `High`, `Low` or `None`), with `null` restoring the default.

Colours of axes, titles and labels are `'#RRGGBB'` strings or `Color` objects on input and read back as `Color` objects (`argb` is `0xAARRGGBB`), or `null` for no colour. Fill and line colours are described under [Paint](#paint).

### Titles and markers

`setTitle` accepts text, `null`, or `{ kind, text?, formula? }` (`ChartTitle` in Python). Use `ChartTitleKind.Auto` to return the chart to Excel's automatic title. The `title` patch on `updateAxis` accepts the same title object. Marker symbols include `x`, `star`, `plus`, `dot` and `dash`; `picture` markers can be read but cannot be set with a marker patch.

### Series references

`null` for a series' `name`, `categories` or `x` removes that reference. An empty string is rejected with `StatusCode.InvalidArgument` for every series reference.

## Paint {#paint}

A fill is a `ChartFill` (`color`, `transparencyPct`, `none`, `other`) and an outline a `ChartLine`, which adds `widthPt`, `dash`, `headEnd` and `tailEnd`. Series, points, markers, the chart and plot areas and [shapes](/workbook/shapes-sparklines#drawing-shapes) use the same two records. `none` is an explicit no-fill or no-line, and `other` marks paint the record cannot state, such as a gradient, pattern or picture, which is read only and kept on save.

`color` reads as a `DrawingColor`:

| Field | Meaning |
| --- | --- |
| `base` | The colour the file states, a `Color` of kind `Rgb` or `Theme`. |
| `transforms` | The DrawingML colour transforms in document order, each `{ name, value }`: `lumMod`, `lumOff`, `shade`, `tint`, `satMod`, `alpha` and the rest, with `value` in the element's own unit (thousandths of a percent for most) or `null` for an element without one. |
| `resolved` | The opaque colour Excel renders after the transforms, or `null` when a transform is one the engine does not model or lacks its value. |
| `resolvedTransparencyPct` | The transparency Excel renders, as a percentage: the `alpha`, `alphaMod` and `alphaOff` transforms apply in their written order (`alpha` sets the opacity, `alphaMod` scales it and `alphaOff` adds to it, each clamped between opaque and clear). `0` without any of them, and `null` only when `resolved` is `null`. The alpha transforms never change `resolved`. |

On input, `color` takes:

- A `'#RRGGBB'` or `'#AARRGGBB'` string.
- An `Rgb` or `Theme` `Color`.
- `{ base, transforms? }`, with `transforms` as `{ name, value? }`.

Indexed and automatic colours are rejected. A `DrawingColor` read back passes as input, its `resolved` fields ignored.

A `Theme` colour with a non-zero `tint` is shorthand for its `lumMod` and `lumOff` transforms, reads back as them, and cannot sit beside other transforms. An `alpha` transform written beside `transparencyPct` must state the same opacity, otherwise the call throws `StatusCode.InvalidArgument`.

A colour takes at most 64 transforms (`StatusCode.SecurityResourceLimit` beyond). A transform name is a letter followed by letters and digits, at most 32 characters.

`dash` is a `ChartLineDash`: `Solid`, `Dash`, `Dot`, `DashDot`, `SysDot`, `SysDash`, `LgDash`, `LgDashDot`, `LgDashDotDot`, `SysDashDot` and `SysDashDotDot`, and `Other` on a read for a custom dash.

`headEnd` and `tailEnd` are the decorations at a line's start and end, each `{ type, width, length }` with a `ChartLineEndType` (`None`, `Triangle`, `Stealth`, `Diamond`, `Oval`, `Arrow`) and a `ChartLineEndSize` (`Small`, `Medium`, `Large`) width and length. Each is `null` when the end states none and Excel draws it medium. A patch replaces an end whole, so a size it leaves out is dropped, and `null` removes it. Excel draws line ends on open geometry only: lines, connectors and arcs.

Python spells the fields `transparency_pct`, `width_pt`, `head_end`, `tail_end` and `resolved_transparency_pct`, and takes `DrawingColorInput(base, transforms)` with `ColorTransform(name, value)` for a colour with transforms. In C the colour is an `fm_drawing_color_t` inside `fm_chart_fill_t` and `fm_chart_line_t`.

## Saving and structural edits

On save, the series caches are refreshed from the current stored cell values. Saving never recalculates, so a workbook in manual calculation mode writes the values it currently stores.

Inserting or deleting rows and columns, renaming a sheet, and deleting a sheet all rewrite the references inside charts, the same way they rewrite formulas.
