---
description: 'Recipes for common Formulon tasks in JavaScript and Python: native values, whole sheets, dates, pivots, charts, XLSB output, cached values and pandas.'
---

# Common tasks

Recipes for work that comes up often, each with a JavaScript and a Python version. Every block is a complete program: the JavaScript ones are ES modules that need `@libraz/formulon`, the Python ones need `formulon` ([Install](/start/install)). Rows and columns are 0-based, and a cell can be given as an A1 string.

In the default calculation mode (`Auto`) a read computes dirty cells first, so no `recalc()` call sits between a write and a read. [Recalculate a workbook](/start/recalculate) covers the modes.

## Read a cell as a native value

`getValue` returns `null` for a blank cell, a number, a boolean or a string, and an `ExcelError` for an Excel error such as `#DIV/0!`. Python reads a cell with `ws["B2"]` or `ws.get_value("B2")`; numbers come back as `float`. `getTypedValue` returns the tagged `Value` when the kind has to be told apart from the data.

JavaScript:

```js run
import createFormulon from '@libraz/formulon'

const formulon = await createFormulon()
const wb = formulon.Workbook.createDefault()
try {
  const ws = wb.sheet(0)
  ws.setValues('A1', [['Item', 'Qty'], ['Widget', 3]])
  ws.setFormula('C2', '=B2*2')
  ws.setFormula('D2', '=B2/0')

  console.log(ws.getValue('B2')) // 3
  console.log(ws.getValue('C2')) // 6
  console.log(ws.getValue('E9')) // null
  console.log(String(ws.getValue('D2'))) // #DIV/0!
} finally {
  wb.dispose()
}
```

Python:

```python run
from formulon import Workbook

with Workbook.create_default() as wb:
    ws = wb[0]
    ws.set_values("A1", [["Item", "Qty"], ["Widget", 3]])
    ws.set_formula("C2", "=B2*2")
    ws.set_formula("D2", "=B2/0")

    print(ws["B2"])  # 3.0
    print(ws["C2"])  # 6.0
    print(ws["E9"])  # None
    print(ws["D2"])  # #DIV/0!
```

## Read and write a block

`setValues` writes a rectangular array of numbers, strings, booleans and `null` starting at a cell, and `getValues` reads a range back as rows. A string that starts with `=` is entered as a formula; see [Enter text that must stay text](#enter-text-that-must-stay-text).

JavaScript:

```js run
import createFormulon from '@libraz/formulon'

const formulon = await createFormulon()
const wb = formulon.Workbook.createDefault()
try {
  const ws = wb.sheet(0)
  ws.setValues('A1', [
    ['Region', 'Sales'],
    ['East', 120],
    ['West', 90],
  ])
  console.log(JSON.stringify(ws.getValues('A1:B3'))) // [["Region","Sales"],["East",120],["West",90]]
} finally {
  wb.dispose()
}
```

Python:

```python run
from formulon import Workbook

with Workbook.create_default() as wb:
    ws = wb[0]
    ws.set_values("A1", [
        ["Region", "Sales"],
        ["East", 120],
        ["West", 90],
    ])
    print(ws["A1:B3"])  # [['Region', 'Sales'], ['East', 120.0], ['West', 90.0]]
```

## Read a whole sheet

`getUsedRange()` returns the rectangle that holds every cell with a value or a formula, or `null` for an empty sheet. `iterRows(range?)` yields one row of native values at a time and covers the used range when called without an argument, so it suits a sheet of unknown size.

JavaScript:

```js run
import createFormulon from '@libraz/formulon'

const formulon = await createFormulon()
const wb = formulon.Workbook.createDefault()
try {
  const ws = wb.sheet(0)
  ws.setValues('A1', [['Region', 'Sales'], ['East', 120], ['West', 90]])

  const used = ws.getUsedRange()
  console.log(`${used.lastRow} ${used.lastCol}`) // 2 1

  const rows = [...ws.iterRows()]
  console.log(JSON.stringify(rows)) // [["Region","Sales"],["East",120],["West",90]]
} finally {
  wb.dispose()
}
```

Python:

```python run
from formulon import Workbook

with Workbook.create_default() as wb:
    ws = wb[0]
    ws.set_values("A1", [["Region", "Sales"], ["East", 120], ["West", 90]])

    used = ws.get_used_range()
    print(used.last_row, used.last_col)  # 2 1

    rows = list(ws.iter_rows())
    print(rows)  # [['Region', 'Sales'], ['East', 120.0], ['West', 90.0]]
```

## Hand rows to pandas

pandas is not a dependency of Formulon. Produce the rows on the Formulon side, then pass them on. `ws.iter_rows()` yields lists of native values, which is the shape `pandas.DataFrame` takes.

```python run
from formulon import Workbook

with Workbook.create_default() as wb:
    ws = wb[0]
    ws.set_values("A1", [["Region", "Sales"], ["East", 120], ["West", 90]])
    header, *body = ws.iter_rows()

    print(header)  # ['Region', 'Sales']
    print(body)  # [['East', 120.0], ['West', 90.0]]
```

`pandas.DataFrame(body, columns=header)` builds the frame from those two values.

## Enter text that must stay text

A string that starts with `=` passed to `setValue`, `setValues` or `ws[...] =` is a formula, the same as `setFormula`. A string from a user, a CSV or a database goes through `setText` (`set_text`), which always stores text and never reads it as a formula. `+`, `-` and `@` at the start of a string are text on every path.

JavaScript:

```js run
import createFormulon from '@libraz/formulon'

const formulon = await createFormulon()
const wb = formulon.Workbook.createDefault()
try {
  const ws = wb.sheet(0)
  ws.setText('A1', '=SUM(1,2)')
  ws.setValue('A2', '=SUM(1,2)')

  console.log(ws.getValue('A1')) // =SUM(1,2)
  console.log(ws.getValue('A2')) // 3
} finally {
  wb.dispose()
}
```

Python:

```python run
from formulon import Workbook

with Workbook.create_default() as wb:
    ws = wb[0]
    ws.set_text("A1", "=SUM(1,2)")
    ws["A2"] = "=SUM(1,2)"

    print(ws["A1"])  # =SUM(1,2)
    print(ws["A2"])  # 3.0
```

## Report a formula that does not parse

Formula text that does not parse throws `FormulonError` (Python `FormulaSyntaxError`) and changes nothing. `parseError` locates the failure: `start` and `end` are UTF-16 offsets into the text you passed, and `line` and `column` are 1-based. `#NAME?` is for a well-formed formula that names something unknown, so it never signals a syntax error.

JavaScript:

```js run
import createFormulon from '@libraz/formulon'

const formulon = await createFormulon()
const wb = formulon.Workbook.createDefault()
try {
  const ws = wb.sheet(0)
  try {
    ws.setFormula('A1', '=SUM(')
  } catch (e) {
    if (!(e instanceof formulon.FormulonError) || !e.parseError) throw e
    console.log(`${e.parseError.line}:${e.parseError.column}`) // 1:6
  }
} finally {
  wb.dispose()
}
```

Python:

```python run
import formulon

with formulon.Workbook.create_default() as wb:
    ws = wb[0]
    try:
        ws.set_formula("A1", "=SUM(")
    except formulon.FormulaSyntaxError as e:
        print(f"{e.parse_error.line}:{e.parse_error.column}")  # 1:6
```

## Format cells

`updateCellFormat(range, patch)` changes the number format, font, fill, border, alignment and protection of every cell in the range. A key left out keeps its current value, and `null` (Python `None`) clears a key that can be cleared. A colour is a `"#RRGGBB"` string, and `getCellFormat(cell)` reads the format back.

JavaScript:

```js run
import createFormulon, { BorderStyle, HorizontalAlign } from '@libraz/formulon'

const formulon = await createFormulon()
const wb = formulon.Workbook.createDefault()
try {
  const ws = wb.sheet(0)
  ws.setValues('A1', [['Region', 'Sales'], ['East', 120], ['West', 90]])
  ws.updateCellFormat('A1:B1', {
    font: { bold: true, color: '#FFFFFF' },
    fill: { foreground: '#2F6FED' },
    alignment: { horizontal: HorizontalAlign.Center },
    border: { bottom: { style: BorderStyle.Thin, color: '#000000' } },
  })
  ws.updateCellFormat('B2:B3', { numberFormat: '#,##0.00' })

  console.log(ws.getCellFormat('A1').font.bold) // true
  console.log(ws.getDisplayText('B2').text) // 120.00
} finally {
  wb.dispose()
}
```

Python:

```python run
from formulon import BorderStyle, HorizontalAlign, Workbook

with Workbook.create_default() as wb:
    ws = wb[0]
    ws.set_values("A1", [["Region", "Sales"], ["East", 120], ["West", 90]])
    ws.update_cell_format(
        "A1:B1",
        font={"bold": True, "color": "#FFFFFF"},
        fill={"foreground": "#2F6FED"},
        alignment={"horizontal": HorizontalAlign.CENTER},
        border={"bottom": {"style": BorderStyle.THIN, "color": "#000000"}},
    )
    ws.update_cell_format("B2:B3", number_format="#,##0.00")

    print(ws.get_cell_format("A1").font.bold)  # True
    print(ws.get_display_text("B2").text)  # 120.00
```

## Format whole columns and rows

A span string names whole columns or rows: `"B:B"`, `"B:D"`, `"3:5"`. `updateCellFormat` formats the column itself when the range is a whole column, so cells typed there later take the format. The size calls accept the same strings.

JavaScript:

```js run
import createFormulon from '@libraz/formulon'

const formulon = await createFormulon()
const wb = formulon.Workbook.createDefault()
try {
  const ws = wb.sheet(0)
  ws.setColumnWidth('B:D', 12)
  ws.updateCellFormat('D:D', { numberFormat: '0.0%' })
  ws.setRowHeight('1', 24)

  console.log(ws.getCellFormat('D5').numberFormat) // 0.0%
} finally {
  wb.dispose()
}
```

Python:

```python run
from formulon import Workbook

with Workbook.create_default() as wb:
    ws = wb[0]
    ws.set_column_width("B:D", 12)
    ws.update_cell_format("D:D", number_format="0.0%")
    ws.set_row_height("1", 24)

    print(ws.get_cell_format("D5").number_format)  # 0.0%
```

## Read and write dates

A JavaScript `Date` (its local components) and a Python `date`, `datetime` or `time` are stored as serial numbers in the workbook's date system. A cell in the General format also gets a date format, so it displays as a date. `getDate` (Python `get_date`) reads the cell back as a `Date` (`datetime`), and returns `null` (`None`) for an empty cell. `getValue` still gives the serial. `wb.formatValue(value, code)` renders a tagged value under any format code without touching a cell.

JavaScript:

```js run
import createFormulon from '@libraz/formulon'

const formulon = await createFormulon()
const wb = formulon.Workbook.createDefault()
try {
  const ws = wb.sheet(0)
  ws.setValue('A1', new Date(2026, 10, 7, 13, 30))
  ws.updateCellFormat('A1', { numberFormat: 'yyyy-mm-dd' })

  const back = ws.getDate('A1')
  console.log(back.getFullYear(), back.getMonth() + 1, back.getDate(), back.getHours(), back.getMinutes()) // 2026 11 7 13 30
  console.log(ws.getValue('A1')) // 46333.5625
  console.log(ws.getDisplayText('A1').text) // 2026-11-07
  console.log(wb.formatValue(ws.getTypedValue('A1'), 'd mmm yyyy').text) // 7 Nov 2026
} finally {
  wb.dispose()
}
```

Python:

```python run
from datetime import datetime

from formulon import Workbook

with Workbook.create_default() as wb:
    ws = wb[0]
    ws["A1"] = datetime(2026, 11, 7, 13, 30)
    ws.update_cell_format("A1", number_format="yyyy-mm-dd")

    print(ws.get_date("A1"))  # 2026-11-07 13:30:00
    print(ws["A1"])  # 46333.5625
    print(ws.get_display_text("A1").text)  # 2026-11-07
    print(wb.format_value(ws.get_typed_value("A1"), "d mmm yyyy").text)  # 7 Nov 2026
```

The 1904 date system (`getDate1904()`) shifts every serial by 1,462 days; `Date` and `datetime` values follow whichever system the workbook uses.

## Build a PivotTable and read it

A pivot needs a pivot cache and a pivot on a sheet. The cache holds the source fields and records, and `addPivot` places the report at `anchor`. The sheet cells hold the projected report, so `getValues` reads it, and the pivot handle edits it. [PivotTables](/workbook/pivots) covers every option.

JavaScript:

```js run
import createFormulon from '@libraz/formulon'

const formulon = await createFormulon()
const wb = formulon.Workbook.createDefault()
try {
  const ws = wb.sheet(0)
  const data = [['East', 10], ['West', 30], ['East', 5]]
  ws.setValues('A1', [['Region', 'Amount'], ...data])

  const cache = wb.addPivotCache()
  cache.setWorksheetSource({ range: 'A1:B4', sheet: 'Sheet1' })
  cache.addField('Region')
  cache.addField('Amount')
  for (const [region, amount] of data) {
    const record = cache.addRecord()
    cache.setRecordValue(record, 0, region)
    cache.setRecordValue(record, 1, amount)
  }

  const pivot = ws.addPivot({ name: 'ByRegion', cacheId: cache.cacheId, anchor: 'E1' })
  const regionField = pivot.addField({ fieldIndex: 'Region', axis: formulon.PivotAxis.Row })
  const amountField = pivot.addField({ fieldIndex: 'Amount', axis: formulon.PivotAxis.Value })
  pivot.addDataField({
    name: 'Sum of Amount',
    fieldIndex: amountField,
    aggregation: formulon.PivotAggregation.Sum,
  })
  console.log(JSON.stringify(ws.getValues('E1:F4'))) // [["Row Labels","Sum of Amount"],["East",15],["West",30],["Grand Total",45]]

  pivot.updateField(regionField, { sortOrder: formulon.PivotSortOrder.Descending })
  pivot.rename('Sales by region')
  console.log(JSON.stringify(ws.getValues('E2:F3'))) // [["West",30],["East",15]]
  console.log(ws.listPivots().map((p) => p.name).join()) // Sales by region
} finally {
  wb.dispose()
}
```

Python:

```python run
from formulon import (
    PivotAggregation,
    PivotAxis,
    PivotDataFieldInput,
    PivotFieldInput,
    PivotInput,
    PivotSortOrder,
    PivotWorksheetSourceInput,
    Workbook,
)

with Workbook.create_default() as wb:
    ws = wb[0]
    data = [["East", 10], ["West", 30], ["East", 5]]
    ws.set_values("A1", [["Region", "Amount"], *data])

    cache = wb.add_pivot_cache()
    cache.set_worksheet_source(PivotWorksheetSourceInput(range="A1:B4", sheet="Sheet1"))
    cache.add_field("Region")
    cache.add_field("Amount")
    for region, amount in data:
        record = cache.add_record()
        cache.set_record_value(record, 0, region)
        cache.set_record_value(record, 1, amount)

    pivot = ws.add_pivot(PivotInput(name="ByRegion", cache_id=cache.cache_id, anchor="E1"))
    region_field = pivot.add_field(PivotFieldInput(field_index="Region", axis=PivotAxis.ROW))
    amount_field = pivot.add_field(PivotFieldInput(field_index="Amount", axis=PivotAxis.VALUE))
    pivot.add_data_field(
        PivotDataFieldInput(name="Sum of Amount", field_index=amount_field, aggregation=PivotAggregation.SUM)
    )
    print(ws["E1:F4"])  # [['Row Labels', 'Sum of Amount'], ['East', 15.0], ['West', 30.0], ['Grand Total', 45.0]]

    pivot.update_field(region_field, sort_order=PivotSortOrder.DESCENDING)
    pivot.rename("Sales by region")
    print(ws["E2:F3"])  # [['West', 30.0], ['East', 15.0]]
    print(",".join(p.name for p in ws.list_pivots()))  # Sales by region
```

## Add a chart and edit it

`ws.addChart(...)` returns a `Chart` handle; `ws.chart(id)` gets one that already exists, and `ws.listCharts()` lists them. The edits are methods of the handle, and `getData()` resolves the series against the current cell values. See [Charts](/workbook/charts) for every option.

JavaScript:

```js run
import createFormulon, { ChartLegendPosition, ChartPlotType } from '@libraz/formulon'

const formulon = await createFormulon()
const wb = formulon.Workbook.createDefault()
try {
  const ws = wb.sheet(0)
  ws.setValues('A10', [['Quarter', 'Sales'], ['Q1', 120], ['Q2', 150]])
  const chart = ws.addChart({
    type: ChartPlotType.Bar,
    range: 'A10:B12',
    title: 'Sales',
    placement: { anchor: { fromRow: 14, fromCol: 0 } },
  })
  chart.setTitle('Sales by quarter')
  chart.updateLegend({ position: ChartLegendPosition.Right })
  chart.updatePlot(0, { gapWidthPct: 80 })

  console.log(JSON.stringify(Array.from(chart.getData().series[0].values))) // [120,150]
  console.log(ws.chart(chart.objectId) === chart) // true
} finally {
  wb.dispose()
}
```

Python:

```python run
from formulon import ChartInsertInput, ChartLegendPosition, ChartPlotType, DrawingAnchorInput, DrawingPlacementInput, Workbook

with Workbook.create_default() as wb:
    ws = wb[0]
    ws.set_values("A10", [["Quarter", "Sales"], ["Q1", 120], ["Q2", 150]])
    chart = ws.add_chart(ChartInsertInput(
        type=ChartPlotType.BAR, range="A10:B12", title="Sales",
        placement=DrawingPlacementInput(anchor=DrawingAnchorInput(from_row=14, from_col=0)),
    ))
    chart.set_title("Sales by quarter")
    chart.update_legend(position=ChartLegendPosition.RIGHT)
    chart.update_plot(0, gap_width_pct=80)

    print(chart.get_data().series[0].values)  # [120.0, 150.0]
    print(ws.chart(chart.object_id) is chart)  # True
```

## Save as XLSB

`save(WorkbookFormat.Xlsb)` returns the workbook as XLSB bytes in JavaScript. In Python the extension of the path decides: `.xlsx` and `.xlsb` are accepted, and any other extension raises an error unless `format=` is given.

JavaScript:

```js run
import { readFile, writeFile } from 'node:fs/promises'
import createFormulon, { WorkbookFormat } from '@libraz/formulon'

const formulon = await createFormulon()
const wb = formulon.Workbook.createDefault()
try {
  wb.sheet(0).setValue('A1', 42)
  await writeFile('book.xlsb', wb.save(WorkbookFormat.Xlsb))
} finally {
  wb.dispose()
}

const back = formulon.Workbook.load(await readFile('book.xlsb'))
try {
  console.log(back.sheet(0).getValue('A1')) // 42
} finally {
  back.dispose()
}
```

Python:

```python run
from formulon import Workbook

with Workbook.create_default() as wb:
    wb[0]["A1"] = 42
    wb.save("book.xlsb")

with Workbook.load("book.xlsb") as back:
    print(back[0]["A1"])  # 42.0
```

## Read the values a file carries without recalculating

Loading a file marks its formulas dirty, so the first read or `save` recomputes them. To read the values stored in the file, switch to manual calculation right after loading: a read then returns the cached value, or `null` where the file has none. `setCalcOnSave(false)` makes `save` write the cached values unchanged, which keeps a file that was last calculated by Excel exactly as it was.

JavaScript:

```js run
import { readFile, writeFile } from 'node:fs/promises'
import createFormulon, { CalcMode } from '@libraz/formulon'

const formulon = await createFormulon()
const seed = formulon.Workbook.createDefault()
try {
  const ws = seed.sheet(0)
  ws.setValue('A1', 2)
  ws.setFormula('B1', '=A1*10')
  await writeFile('cached.xlsx', seed.save())
} finally {
  seed.dispose()
}

const wb = formulon.Workbook.load(await readFile('cached.xlsx'))
try {
  wb.setCalcMode(CalcMode.Manual)
  wb.setCalcOnSave(false)
  const ws = wb.sheet(0)
  ws.setValue('A1', 3)

  console.log(ws.getValue('B1')) // 20
  await writeFile('unchanged.xlsx', wb.save())
} finally {
  wb.dispose()
}
```

Python:

```python run
from formulon import CalcMode, Workbook

with Workbook.create_default() as seed:
    seed[0]["A1"] = 2
    seed[0].set_formula("B1", "=A1*10")
    seed.save("cached.xlsx")

with Workbook.load("cached.xlsx") as wb:
    wb.set_calc_mode(CalcMode.MANUAL)
    wb.set_calc_on_save(False)
    ws = wb[0]
    ws["A1"] = 3

    print(ws["B1"])  # 20.0
    wb.save("unchanged.xlsx")
```

`recalc()` computes the dirty cells at the moment you choose, in either mode.

For where each call is documented, see the [WASM API](/api/wasm), the [Python API](/api/python), [Workbook operations](/workbook/operations), [Charts](/workbook/charts) and [PivotTables](/workbook/pivots).
