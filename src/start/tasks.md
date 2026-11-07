---
description: 'Recipes for common Formulon tasks in JavaScript and Python: native values, blocks, cell formats, dates, pivots, charts, and raw XML.'
---

# Common tasks

Eight recipes for work that comes up often, each with a JavaScript and a Python version. Each recipe stands alone and reads back only what it wrote, except the pivot recipe, which starts from a pivot that already exists. They share one setup: `formulon` is the object `createFormulon()` resolved to, `wb` is a workbook, and `ws` is its first sheet. Rows and columns are 0-based, and a cell can be given as an A1 string.

::: code-group

```ts [JavaScript]
import createFormulon from '@libraz/formulon'

const formulon = await createFormulon()
const wb = formulon.Workbook.createDefault()
try {
  const ws = wb.sheet(0)
  // the recipe snippets below go here
} finally {
  wb.dispose()
}
```

```python [Python]
import formulon
from formulon import Workbook

with Workbook.create_default() as wb:
    ws = wb[0]
```

:::

The JavaScript snippets below belong inside that `try` block, and `import` lines move to the top of the file. The Python snippets belong inside the `with` block. The calculation mode saved in a file (`CalcMode`) does not make the engine calculate on its own: it recalculates only when `recalc()` is called, `Auto` included.

## 1. Read a cell as a native value

`getValue` returns a `Value` tagged with its `kind`. `formulon.toNative(value)` turns it into `null`, a number, a boolean or a string; an error, array, reference or lambda value is returned unchanged, so test `kind` when a formula can fail. Python reads a cell natively with `ws["B2"]` or `value.to_python()`.

::: code-group

```ts [JavaScript]
ws.setValues('A1', [['Item', 'Qty'], ['Widget', 3]])
ws.setFormula('C2', '=B2*2')
wb.recalc()

console.log(formulon.toNative(ws.getValue('B2'))) // 3
console.log(formulon.toNative(ws.getValue('C2'))) // 6
console.log(formulon.toNative(ws.getValue('E9'))) // null (blank)
```

```python [Python]
ws.set_values("A1", [["Item", "Qty"], ["Widget", 3]])
ws.set_formula("C2", "=B2*2")
wb.recalc()

print(ws["B2"])  # 3.0
print(ws.get_value("C2").to_python())  # 6.0
print(ws["E9"])  # None (blank)
```

:::

## 2. Read and write a block

`setValues` writes a rectangular array of numbers, strings, booleans and `null` starting at a cell. `getValues` reads a range back as rows of `Value`. A string that starts with `=` stays text; use `setFormula` for formulas.

::: code-group

```ts [JavaScript]
ws.setValues('A1', [
  ['Region', 'Sales'],
  ['East', 120],
  ['West', 90],
])
const rows = ws.getValues('A1:B3').map((row) => row.map((v) => formulon.toNative(v)))
console.log(rows) // [ [ 'Region', 'Sales' ], [ 'East', 120 ], [ 'West', 90 ] ]
```

```python [Python]
ws.set_values("A1", [
    ["Region", "Sales"],
    ["East", 120],
    ["West", 90],
])
rows = [[v.to_python() for v in row] for row in ws.get_values("A1:B3")]
print(rows)  # [['Region', 'Sales'], ['East', 120.0], ['West', 90.0]]
```

:::

## 3. Format cells

`setCellFormat(range, patch)` changes the number format, font, fill, border, alignment and protection of every cell in the range. A key left out keeps its current value, and `null` (Python `None`) clears a key that can be cleared. Colors are `"#RRGGBB"` strings, and `getCellFormat(cell)` reads the format back.

::: code-group

```ts [JavaScript]
import { BorderStyle, HorizontalAlign } from '@libraz/formulon'

ws.setValues('A1', [['Region', 'Sales'], ['East', 120], ['West', 90]])
ws.setCellFormat('A1:B1', {
  font: { bold: true, color: '#FFFFFF' },
  fill: { fg: '#2F6FED' },
  alignment: { horizontal: HorizontalAlign.Center },
  border: { bottom: { style: BorderStyle.Thin, color: '#000000' } },
})
ws.setCellFormat('B2:B3', { numberFormat: '#,##0.00' })

console.log(ws.getCellFormat('A1').font.bold) // true
console.log(ws.getDisplayText('B2').text) // 120.00
```

```python [Python]
from formulon import BorderStyle, HorizontalAlign

ws.set_values("A1", [["Region", "Sales"], ["East", 120], ["West", 90]])
ws.set_cell_format(
    "A1:B1",
    font={"bold": True, "color": "#FFFFFF"},
    fill={"fg": "#2F6FED"},
    alignment={"horizontal": HorizontalAlign.CENTER},
    border={"bottom": {"style": BorderStyle.THIN, "color": "#000000"}},
)
ws.set_cell_format("B2:B3", number_format="#,##0.00")

print(ws.get_cell_format("A1").font.bold)  # True
print(ws.get_display_text("B2").text)  # 120.00
```

:::

## 4. Format whole columns

A span string names whole columns or rows: `"B"`, `"B:D"`, `"3:5"`. The row and column calls that take a first and last index accept one, and `setCellFormat` formats the column itself when the range is a whole column, so cells typed there later take the format.

::: code-group

```ts [JavaScript]
ws.setColumnWidth('B:D', 12)
ws.setCellFormat('D:D', { numberFormat: '0.0%' })
ws.setRowHeight('1', 24)

console.log(ws.getCellFormat('D5').numberFormat) // 0.0%
```

```python [Python]
ws.set_column_width("B:D", 12)
ws.set_cell_format("D:D", number_format="0.0%")
ws.set_row_height("1", 24)

print(ws.get_cell_format("D5").number_format)  # 0.0%
```

:::

## 5. Dates: serials and display text

A date is a number: the serial counts days from 1899-12-30. Write the serial with `setNumber`, give the cell a date format, and read the shown text from `getDisplayText`. `wb.formatValue(value, code)` renders any value under a format code without touching a cell. `DATE(...)` through `evaluateFormula` is an easy way to get a serial.

::: code-group

```ts [JavaScript]
const serial = formulon.toNative(formulon.evaluateFormula('=DATE(2026,11,7)')) // 46333
ws.setNumber('C2', serial)
ws.setCellFormat('C2', { numberFormat: 'yyyy-mm-dd' })

console.log(ws.getDisplayText('C2').text) // 2026-11-07
console.log(wb.formatValue(ws.getValue('C2'), 'd mmm yyyy').text) // 7 Nov 2026
```

```python [Python]
serial = formulon.evaluate_formula("=DATE(2026,11,7)").to_python()  # 46333.0
ws.set_number("C2", serial)
ws.set_cell_format("C2", number_format="yyyy-mm-dd")

print(ws.get_display_text("C2").text)  # 2026-11-07
print(wb.format_value(ws.get_value("C2"), "d mmm yyyy").text)  # 7 Nov 2026
```

:::

The serial depends on the workbook's date system (`getDate1904()`); the 1904 system shifts every date by 1,462 days.

## 6. Edit a PivotTable through its handle

`ws.pivot(ref)` returns the `Pivot` handle of a pivot given by name or index, and every edit is a method of it. Fields are addressed by the index `addField` returned. The sheet cells hold the projected report, so `getLayout()` reads the result after an edit. Creating a pivot and its cache is covered in [PivotTables](/workbook/pivots).

::: code-group

```ts [JavaScript]
import { PivotReportLayout, PivotSortOrder } from '@libraz/formulon'

const pivot = ws.pivot('SalesSummary')
pivot.setFieldSort(0, PivotSortOrder.Descending) // field 0 is Region
pivot.setGrandTotals({ rows: false })
pivot.setReportLayout(PivotReportLayout.Tabular)
pivot.rename('Sales by region')

console.log(ws.listPivots().map((p) => p.name)) // [ 'Sales by region' ]
console.log(pivot.getGrandTotals()) // { rows: false, columns: true }
```

```python [Python]
from formulon import PivotReportLayout, PivotSortOrder

pivot = ws.pivot("SalesSummary")
pivot.set_field_sort(0, PivotSortOrder.DESCENDING)  # field 0 is Region
pivot.set_grand_totals(rows=False)
pivot.set_report_layout(PivotReportLayout.TABULAR)
pivot.rename("Sales by region")

print([p.name for p in ws.list_pivots()])  # ['Sales by region']
print(pivot.get_grand_totals())  # PivotGrandTotals(rows=False, columns=True)
```

:::

## 7. Edit a chart through its handle

`ws.addChart(...)` returns a `Chart`; `ws.chart(id)` gets one that already exists, and `ws.listCharts()` lists them. The edits are methods of the handle, and `getData()` resolves the series against the current cell values. See [Charts](/workbook/charts) for every option.

::: code-group

```ts [JavaScript]
import { ChartInsertKind, ChartLegendPosition } from '@libraz/formulon'

ws.setValues('A10', [['Quarter', 'Sales'], ['Q1', 120], ['Q2', 150]])
const chart = ws.addChart({
  kind: ChartInsertKind.Column,
  source: 'A10:B12',
  title: 'Sales',
  placement: { anchor: { row: 14, col: 0 } },
})
chart.setTitle('Sales by quarter')
chart.setLegend({ position: ChartLegendPosition.Right })
chart.setPlot(0, { gapWidth: 80 })

console.log(Array.from(chart.getData().series[0].values)) // [ 120, 150 ]
console.log(ws.chart(chart.objectId) === chart) // true
```

```python [Python]
from formulon import ChartInsertKind, ChartLegendPosition, DrawingAnchor

ws.set_values("A10", [["Quarter", "Sales"], ["Q1", 120], ["Q2", 150]])
chart = ws.add_chart(
    ChartInsertKind.COLUMN, "A10:B12", title="Sales", anchor=DrawingAnchor(row=14, col=0),
)
chart.set_title("Sales by quarter")
chart.set_legend(position=ChartLegendPosition.RIGHT)
chart.set_plot(0, gap_width=80)

print(chart.get_data().series[0].values)  # [120.0, 150.0]
print(ws.chart(chart.object_id) is chart)  # True
```

:::

## 8. Use raw XML when the typed API stops

Some worksheet elements have no typed accessor, such as the tab color in `<sheetPr>`. The `*Xml` methods read and replace one complete element: `getSheetPrXml`, `getPageSetupXml`, `getAutoFilterXml` and their siblings return `null` when the element is absent, and `null` removes it. Replacing `<sheetPr>` replaces all of it, so start from what `getSheetPrXml` returned when the sheet already has one.

::: code-group

```ts [JavaScript]
console.log(ws.getSheetPrXml()) // null
ws.setSheetPrXml('<sheetPr><tabColor rgb="FF2F6FED"/></sheetPr>')
console.log(ws.getSheetPrXml()) // <sheetPr><tabColor rgb="FF2F6FED"/></sheetPr>
```

```python [Python]
print(ws.get_sheet_pr_xml())  # None
ws.set_sheet_pr_xml('<sheetPr><tabColor rgb="FF2F6FED"/></sheetPr>')
print(ws.get_sheet_pr_xml())  # <sheetPr><tabColor rgb="FF2F6FED"/></sheetPr>
```

:::

Reach for a typed call first. `setPageSetup` writes `fitToPage`, for example, so it never needs the `<sheetPr>` fragment. The fragment must be a well-formed element of the right name, and the engine keeps it verbatim on save.

For where each call is documented, see the [WASM API](/api/wasm), the [Python API](/api/python), [Workbook operations](/workbook/operations), [Charts](/workbook/charts) and [PivotTables](/workbook/pivots).
