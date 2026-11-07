---
description: 値の読み取り、書式、日付、ピボット、グラフ、生 XML など、よくある作業の短いレシピ集（JavaScript と Python）。
---

# よくある作業

よく使う作業を 8 つのレシピにまとめています。どれも JavaScript と Python の両方のコードがあります。各レシピは単独で読めて、そのレシピで書いた内容だけを読み戻します。ピボットのレシピだけは、既存のピボットから始めます。準備は共通です。`formulon` は `createFormulon()` が返すオブジェクト、`wb` はワークブック、`ws` はその最初のシートです。行と列は 0 始まりで、セルは A1 形式の文字列でも指定できます。

::: code-group

```ts [JavaScript]
import createFormulon from '@libraz/formulon'

const formulon = await createFormulon()
const wb = formulon.Workbook.createDefault()
try {
  const ws = wb.sheet(0)
  // 以下のレシピのコードはここに置く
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

JavaScript のコードは、この `try` ブロックの中に置きます（`import` の行はファイルの先頭へ移します）。Python のコードは `with` ブロックの中に置きます。ファイルに保存される計算方法の設定（`CalcMode`）があっても、エンジンは自動では計算しません。`Auto` でも、再計算は `recalc()` を呼んだときだけです。

## 1. セルをネイティブ値として読む

`getValue` は `kind` 付きの `Value` を返します。`formulon.toNative(value)` を通すと、`null`、数値、真偽値、文字列のいずれかになります。エラー、配列、参照、ラムダの値はそのまま返るので、数式が失敗しうる場合は `kind` を確認してください。Python では `ws["B2"]` か `value.to_python()` でネイティブ値を読めます。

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

## 2. ブロックを読み書きする

`setValues` は、数値、文字列、真偽値、`null` の矩形配列を、指定したセルから書き込みます。`getValues` は範囲を `Value` の行として読み戻します。`=` で始まる文字列は文字列のままです。数式には `setFormula` を使います。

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

## 3. セルの書式を設定する

`setCellFormat(range, patch)` は、範囲内のすべてのセルについて、数値書式、フォント、塗り、罫線、配置、保護を変更します。省略したキーは現在の値のままで、`null`（Python では `None`）を渡すと、クリアできるキーが消えます。色は `"#RRGGBB"` 形式の文字列です。`getCellFormat(cell)` で書式を読み戻せます。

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

## 4. 列全体の書式を設定する

スパン文字列で列や行をまとめて指定できます。`"B"`、`"B:D"`、`"3:5"` の形です。最初と最後の添字を取る行・列の呼び出しはスパン文字列も受け付けます。`setCellFormat` は範囲が列全体のとき列そのものに書式を設定するので、あとからそこに入力したセルにも書式が付きます。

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

## 5. 日付: シリアル値と表示テキスト

日付は数値です。シリアル値は 1899-12-30 からの日数を数えます。`setNumber` でシリアル値を書き込み、セルに日付書式を設定すると、表示されるテキストを `getDisplayText` で読めます。`wb.formatValue(value, code)` は、セルに触れずに任意の値を書式コードで整形します。シリアル値は、`evaluateFormula` で `DATE(...)` を評価すると簡単に得られます。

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

シリアル値はワークブックの日付システム（`getDate1904()`）で決まります。1904 年システムでは、すべての日付が 1,462 日ずれます。

## 6. ピボットテーブルをハンドルで編集する

`ws.pivot(ref)` は、名前またはインデックスで指定したピボットの `Pivot` ハンドルを返し、編集はすべてそのメソッドで行います。フィールドは、`addField` が返したインデックスで指定します。シートのセルには投影されたレポートが入っているので、編集後の結果は `getLayout()` で読めます。ピボットとキャッシュの作成は [PivotTable](/workbook/pivots) にあります。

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

## 7. グラフをハンドルで編集する

`ws.addChart(...)` は `Chart` を返します。既存のグラフは `ws.chart(id)` で取得し、`ws.listCharts()` で一覧できます。編集はハンドルのメソッドで行い、`getData()` は系列を現在のセルの値に対して解決します。オプションの全体は [グラフ](/workbook/charts) を参照してください。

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

## 8. 型付き API で足りないときは生 XML を使う

`<sheetPr>` のタブの色のように、型付きのアクセサがないワークシート要素があります。`*Xml` メソッドは、要素 1 つ分を丸ごと読み書きします。`getSheetPrXml`、`getPageSetupXml`、`getAutoFilterXml` などは要素がなければ `null` を返し、`null` を渡すと要素を削除します。`<sheetPr>` の置き換えは全体の置き換えです。すでに `<sheetPr>` があるシートでは、`getSheetPrXml` が返した内容から始めてください。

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

まず型付きの呼び出しを探してください。たとえば `setPageSetup` は `fitToPage` を書き込むので、`<sheetPr>` の断片は要りません。断片は、名前の正しい整形式の要素でなければならず、エンジンは保存時にそのまま保持します。

各呼び出しの載っている場所は、[WASM API](/api/wasm)、[Python API](/api/python)、[ワークブック操作](/workbook/operations)、[グラフ](/workbook/charts)、[PivotTable](/workbook/pivots) を参照してください。
