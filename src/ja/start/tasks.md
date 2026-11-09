---
description: 値の読み取り、シート全体の取得、日付、ピボット、グラフ、XLSB 保存、キャッシュ値、pandas への受け渡しなど、よくある作業のレシピ集（JavaScript と Python）。
---

# よくある作業

よく使う作業のレシピ集です。どれも JavaScript と Python の両方のコードがあります。コードはすべて、そのまま実行できる完全なプログラムです。JavaScript は ES モジュールで `@libraz/formulon` を、Python は `formulon` を使います（[インストール](/ja/start/install) を参照してください）。行と列は 0 始まりで、セルは A1 形式の文字列でも指定できます。

計算モードが既定の `Auto` のとき、読み取りの前に再計算待ちのセルが計算されます。書き込みと読み取りの間に `recalc()` を呼ぶ必要はありません。計算モードについては [ワークブックを再計算する](/ja/start/recalculate) を参照してください。

## セルをネイティブ値として読む

`getValue` は、空白なら `null`、それ以外は数値、真偽値、文字列を返します。Excel のエラー（`#DIV/0!` など）は `ExcelError` で返ります。Python では `ws["B2"]` または `ws.get_value("B2")` で読み、数値は `float` です。種別まで区別したいときは、タグ付きの `Value` を返す `getTypedValue` を使います。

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

## ブロックを読み書きする

`setValues` は、数値、文字列、真偽値、`null` の矩形配列をセルから書き込み、`getValues` は範囲を行の配列として読み戻します。`=` で始まる文字列は数式として入力されます。詳しくは [文字列をそのまま文字として入力する](#enter-text-that-must-stay-text) を参照してください。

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

## シート全体を読む

`getUsedRange()` は、値か数式を持つセルをすべて含む矩形を返します。空のシートでは `null` です。`iterRows(range?)` は、ネイティブ値の行を 1 行ずつ返します。引数なしなら使用範囲全体を対象にするので、大きさが分からないシートに向いています。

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

## pandas に行を渡す

pandas は Formulon の依存パッケージではありません。Formulon 側で行を作り、それを渡します。`ws.iter_rows()` はネイティブ値のリストを返し、これは `pandas.DataFrame` が受け取る形です。

```python run
from formulon import Workbook

with Workbook.create_default() as wb:
    ws = wb[0]
    ws.set_values("A1", [["Region", "Sales"], ["East", 120], ["West", 90]])
    header, *body = ws.iter_rows()

    print(header)  # ['Region', 'Sales']
    print(body)  # [['East', 120.0], ['West', 90.0]]
```

`pandas.DataFrame(body, columns=header)` で、この 2 つの値からデータフレームを作れます。

## 文字列をそのまま文字として入力する {#enter-text-that-must-stay-text}

`setValue`、`setValues`、`ws[...] =` に渡した、`=` で始まる文字列は数式です。`setFormula` と同じ扱いになります。ユーザー入力、CSV、データベースから来た文字列は `setText`（Python は `set_text`）に渡します。`setText` は常に文字列として保存し、数式としては解釈しません。先頭の `+`、`-`、`@` は、どの経路でも文字列です。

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

## 構文エラーの数式を報告する

構文として読めない数式を渡すと、`FormulonError`（Python は `FormulaSyntaxError`）が投げられ、ワークブックは変わりません。`parseError` が失敗の位置を示します。`start` と `end` は渡したテキストの UTF-16 オフセット、`line` と `column` は 1 始まりです。`#NAME?` は、構文は正しいが未知の名前を参照している数式に使われます。構文エラーを表す値ではありません。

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

## セルの書式を設定する

`updateCellFormat(range, patch)` は、範囲内のすべてのセルの表示形式、フォント、塗りつぶし、罫線、配置、保護を変更します。省略したキーは現在の値を保ち、`null`（Python は `None`）は消去できるキーを消去します。色は `"#RRGGBB"` 形式の文字列で、`getCellFormat(cell)` で書式を読み戻せます。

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

## 列全体と行全体の書式を設定する

`"B:B"`、`"B:D"`、`"3:5"` のようなスパン文字列で、列全体や行全体を指定できます。範囲が列全体のとき、`updateCellFormat` は列そのものに書式を設定するので、あとからそこに入力したセルにも書式が付きます。サイズを変更する呼び出しも同じ文字列を受け取ります。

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

## 日付を読み書きする

JavaScript の `Date`（ローカルの各成分を使います）と Python の `date`、`datetime`、`time` は、ワークブックの日付システムに従ったシリアル値として保存されます。標準書式のセルには日付の表示形式も付くので、日付として表示されます。`getDate`（Python は `get_date`）はセルを `Date`（`datetime`）として読み戻し、空のセルでは `null`（`None`）を返します。`getValue` が返すのはシリアル値のままです。`wb.formatValue(value, code)` は、セルに触れずに、タグ付きの値を任意の書式コードで整形します。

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

1904 年日付システム（`getDate1904()`）では、すべてのシリアル値が 1,462 日ずれます。`Date` と `datetime` の値は、ワークブックが使うほうの日付システムに従います。

## ピボットテーブルを作って読む

ピボットには、ピボットキャッシュと、シート上のピボットが必要です。キャッシュは元データのフィールドとレコードを持ち、`addPivot` は `anchor` の位置にレポートを配置します。シートのセルには投影されたレポートが入るので、`getValues` で読めます。編集にはピボットのハンドルを使います。すべてのオプションは [ピボットテーブル](/ja/workbook/pivots) を参照してください。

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

## グラフを追加して編集する

`ws.addChart(...)` は `Chart` ハンドルを返します。既存のグラフは `ws.chart(id)` で取得し、`ws.listCharts()` で一覧できます。編集はハンドルのメソッドで行い、`getData()` は系列を現在のセルの値で解決します。すべてのオプションは [グラフ](/ja/workbook/charts) を参照してください。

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

## XLSB で保存する

JavaScript では `save(WorkbookFormat.Xlsb)` が XLSB のバイト列を返します。Python ではパスの拡張子で形式が決まります。`.xlsx` と `.xlsb` を受け付け、それ以外の拡張子は `format=` を指定しない限りエラーになります。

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

## ファイルが持つ値を再計算せずに読む {#read-the-values-a-file-carries-without-recalculating}

ファイルを読み込むと数式は再計算待ちになり、最初の読み取りか `save` で再計算されます。ファイルに保存されている値をそのまま読むには、読み込み直後に手動計算へ切り替えます。すると読み取りはキャッシュ値を返し、ファイルに値がなければ `null` を返します。`setCalcOnSave(false)` を併用すると、`save` はキャッシュ値を変えずに書き出します。最後に Excel が計算したファイルを、そのまま保つ用途に向いています。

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

`recalc()` は、どちらのモードでも、再計算待ちのセルを好きなタイミングで計算します。

各呼び出しの解説先は、[WASM API](/ja/api/wasm)、[Python API](/ja/api/python)、[ワークブック操作](/ja/workbook/operations)、[グラフ](/ja/workbook/charts)、[ピボットテーブル](/ja/workbook/pivots) です。
