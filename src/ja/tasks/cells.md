---
description: 'セルの値を読み書きする手順です。ネイティブ値、ブロック、シート全体、日付、文字列のまま残す入力、表示形式と表示文字列、pandas への受け渡しを扱います。'
---

# 値を読み書きする

プログラムのデータでセルを埋めるときや、シートから結果を読み出すときに使います。行と列は 0 始まりで、セルを受け取る呼び出しはすべて A1 形式の文字列も受け付けます。

## セルをネイティブ値として読む

`getValue` は、空白セルなら `null`、それ以外は数値、真偽値、文字列を返します。`#DIV/0!` などの Excel エラーは `ExcelError` で返ります。Python では `ws["B2"]` か `ws.get_value("B2")` で読み、数値は `float` です。既定の計算モードでは読み取りの前に再計算待ちのセルが計算されるので、書き込みと読み取りの間に `recalc()` は要りません。

::: code-group

```js run [JavaScript]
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

```python run [Python]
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

:::

種別まで区別したいとき、たとえば空白セルと空文字列を見分けたいときは、タグ付きの `Value` を返す `getTypedValue`（Python は `get_typed_value`）を使います。ネイティブ値とタグ付きの値の対応は [API の規約](/ja/guides/api-conventions#native-values-and-typed-values) にあります。

## ブロックを読み書きする

`setValues` は、数値、文字列、真偽値、`null` の矩形配列をあるセルから書き込みます。`getValues` は範囲を行の配列として読み戻します。Python では `ws["A1:B3"]` で同じ行のリストを読み書きできます。

::: code-group

```js run [JavaScript]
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

```python run [Python]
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

:::

配列の中で `=` から始まる文字列は数式として入力されます。[文字列のまま入力する](#keep-text-as-text) を参照してください。

## シート全体を読む

`getUsedRange()` は、値か数式を持つセルをすべて囲む矩形を返します。空のシートでは `null` です。`iterRows(range?)` はネイティブ値の行を 1 行ずつ返し、引数を省くと使用範囲全体を対象にします。大きさの分からないシートに向いています。

::: code-group

```js run [JavaScript]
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

```python run [Python]
from formulon import Workbook

with Workbook.create_default() as wb:
    ws = wb[0]
    ws.set_values("A1", [["Region", "Sales"], ["East", 120], ["West", 90]])

    used = ws.get_used_range()
    print(used.last_row, used.last_col)  # 2 1

    rows = list(ws.iter_rows())
    print(rows)  # [['Region', 'Sales'], ['East', 120.0], ['West', 90.0]]
```

:::

値を持つセルだけを並べるなら `listCells`、大きな範囲をカーソルで少しずつ読むなら `getCellsInRange` を使います。4 種類の読み取りの違いは [ワークブック操作](/ja/workbook/operations#inspect-a-range) で比べています。

## データ処理ライブラリに行を渡す

Formulon はデータフレームのライブラリに依存しません。行は Formulon 側で作って渡します。`iterRows` の最初の行が見出しで、残りがレコードです。Python では、この 2 つのリストがそのまま `pandas.DataFrame(body, columns=header)` の引数になります。

::: code-group

```js run [JavaScript]
import createFormulon from '@libraz/formulon'

const formulon = await createFormulon()
const wb = formulon.Workbook.createDefault()
try {
  const ws = wb.sheet(0)
  ws.setValues('A1', [['Region', 'Sales'], ['East', 120], ['West', 90]])
  const [header, ...body] = ws.iterRows()
  const records = body.map((row) => Object.fromEntries(header.map((key, i) => [key, row[i]])))

  console.log(JSON.stringify(records)) // [{"Region":"East","Sales":120},{"Region":"West","Sales":90}]
} finally {
  wb.dispose()
}
```

```python run [Python]
from formulon import Workbook

with Workbook.create_default() as wb:
    ws = wb[0]
    ws.set_values("A1", [["Region", "Sales"], ["East", 120], ["West", 90]])
    header, *body = ws.iter_rows()

    print(header)  # ['Region', 'Sales']
    print(body)  # [['East', 120.0], ['West', 90.0]]
```

:::

## 文字列のまま入力する {#keep-text-as-text}

`setValue`、`setValues`、`ws[...] =` に渡した `=` で始まる文字列は、`setFormula` と同じく数式になります。ユーザーの入力や CSV ファイル、データベースから来た文字列は `setText`（Python は `set_text`）で書き込みます。`setText` は常に文字列として保存し、数式としては読みません。先頭が `+`、`-`、`@` の文字列は、どの経路でも文字列です。

::: code-group

```js run [JavaScript]
import createFormulon from '@libraz/formulon'

const formulon = await createFormulon()
const wb = formulon.Workbook.createDefault()
try {
  const ws = wb.sheet(0)
  ws.setText('A1', '=SUM(1,2)')
  ws.setValue('A2', '=SUM(1,2)')
  ws.setText('A3', '00123')

  console.log(ws.getValue('A1')) // =SUM(1,2)
  console.log(ws.getValue('A2')) // 3
  console.log(ws.getValue('A3')) // 00123
} finally {
  wb.dispose()
}
```

```python run [Python]
from formulon import Workbook

with Workbook.create_default() as wb:
    ws = wb[0]
    ws.set_text("A1", "=SUM(1,2)")
    ws["A2"] = "=SUM(1,2)"
    ws.set_text("A3", "00123")

    print(ws["A1"])  # =SUM(1,2)
    print(ws["A2"])  # 3.0
    print(ws["A3"])  # 00123
```

:::

## 日付を読み書きする

JavaScript の `Date`（ローカル時刻の各要素）と Python の `date`、`datetime`、`time` は、ワークブックの日付システムのシリアル値として保存されます。表示形式が「標準」のセルには日付の表示形式も付くので、日付として表示されます。`getDate`（Python は `get_date`）はセルを `Date`（`datetime`）として読み戻し、空のセルでは `null`（`None`）を返します。日付は表示形式の付いた数値なので、`getValue` が返すのはシリアル値のままです。

::: code-group

```js run [JavaScript]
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
} finally {
  wb.dispose()
}
```

```python run [Python]
from datetime import datetime

from formulon import Workbook

with Workbook.create_default() as wb:
    ws = wb[0]
    ws["A1"] = datetime(2026, 11, 7, 13, 30)
    ws.update_cell_format("A1", number_format="yyyy-mm-dd")

    print(ws.get_date("A1"))  # 2026-11-07 13:30:00
    print(ws["A1"])  # 46333.5625
    print(ws.get_display_text("A1").text)  # 2026-11-07
```

:::

1904 年日付システム（`getDate1904()`）では、すべてのシリアル値が 1,462 日ずれます。`Date` と `datetime` の値は、ワークブックが使っているほうのシステムに従います。細かい規則は [API の規約](/ja/guides/api-conventions#dates) にあります。

## 表示形式を設定して表示文字列を読む

`updateCellFormat(range, { numberFormat })`（Python は `update_cell_format(range, number_format=...)`）は、範囲内のすべてのセルに書式コードを設定します。`"D:D"` のような列全体の範囲を渡すと列そのものに書式が付き、あとから入力したセルにも適用されます。`getDisplayText(cell).text` は Excel が表示するとおりの文字列を返し、`wb.formatValue(value, code)` はセルを変えずに値を任意の書式コードで整形します。

::: code-group

```js run [JavaScript]
import createFormulon from '@libraz/formulon'

const formulon = await createFormulon()
const wb = formulon.Workbook.createDefault()
try {
  const ws = wb.sheet(0)
  ws.setValues('A1', [[1234.5, 0.125]])
  ws.updateCellFormat('A1', { numberFormat: '#,##0.00' })
  ws.updateCellFormat('B:B', { numberFormat: '0.0%' })
  ws.setValue('B2', 0.5)

  console.log(ws.getDisplayText('A1').text) // 1,234.50
  console.log(ws.getDisplayText('B1').text) // 12.5%
  console.log(ws.getDisplayText('B2').text) // 50.0%
  console.log(ws.getCellFormat('B9').numberFormat) // 0.0%
  console.log(wb.formatValue(1234.5, '0.0E+00').text) // 1.2E+03
} finally {
  wb.dispose()
}
```

```python run [Python]
from formulon import Workbook

with Workbook.create_default() as wb:
    ws = wb[0]
    ws["A1:B1"] = [[1234.5, 0.125]]
    ws.update_cell_format("A1", number_format="#,##0.00")
    ws.update_cell_format("B:B", number_format="0.0%")
    ws["B2"] = 0.5

    print(ws.get_display_text("A1").text)  # 1,234.50
    print(ws.get_display_text("B1").text)  # 12.5%
    print(ws.get_display_text("B2").text)  # 50.0%
    print(ws.get_cell_format("B9").number_format)  # 0.0%
    print(wb.format_value(1234.5, "0.0E+00").text)  # 1.2E+03
```

:::

書式のほかの項目も同じパッチで設定できます。次の節で扱います。

## セルの書式を設定する {#format-cells}

同じ `updateCellFormat(range, patch)` で、範囲内のすべてのセルのフォント、塗りつぶし、罫線、配置、保護も変えられます。省いたキーは現在の値を保ち、`null`（Python は `None`）を渡すと、消せるキーの設定を消します。色は `"#RRGGBB"` 形式の文字列で指定し、`getCellFormat(cell)` で書式を読み戻せます。

::: code-group

```js run [JavaScript]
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

```python run [Python]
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

:::

同じ書式は 1 つのスタイルレコードを共有するので、多くのセルに書式を付けてもスタイルテーブルは増えません。名前付きセルスタイルとスタイルレコードの層は [ワークブック操作](/ja/workbook/operations#layout-styles-and-metadata) で扱っています。

## 列全体・行全体のサイズと書式を設定する

`"B:B"`、`"B:D"`、`"3:5"` のような文字列で列全体や行全体を指定できます。`setColumnWidth`（単位は文字数）と `setRowHeight`（単位はポイント）は、この文字列か 2 つの位置を受け取ります。範囲が列全体か行全体なら `updateCellFormat` は列や行そのものに書式を付けるので、あとからそこに入力したセルにも書式が適用されます。

::: code-group

```js run [JavaScript]
import createFormulon from '@libraz/formulon'

const formulon = await createFormulon()
const wb = formulon.Workbook.createDefault()
try {
  const ws = wb.sheet(0)
  ws.setColumnWidth('B:D', 12)
  ws.setRowHeight('1', 24)
  ws.updateCellFormat('D:D', { numberFormat: '0.0%' })
  ws.updateCellFormat('1:1', { font: { bold: true } })
  ws.setValue('D5', 0.25)

  console.log(ws.getCellFormat('D5').numberFormat) // 0.0%
  console.log(ws.getDisplayText('D5').text) // 25.0%
  console.log(ws.getCellFormat('F1').font.bold) // true
} finally {
  wb.dispose()
}
```

```python run [Python]
from formulon import Workbook

with Workbook.create_default() as wb:
    ws = wb[0]
    ws.set_column_width("B:D", 12)
    ws.set_row_height("1", 24)
    ws.update_cell_format("D:D", number_format="0.0%")
    ws.update_cell_format("1:1", font={"bold": True})
    ws["D5"] = 0.25

    print(ws.get_cell_format("D5").number_format)  # 0.0%
    print(ws.get_display_text("D5").text)  # 25.0%
    print(ws.get_cell_format("F1").font.bold)  # True
```

:::

`resetColumnWidth` と `resetRowHeight` で既定のサイズに戻せます。幅と高さの単位は [表示、ジオメトリ、ページ分割](/ja/workbook/presentation) で説明しています。

## 次に読むもの

- [数式と再計算](/ja/tasks/formulas): 数式、計算モード、表示文字列。
- [API の規約](/ja/guides/api-conventions): ネイティブ値、範囲、部分更新。
- [WASM API](/ja/api/wasm#a1) と [Python API](/ja/api/python#a1): ブロック単位の読み書きのメンバー。
