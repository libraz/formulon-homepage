---
description: 'ワークシートのテーブルを作成し、数式で構造化参照を使い、集計行を追加し、行の追加に合わせてサイズを変え、一覧や削除を行う手順です。'
---

# テーブルを使う

レコードの範囲を Excel のテーブルとして扱いたいときに使います。数式からは列を名前で参照でき、テーブルはデータに合わせて広げられます。

## テーブルを作成する

先に見出しとデータを書き込み、それから `ws.addTable({ range, name, columns })`（Python は `add_table(TableInput(...))`）を呼びます。戻り値は `Table` ハンドルです。

- 見出し行がある場合、列名は見出しのセルから読み取られます。空の見出しセルにはプロファイルの列を表す語と番号（`Column2`、`列2`）が付きます。
- `columns` を指定するときは、文字が入っている見出しセルと一致させる必要があり、空の見出しセルにはその名前が書き込まれます。
- 見出し行だけの範囲を指定すると、その下に空のデータ行が 1 行加わり、テーブルの列にある埋まったセルは下へ移動します。グリッドの最終行では `StatusCode.PreconditionFailed` が送出されます。

::: code-group

```js run [JavaScript]
import createFormulon from '@libraz/formulon'

const formulon = await createFormulon()
const wb = formulon.Workbook.createDefault()
try {
  const ws = wb.sheet(0)
  ws.setValues('A1', [['Region', 'Sales'], ['East', 120], ['West', 90]])
  const table = ws.addTable({ range: 'A1:B3', name: 'Sales', columns: ['Region', 'Sales'] })

  const props = table.getProperties()
  console.log(table.name, props.headerRow, props.columns.map((c) => c.name).join()) // Sales true Region,Sales
  console.log(table.getStyleOptions().styleName) // TableStyleMedium2
} finally {
  wb.dispose()
}
```

```python run [Python]
from formulon import TableInput, Workbook

with Workbook.create_default() as wb:
    ws = wb[0]
    ws["A1:B3"] = [["Region", "Sales"], ["East", 120], ["West", 90]]
    table = ws.add_table(TableInput(range="A1:B3", name="Sales", columns=["Region", "Sales"]))

    props = table.get_properties()
    print(table.name, props.header_row, ",".join(c.name for c in props.columns))  # Sales True Region,Sales
    print(table.get_style_options().style_name)  # TableStyleMedium2
```

:::

テーブル名は Excel の規則に従います。セル番地に見える名前、空白を含む名前、ほかのテーブルや定義名と重なる名前は使えません。別のテーブル、ピボットテーブル、配列数式と重なる範囲は `StatusCode.PreconditionFailed` で拒否されます。

## 数式からテーブルを参照する

構造化参照はテーブルと列を名前で指します。`Sales[Sales]` は `Sales` 列のデータ部分、`Sales` だけならデータ部分全体です。テーブルが移動したり広がったりすると参照も追従し、テーブル名を変えると参照も書き換わります。
<DiagramGrid :panels="[
  {
    title: '行の指定（集計行あり）',
    regions: [
      { range: 'A1:B4', label: 'Sales[#All]: テーブル全体', tone: 'outline' },
      { range: 'A1:B1', label: 'Sales[#Headers]: 見出し行', tone: 'alt' },
      { range: 'A2:B3', label: 'Sales[#Data]（Sales だけでも可）: データ本体', tone: 'card' },
      { range: 'A4:B4', label: 'Sales[#Totals]: 集計行', tone: 'alt' }
    ],
    marks: [
      { cell: 'A1', text: 'Region' }, { cell: 'B1', text: 'Sales' },
      { cell: 'A2', text: 'East' }, { cell: 'B2', text: '120' },
      { cell: 'A3', text: 'West' }, { cell: 'B3', text: '90' },
      { cell: 'A4', text: 'Total' }, { cell: 'B4', text: '210' }
    ]
  },
  {
    title: '1 列と現在の行',
    regions: [
      { range: 'B2:B3', label: 'Sales[Sales]: Sales 列のデータ', tone: 'card' },
      { range: 'B3', label: 'Sales[@Sales]: 数式がある行の Sales セル（ここでは 3 行目）', tone: 'alt' }
    ],
    marks: [
      { cell: 'A1', text: 'Region' }, { cell: 'B1', text: 'Sales' },
      { cell: 'A2', text: 'East' }, { cell: 'B2', text: '120' },
      { cell: 'A3', text: 'West' }, { cell: 'B3', text: '90' },
      { cell: 'A4', text: 'Total' }, { cell: 'B4', text: '210' }
    ]
  }
]" label="A1:B4 にあるテーブル Sales を 2 つのグリッドで描いた図。1 つ目はテーブル全体、見出し行、データ本体、集計行を示します。2 つ目は Sales 列のデータと、3 行目の数式から見たその行の Sales セルを示します。" caption="Sales[#Totals] は集計行がオフの間、Sales[#Headers] は見出し行がオフの間、#REF! を返します。" />


::: code-group

```js run [JavaScript]
import createFormulon from '@libraz/formulon'

const formulon = await createFormulon()
const wb = formulon.Workbook.createDefault()
try {
  const ws = wb.sheet(0)
  ws.setValues('A1', [['Region', 'Sales'], ['East', 120], ['West', 90]])
  const table = ws.addTable({ range: 'A1:B3', name: 'Sales', columns: ['Region', 'Sales'] })
  ws.setFormula('D1', '=SUM(Sales[Sales])')
  ws.setFormula('D2', '=ROWS(Sales)')
  ws.setFormula('D3', '=XLOOKUP("West",Sales[Region],Sales[Sales])')

  console.log(ws.getValue('D1'), ws.getValue('D2'), ws.getValue('D3')) // 210 2 90

  table.rename('Revenue')
  console.log(ws.getFormula('D1')) // =SUM(Revenue[Sales])
} finally {
  wb.dispose()
}
```

```python run [Python]
from formulon import TableInput, Workbook

with Workbook.create_default() as wb:
    ws = wb[0]
    ws["A1:B3"] = [["Region", "Sales"], ["East", 120], ["West", 90]]
    table = ws.add_table(TableInput(range="A1:B3", name="Sales", columns=["Region", "Sales"]))
    ws.set_formula("D1", "=SUM(Sales[Sales])")
    ws.set_formula("D2", "=ROWS(Sales)")
    ws.set_formula("D3", '=XLOOKUP("West",Sales[Region],Sales[Sales])')

    print(ws["D1"], ws["D2"], ws["D3"])  # 210.0 2.0 90.0

    table.rename("Revenue")
    print(ws.get_formula("D1"))  # =SUM(Revenue[Sales])
```

:::

## 集計行を追加する

`table.update({ totalsRow: true })`（Python は `update(totals_row=True)`）は、テーブルの下に 1 行を加え、範囲を 1 行広げます。

テーブルが初めて集計行を表示するときは、Excel と同じ既定値が入ります。

- 先頭の列にはプロファイルの言語のラベル（`Total`、`集計`）が入ります。
- 最後の列には、データセルがすべて日付でない数値なら `Sum`、そうでなければ `Count` が入ります。
- 1 列だけのテーブルには関数だけが入ります。

組み込みの集計関数は 1xx 番台のコードを使った `SUBTOTAL` として書かれるので、フィルターで非表示になった行は集計から外れます。

列の集計を変えるには、パッチの `columns` を使います。`columns` の `i` 番目の要素が `i` 番目の列に対応し、省略したキーはその列の設定のまま変わりません。集計行をオフにしても各列の設定は残り、もう一度オンにすると元に戻ります。すべての列の設定を消してあれば、戻った集計行は空です。

::: code-group

```js run [JavaScript]
import createFormulon, { TableTotalsRowFunction } from '@libraz/formulon'

const formulon = await createFormulon()
const wb = formulon.Workbook.createDefault()
try {
  const ws = wb.sheet(0)
  ws.setValues('A1', [['Region', 'Sales'], ['East', 120], ['West', 90]])
  const table = ws.addTable({ range: 'A1:B3', name: 'Sales' })

  table.update({ totalsRow: true })
  console.log(JSON.stringify(ws.getValues('A4:B4'))) // [["Total",210]]
  console.log(ws.getFormula('B4')) // =SUBTOTAL(109,[Sales])

  table.update({ columns: [{}, { totalsRowFunction: TableTotalsRowFunction.Average }] })
  table.update({ totalsRow: false })
  table.update({ totalsRow: true })
  console.log(JSON.stringify(ws.getValues('A4:B4'))) // [["Total",105]]
} finally {
  wb.dispose()
}
```

```python run [Python]
from formulon import TableColumnPatch, TableInput, TableTotalsRowFunction, Workbook

with Workbook.create_default() as wb:
    ws = wb[0]
    ws["A1:B3"] = [["Region", "Sales"], ["East", 120], ["West", 90]]
    table = ws.add_table(TableInput(range="A1:B3", name="Sales"))

    table.update(totals_row=True)
    print(ws["A4:B4"])  # [['Total', 210.0]]
    print(ws.get_formula("B4"))  # =SUBTOTAL(109,[Sales])

    table.update(columns=[{}, TableColumnPatch(totals_row_function=TableTotalsRowFunction.AVERAGE)])
    table.update(totals_row=False)
    table.update(totals_row=True)
    print(ws["A4:B4"])  # [['Total', 105.0]]
```

:::

テーブルの列の下にあるセルは、集計行の分だけ 1 行下へ移動します。テーブルの下で、結合、別のテーブル、ピボットテーブル、複数セルの配列数式、データテーブルがそれらの列をまたいでいる場合は何も移動せず、すぐ下の行が空いている必要があります。空いていなければ `StatusCode.PreconditionFailed` が送出され、何も変わりません。

`update({ totalsRow: false })` は集計行を取り除いて下のセルを上へ戻します。下で列をまたぐものがある場合は、行を空にするだけです。

`columns` はテーブルの列数より短くてもかまいません。`{}` を渡した列は変わりません。列数より長い配列は `StatusCode.IndexOutOfRange` になります。設定を消すには `null`（Python は `None`）を指定します。`TableTotalsRowFunction.Custom` には空でない `totalsRowFormula` が必要で、それ以外の関数を指定すると数式は消えます。列名はパッチでは変えられないので、`table.renameColumn` を使います。

集計行のセルに書き込むと、Excel と同じ規則で列の設定が変わります。文字列や数値はラベルになります。列を対象にした `SUBTOTAL` の数式は、コードがエンジン自身の使う 1xx 番台なら、その関数になります。それ以外の数式は（`=5` も含めて）その数式を持つ `Custom` になり、セルを空にすると関数は `None` になります。

## 見出し行をオフ・オンにする {#header-row}

`table.update({ headerRow: false })`（Python は `update(header_row=False)`）は、見出しのセルを書式ごと削除し、テーブルの範囲から先頭の行を外します。

- テーブルの AutoFilter もなくなりますが、列名は残るので、列を指す構造化参照はそのまま使えます。
- 見出し行を指す参照（`Sales[#Headers]`、`Sales[[#Headers],[Sales]]`）は、見出し行がオフの間 `#REF!` になります。
- データ行のないテーブルでは見出し行をオフにできず、`StatusCode.PreconditionFailed` が送出されます。

`update({ headerRow: true })` は列名を書き戻します。データの 1 行上がテーブルの列の範囲で空いていれば、列名はそこに入り、テーブルは上へ広がります。その行が埋まっている場合や、テーブルがシートの先頭行から始まる場合は、`CellShift.Down` を指定した `insertCells` と同じく、テーブルの列が先頭のデータ行から 1 行下へ移動し、空いた行に列名が入ります。

::: code-group

```js run [JavaScript]
import createFormulon from '@libraz/formulon'

const formulon = await createFormulon()
const wb = formulon.Workbook.createDefault()
try {
  const ws = wb.sheet(0)
  ws.setValues('A1', [['Region', 'Sales'], ['East', 120], ['West', 90]])
  const table = ws.addTable({ range: 'A1:B3', name: 'Sales' })
  ws.setFormula('D1', '=Sales[[#Headers],[Sales]]')
  ws.setFormula('D2', '=SUM(Sales[Sales])')

  table.update({ headerRow: false })
  console.log(JSON.stringify(ws.getValues('A1:B1'))) // [[null,null]]
  console.log(ws.getDisplayText('D1').text, ws.getValue('D2')) // #REF! 210

  table.update({ headerRow: true })
  console.log(JSON.stringify(ws.getValues('A1:B1'))) // [["Region","Sales"]]
  console.log(ws.getValue('D1')) // Sales
} finally {
  wb.dispose()
}
```

```python run [Python]
from formulon import TableInput, Workbook

with Workbook.create_default() as wb:
    ws = wb[0]
    ws["A1:B3"] = [["Region", "Sales"], ["East", 120], ["West", 90]]
    table = ws.add_table(TableInput(range="A1:B3", name="Sales"))
    ws.set_formula("D1", "=Sales[[#Headers],[Sales]]")
    ws.set_formula("D2", "=SUM(Sales[Sales])")

    table.update(header_row=False)
    print(ws["A1:B1"])  # [[None, None]]
    print(ws.get_display_text("D1").text, ws["D2"])  # #REF! 210.0

    table.update(header_row=True)
    print(ws["A1:B1"])  # [['Region', 'Sales']]
    print(ws["D1"])  # Sales
```

:::

トグルと `range` を同じパッチで指定すると、先にトグルが見出し行、集計行の順に適用され、そのあとで `range` と `columns` が切り替え後の形に照らして検証されます。`range` の先頭行が切り替え後の先頭行と異なると `StatusCode.InvalidArgument` になります。どこかで拒否されると、パッチは一切適用されません。

## テーブルのサイズを変える

テーブルのすぐ下に書き込んでも、テーブルは広がりません。`table.update({ range })` で新しい矩形を指定します。見出し行の位置は変わりません。下や横のセルをずらしながら行や列を挿入するには、[`insertRows` と `insertColumns`](#insert-rows-and-columns) を使います。

::: code-group

```js run [JavaScript]
import createFormulon from '@libraz/formulon'

const formulon = await createFormulon()
const wb = formulon.Workbook.createDefault()
try {
  const ws = wb.sheet(0)
  ws.setValues('A1', [['Region', 'Sales'], ['East', 120], ['West', 90]])
  const table = ws.addTable({ range: 'A1:B3', name: 'Sales', columns: ['Region', 'Sales'] })
  ws.setFormula('D1', '=SUM(Sales[Sales])')

  ws.setValues('A4', [['North', 50]])
  console.log(ws.getValue('D1')) // 210

  table.update({ range: 'A1:B4' })
  console.log(ws.getValue('D1')) // 260
  console.log(table.getProperties().range.rect.lastRow) // 3
} finally {
  wb.dispose()
}
```

```python run [Python]
from formulon import TableInput, Workbook

with Workbook.create_default() as wb:
    ws = wb[0]
    ws["A1:B3"] = [["Region", "Sales"], ["East", 120], ["West", 90]]
    table = ws.add_table(TableInput(range="A1:B3", name="Sales", columns=["Region", "Sales"]))
    ws.set_formula("D1", "=SUM(Sales[Sales])")

    ws["A4:B4"] = [["North", 50]]
    print(ws["D1"])  # 210.0

    table.update(range="A1:B4")
    print(ws["D1"])  # 260.0
    print(table.get_properties().range.rect.last_row)  # 3
```

:::

## テーブルに行と列を挿入する {#insert-rows-and-columns}

`table.insertRows(first?, last?)`（Python は `insert_rows`）は、Excel のテーブル行の挿入と同じようにデータ行を挿入します。下に動くのはテーブルの列にあるセルだけで、テーブルは挿入した分だけ広がり、構造化参照、AutoFilter、集計行も追従します。`first` と `last` はシートの行番号ではなく、データ行の中での 0 始まりの位置です。引数を省くと 1 行を末尾に追加し、集計行があればその上に入ります。

行を挿入したときにテーブルの範囲と `[#Totals]` の参照がどう変わるかは、[テーブルのデモ](/ja/workbook/tables-autofilter)で確認できます。

::: code-group

```js run [JavaScript]
import createFormulon from '@libraz/formulon'

const formulon = await createFormulon()
const wb = formulon.Workbook.createDefault()
try {
  const ws = wb.sheet(0)
  ws.setValues('A1', [['Region', 'Sales'], ['East', 120], ['West', 90]])
  const table = ws.addTable({ range: 'A1:B3', name: 'Sales' })
  table.update({ totalsRow: true }) // the totals row is row 4
  ws.setFormula('D1', '=SUBTOTAL(109,Sales[Sales])')

  table.insertRows()
  ws.setValues('A4', [['North', 50]])

  const props = table.getProperties()
  console.log(props.totalsRow, props.range.rect.lastRow) // true 4
  console.log(ws.getValue('D1')) // 260
} finally {
  wb.dispose()
}
```

```python run [Python]
from formulon import TableInput, Workbook

with Workbook.create_default() as wb:
    ws = wb[0]
    ws["A1:B3"] = [["Region", "Sales"], ["East", 120], ["West", 90]]
    table = ws.add_table(TableInput(range="A1:B3", name="Sales"))
    table.update(totals_row=True)  # the totals row is row 4
    ws.set_formula("D1", "=SUBTOTAL(109,Sales[Sales])")

    table.insert_rows()
    ws["A4:B4"] = [["North", 50]]

    props = table.get_properties()
    print(props.totals_row, props.range.rect.last_row)  # True 4
    print(ws["D1"])  # 260.0
```

:::

途中に挿入すると挿入位置より下の行が移動し、それらを指していた数式は、A1 形式の番地でも構造化参照でも追従します。テーブルの列の外にあるセルは動きません。

::: code-group

```js run [JavaScript]
import createFormulon from '@libraz/formulon'

const formulon = await createFormulon()
const wb = formulon.Workbook.createDefault()
try {
  const ws = wb.sheet(0)
  ws.setValues('A1', [['Region', 'Sales'], ['East', 120], ['West', 90]])
  const table = ws.addTable({ range: 'A1:B3', name: 'Sales' })
  ws.setFormula('D1', '=SUM(Sales[Sales])')
  ws.setFormula('D2', '=B3')
  ws.setFormula('D3', '=SUM(B2:B3)')

  table.insertRows(1, 2) // two data rows before "West"
  ws.setValues('A3', [['North', 50], ['South', 40]])

  console.log(ws.getFormula('D2'), ws.getValue('D2')) // =B5 90
  console.log(ws.getFormula('D3'), ws.getValue('D3')) // =SUM(B2:B5) 300
  console.log(ws.getValue('D1')) // 300
} finally {
  wb.dispose()
}
```

```python run [Python]
from formulon import TableInput, Workbook

with Workbook.create_default() as wb:
    ws = wb[0]
    ws["A1:B3"] = [["Region", "Sales"], ["East", 120], ["West", 90]]
    table = ws.add_table(TableInput(range="A1:B3", name="Sales"))
    ws.set_formula("D1", "=SUM(Sales[Sales])")
    ws.set_formula("D2", "=B3")
    ws.set_formula("D3", "=SUM(B2:B3)")

    table.insert_rows(1, 2)  # two data rows before "West"
    ws["A3:B4"] = [["North", 50], ["South", 40]]

    print(ws.get_formula("D2"), ws["D2"])  # =B5 90.0
    print(ws.get_formula("D3"), ws["D3"])  # =SUM(B2:B5) 300.0
    print(ws["D1"])  # 300.0
```

:::

新しい行は空白です。例外は計算列で、新しい行にも列の数式が入ります。`update` で列に `calculatedFormula` を指定するとその列は計算列になり、`getProperties().columns[i].calculatedFormula` で読み返せます。新しい 1 行に入力した数式は列全体には広がらないので、Excel の自動入力と同じ動作が必要なら、ホスト側で列の数式を設定します。

::: code-group

```js run [JavaScript]
import createFormulon from '@libraz/formulon'

const formulon = await createFormulon()
const wb = formulon.Workbook.createDefault()
try {
  const ws = wb.sheet(0)
  ws.setValues('A1', [['Item', 'Qty', 'Price', 'Total'], ['Pen', 2, 1.5, null], ['Ink', 1, 4, null]])
  const table = ws.addTable({ range: 'A1:D3', name: 'Orders' })
  table.update({ columns: [{}, {}, {}, { calculatedFormula: '=[@Qty]*[@Price]' }] })
  console.log(ws.getValue('D2'), ws.getValue('D3')) // 3 4

  table.insertRows()
  ws.setValues('A4', [['Pad', 3, 2]])

  console.log(ws.getFormula('D4'), ws.getValue('D4')) // =[@Qty]*[@Price] 6
  console.log(table.getProperties().columns[3].calculatedFormula) // =[@Qty]*[@Price]
} finally {
  wb.dispose()
}
```

```python run [Python]
from formulon import TableColumnPatch, TableInput, Workbook

with Workbook.create_default() as wb:
    ws = wb[0]
    ws["A1:D3"] = [["Item", "Qty", "Price", "Total"], ["Pen", 2, 1.5, None], ["Ink", 1, 4, None]]
    table = ws.add_table(TableInput(range="A1:D3", name="Orders"))
    table.update(columns=[{}, {}, {}, TableColumnPatch(calculated_formula="=[@Qty]*[@Price]")])
    print(ws["D2"], ws["D3"])  # 3.0 4.0

    table.insert_rows()
    ws["A4:C4"] = [["Pad", 3, 2]]

    print(ws.get_formula("D4"), ws["D4"])  # =[@Qty]*[@Price] 6.0
    print(table.get_properties().columns[3].calculated_formula)  # =[@Qty]*[@Price]
```

:::

列の現在の数式と異なる `calculatedFormula` を指定すると、定数も含めてすべてのデータセルに数式が入ります。同じ数式をもう一度指定しても何も変わらないので、列に入力した定数はそのまま残ります。`null`（Python は `None`）を指定すると計算列の指定が外れ、セルの内容はそのまま残ります。

`table.insertColumns(first?, last?)` も同じようにテーブルの列を挿入します。`first` と `last` はテーブルの列の中での位置で、引数を省くと最後の列の後ろに 1 列を追加します。新しい列の名前は左隣の列から決まり（`Q2` なら `Q3`）、決まらなければプロファイルの `Column<N>` になります。名前は見出しのセルにも書き込まれます。

::: code-group

```js run [JavaScript]
import createFormulon from '@libraz/formulon'

const formulon = await createFormulon()
const wb = formulon.Workbook.createDefault()
try {
  const ws = wb.sheet(0)
  ws.setValues('A1', [['Region', 'Sales'], ['East', 120], ['West', 90]])
  const table = ws.addTable({ range: 'A1:B3', name: 'Sales' })
  ws.setFormula('E1', '=SUM(Sales[Sales])')
  ws.setFormula('E2', '=SUM(B2:B3)')

  table.insertColumns(1)
  ws.setValues('B2', [['Q1'], ['Q2']])

  console.log(JSON.stringify(ws.getValues('A1:C1'))) // [["Region","Column1","Sales"]]
  console.log(ws.getFormula('F2'), ws.getValue('F1')) // =SUM(C2:C3) 210
  console.log(table.getProperties().columns.map((c) => c.name).join()) // Region,Column1,Sales
} finally {
  wb.dispose()
}
```

```python run [Python]
from formulon import TableInput, Workbook

with Workbook.create_default() as wb:
    ws = wb[0]
    ws["A1:B3"] = [["Region", "Sales"], ["East", 120], ["West", 90]]
    table = ws.add_table(TableInput(range="A1:B3", name="Sales"))
    ws.set_formula("E1", "=SUM(Sales[Sales])")
    ws.set_formula("E2", "=SUM(B2:B3)")

    table.insert_columns(1)
    ws["B2:B3"] = [["Q1"], ["Q2"]]

    print(ws["A1:C1"])  # [['Region', 'Column1', 'Sales']]
    print(ws.get_formula("F2"), ws["F1"])  # =SUM(C2:C3) 210.0
    print(",".join(c.name for c in table.get_properties().columns))  # Region,Column1,Sales
```

:::

E 列の数式はテーブルの行の右側にあったので、行と一緒に F 列へ移動しています。

挿入が失敗する場合:

| 条件 | 結果 |
| --- | --- |
| `first` が負、またはテーブルの末尾を越える | `StatusCode.IndexOutOfRange`（Python は `IndexOutOfRangeError`） |
| `last` が `first` より前 | `StatusCode.InvalidArgument` |
| `first` なしで `last` を渡す | `TypeError` |
| 小数の位置 | `RangeError`（Python は `TypeError`） |
| 値、配列数式、テーブル自身をシートの最終行より先に押し出す挿入、またはピボットテーブルやデータテーブルを分断する挿入 | `StatusCode.PreconditionFailed`。何も変わりません |

::: code-group

```js run [JavaScript]
import createFormulon, { StatusCode, enumName } from '@libraz/formulon'

const formulon = await createFormulon()
const wb = formulon.Workbook.createDefault()
try {
  const ws = wb.sheet(0)
  ws.setValues('A1', [['Region', 'Sales'], ['East', 120], ['West', 90]])
  const table = ws.addTable({ range: 'A1:B3', name: 'Sales' })

  for (const attempt of [() => table.insertRows(5), () => table.insertRows(1.5)]) {
    try {
      attempt()
    } catch (e) {
      console.log(e instanceof formulon.FormulonError ? enumName(StatusCode, e.code) : e.name)
    }
  }
  console.log(table.getProperties().range.rect.lastRow)
} finally {
  wb.dispose()
}
// IndexOutOfRange
// RangeError
// 2
```

```python run [Python]
from formulon import IndexOutOfRangeError, TableInput, Workbook

with Workbook.create_default() as wb:
    ws = wb[0]
    ws["A1:B3"] = [["Region", "Sales"], ["East", 120], ["West", 90]]
    table = ws.add_table(TableInput(range="A1:B3", name="Sales"))

    for attempt in (lambda: table.insert_rows(5), lambda: table.insert_rows(1.5)):
        try:
            attempt()
        except (IndexOutOfRangeError, TypeError) as e:
            print(type(e).__name__)
    print(table.get_properties().range.rect.last_row)
# IndexOutOfRangeError
# TypeError
# 2
```

:::

テーブルを作成し、見出し行と集計行を切り替え、行を挿入すると、テーブルの範囲と `Sales[[#Totals],[Sales]]` がどう変わるかを確認できます。

<TableDemo />

## テーブルから行を削除する {#delete-rows-from-a-table}

`ws.deleteRows` と `ws.deleteCells` は Excel のテーブルの規則に従います。

| 範囲 | 結果 |
| --- | --- |
| 見出し行を含み、テーブル全体は含まない | `StatusCode.PreconditionFailed` になります |
| テーブル全体を含む | テーブルを削除します |
| すべてのデータ行を含む | 先頭のデータ行が空の状態で残ります |
| 集計行を含む | 集計行をオフにし、各列の集計の設定を消すので、次に `totalsRow: true` にすると既定値がもう一度入ります |

::: code-group

```js run [JavaScript]
import createFormulon, { StatusCode } from '@libraz/formulon'

const formulon = await createFormulon()
const wb = formulon.Workbook.createDefault()
try {
  const ws = wb.sheet(0)
  ws.setValues('A1', [['Region', 'Sales'], ['East', 120], ['West', 90]])
  const table = ws.addTable({ range: 'A1:B3', name: 'Sales' })
  table.update({ totalsRow: true }) // the totals row is row 4

  try {
    ws.deleteRows(0, 1) // the header row and one data row
  } catch (e) {
    console.log(formulon.enumName(StatusCode, e.code)) // PreconditionFailed
  }

  ws.deleteRows(3, 3)
  console.log(table.getProperties().totalsRow) // false

  ws.deleteRows(1, 2)
  console.log(table.getProperties().range.rect.lastRow) // 1
  console.log(JSON.stringify(ws.getValues('A1:B2'))) // [["Region","Sales"],[null,null]]
} finally {
  wb.dispose()
}
```

```python run [Python]
import formulon
from formulon import FormulonError, StatusCode, TableInput, Workbook

with Workbook.create_default() as wb:
    ws = wb[0]
    ws["A1:B3"] = [["Region", "Sales"], ["East", 120], ["West", 90]]
    table = ws.add_table(TableInput(range="A1:B3", name="Sales"))
    table.update(totals_row=True)  # the totals row is row 4

    try:
        ws.delete_rows(0, 1)  # the header row and one data row
    except FormulonError as e:
        print(formulon.enum_name(StatusCode, e.code))  # PRECONDITION_FAILED

    ws.delete_rows(3, 3)
    print(table.get_properties().totals_row)  # False

    ws.delete_rows(1, 2)
    print(table.get_properties().range.rect.last_row)  # 1
    print(ws["A1:B2"])  # [['Region', 'Sales'], [None, None]]
```

:::

## テーブルの一覧、検索、削除

`ws.listTables()` は 1 つのシートのテーブルを返します。テーブル名はワークブック内で一意なので、`wb.table(name)` でどのシートのテーブルでも探せます。`ws.removeTable(ref)` はテーブルの定義だけを削除し、セルは残します。削除したテーブルを参照する数式は構造化参照のまま残り、`#NAME?` に評価されます。

::: code-group

```js run [JavaScript]
import createFormulon from '@libraz/formulon'

const formulon = await createFormulon()
const wb = formulon.Workbook.createDefault()
try {
  const ws = wb.sheet(0)
  ws.setValues('A1', [['Region', 'Sales'], ['East', 120], ['West', 90]])
  ws.addTable({ range: 'A1:B3', name: 'Sales', columns: ['Region', 'Sales'] })
  ws.setFormula('D1', '=SUM(Sales[Sales])')

  console.log(ws.listTables().map((t) => t.name).join()) // Sales
  console.log(wb.table('SALES').name) // Sales

  ws.removeTable('Sales')
  console.log(ws.listTables().length, ws.getValue('B2')) // 0 120
  console.log(String(ws.getValue('D1'))) // #NAME?
} finally {
  wb.dispose()
}
```

```python run [Python]
from formulon import TableInput, Workbook

with Workbook.create_default() as wb:
    ws = wb[0]
    ws["A1:B3"] = [["Region", "Sales"], ["East", 120], ["West", 90]]
    ws.add_table(TableInput(range="A1:B3", name="Sales", columns=["Region", "Sales"]))
    ws.set_formula("D1", "=SUM(Sales[Sales])")

    print(",".join(t.name for t in ws.list_tables()))  # Sales
    print(wb.table("SALES").name)  # Sales

    ws.remove_table("Sales")
    print(len(ws.list_tables()), ws["B2"])  # 0 120.0
    print(ws["D1"])  # #NAME?
```

:::

削除のあとで古い `Table` ハンドルを使うと、すべて `StatusCode.NotFound` になります。テーブルのスタイル、列名の変更、テーブルの AutoFilter は [テーブルと AutoFilter](/ja/workbook/tables-autofilter) で扱っています。

## 次に読むもの

- [テーブルと AutoFilter](/ja/workbook/tables-autofilter): テーブルのすべてのオプション。
- [名前を定義する](/ja/tasks/names): 数式で使えるもう 1 種類の名前。
- [WASM API](/ja/api/wasm#tables) と [Python API](/ja/api/python#tables): テーブルのメンバーと [`Table` ハンドル](/ja/api/wasm#table-handle)（[Python](/ja/api/python#table-handle)）。
