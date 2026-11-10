---
description: 'ワークシートのテーブルを作成し、数式で構造化参照を使い、集計行を追加し、行の追加に合わせてサイズを変え、一覧や削除を行う手順です。'
---

# テーブルを使う

レコードの範囲を Excel のテーブルとして扱いたいときに使います。数式からは列を名前で参照でき、テーブルはデータに合わせて広げられます。

## テーブルを作成する

先に見出しとデータを書き込み、それから `ws.addTable({ range, name, columns })`（Python は `add_table(TableInput(...))`）を呼びます。見出し行がある場合、見出しのセルは呼び出し側で書き込み、列名はそのセルから読み取られます。`columns` を指定するときは、見出しのセルと一致させる必要があります。戻り値は `Table` ハンドルです。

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

`table.update({ totalsRow: true })`（Python は `update(totals_row=True)`）は、テーブルの下に 1 行を加え、範囲を 1 行広げます。追加直後の集計行は空で、`setColumnTotals(column, ...)` で列ごとに集計関数かラベルを設定します。組み込みの集計関数は 1xx 番台のコードを使った `SUBTOTAL` として書かれるので、フィルターで非表示になった行は集計から外れます。

::: code-group

```js run [JavaScript]
import createFormulon, { TableTotalsRowFunction } from '@libraz/formulon'

const formulon = await createFormulon()
const wb = formulon.Workbook.createDefault()
try {
  const ws = wb.sheet(0)
  ws.setValues('A1', [['Region', 'Sales'], ['East', 120], ['West', 90]])
  const table = ws.addTable({ range: 'A1:B3', name: 'Sales', columns: ['Region', 'Sales'] })

  table.update({ totalsRow: true })
  table.setColumnTotals(0, { totalsRowLabel: 'Total' })
  table.setColumnTotals(1, { totalsRowFunction: TableTotalsRowFunction.Sum })

  console.log(JSON.stringify(ws.getValues('A4:B4'))) // [["Total",210]]
  console.log(ws.getFormula('B4')) // =SUBTOTAL(109,[Sales])
} finally {
  wb.dispose()
}
```

```python run [Python]
from formulon import TableColumnTotalsInput, TableInput, TableTotalsRowFunction, Workbook

with Workbook.create_default() as wb:
    ws = wb[0]
    ws["A1:B3"] = [["Region", "Sales"], ["East", 120], ["West", 90]]
    table = ws.add_table(TableInput(range="A1:B3", name="Sales", columns=["Region", "Sales"]))

    table.update(totals_row=True)
    table.set_column_totals(0, TableColumnTotalsInput(totals_row_label="Total"))
    table.set_column_totals(1, TableColumnTotalsInput(totals_row_function=TableTotalsRowFunction.SUM))

    print(ws["A4:B4"])  # [['Total', 210.0]]
    print(ws.get_formula("B4"))  # =SUBTOTAL(109,[Sales])
```

:::

集計行を追加するには、テーブルのすぐ下の行が空いている必要があります。空いていなければ `StatusCode.PreconditionFailed` が送出され、何も変わりません。`update({ totalsRow: false })` で集計行を取り除けます。

## テーブルのサイズを変える

テーブルのすぐ下に書き込んでも、テーブルは広がりません。`table.update({ range })` で新しい矩形を指定します。見出し行の位置は変わりません。テーブルの内側に `insertRows` で行を挿入した場合もテーブルは広がります。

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

削除のあとで古い `Table` ハンドルを使うと、すべて `StatusCode.NotFound` になります。テーブルのスタイル、列名の変更、テーブルの AutoFilter は [ワークブック操作](/ja/workbook/operations) で扱っています。

## 次に読むもの

- [ワークブック操作](/ja/workbook/operations): テーブルのすべてのオプション。
- [名前を定義する](/ja/tasks/names): 数式で使えるもう 1 種類の名前。
- [WASM API](/ja/api/wasm#tables) と [Python API](/ja/api/python#tables): テーブルのメンバー。
