---
description: '行、列、セルの挿入と削除（シフトの規則）、数式が編集に追従する場合と #REF! になる場合、シートの移動、コピー、名前変更、削除を扱います。'
---

# 挿入、削除、移動

シートのレイアウトやシートの順序をプログラムから変え、ワークブック内の数式を Excel と同じように追従させたいときに使います。

## 行と列を挿入・削除する

`insertRows(first, last)` は行 `first` の前に `last - first + 1` 行を挿入します。`deleteRows`、`insertColumns`、`deleteColumns` も同じ閉区間を受け取ります。2 つの位置の代わりに `'3:5'` や `'C:E'` のような文字列でも指定できます。編集位置より下や右を指す参照は移動し、編集位置をまたぐ範囲は伸び縮みします。

::: code-group

```js run [JavaScript]
import createFormulon from '@libraz/formulon'

const formulon = await createFormulon()
const wb = formulon.Workbook.createDefault()
try {
  const ws = wb.sheet(0)
  ws.setValues('A1', [[1], [2], [3]])
  ws.setFormula('C1', '=SUM(A1:A3)')
  ws.setFormula('C2', '=A3*10')

  ws.insertRows(1, 2) // two rows before row index 1
  console.log(ws.getFormula('C1'), ws.getValue('C1')) // =SUM(A1:A5) 6
  console.log(ws.getFormula('C4')) // =A5*10

  ws.deleteRows('2:3') // the two blank rows again
  console.log(ws.getFormula('C1'), ws.getFormula('C2')) // =SUM(A1:A3) =A3*10

  ws.insertColumns('A:A')
  console.log(ws.getFormula('D1')) // =SUM(B1:B3)
} finally {
  wb.dispose()
}
```

```python run [Python]
from formulon import Workbook

with Workbook.create_default() as wb:
    ws = wb[0]
    ws["A1:A3"] = [[1], [2], [3]]
    ws.set_formula("C1", "=SUM(A1:A3)")
    ws.set_formula("C2", "=A3*10")

    ws.insert_rows(1, 2)  # two rows before row index 1
    print(ws.get_formula("C1"), ws["C1"])  # =SUM(A1:A5) 6.0
    print(ws.get_formula("C4"))  # =A5*10

    ws.delete_rows("2:3")  # the two blank rows again
    print(ws.get_formula("C1"), ws.get_formula("C2"))  # =SUM(A1:A3) =A3*10

    ws.insert_columns("A:A")
    print(ws.get_formula("D1"))  # =SUM(B1:B3)
```

:::

挿入した行には上の行の書式と高さが、挿入した列には左の列の書式と幅が引き継がれます。従来の配列ブロック、データテーブル、ピボットテーブルを分断する編集は `StatusCode.PreconditionFailed` を送出し、何も変えません。

## #REF! になる参照を確認する

参照先のセルが削除されると、参照は指す先を失うので `#REF!` になります。空いた位置に詰めて入ってきた別のセルを指すことはありません。範囲は一部でも残っていれば、縮んで残ります。

::: code-group

```js run [JavaScript]
import createFormulon from '@libraz/formulon'

const formulon = await createFormulon()
const wb = formulon.Workbook.createDefault()
try {
  const ws = wb.sheet(0)
  ws.setValues('A1', [[1], [2], [3]])
  ws.setFormula('C1', '=SUM(A1:A3)')
  ws.setFormula('C2', '=A3*10')

  ws.deleteRows(2, 2)
  console.log(ws.getFormula('C1'), ws.getValue('C1')) // =SUM(A1:A2) 3
  console.log(ws.getFormula('C2'), String(ws.getValue('C2'))) // =#REF!*10 #REF!

  ws.deleteColumns(0, 0)
  console.log(ws.getFormula('B1')) // =SUM(#REF!)
} finally {
  wb.dispose()
}
```

```python run [Python]
from formulon import Workbook

with Workbook.create_default() as wb:
    ws = wb[0]
    ws["A1:A3"] = [[1], [2], [3]]
    ws.set_formula("C1", "=SUM(A1:A3)")
    ws.set_formula("C2", "=A3*10")

    ws.delete_rows(2, 2)
    print(ws.get_formula("C1"), ws["C1"])  # =SUM(A1:A2) 3.0
    print(ws.get_formula("C2"), ws["C2"])  # =#REF!*10 #REF!

    ws.delete_columns(0, 0)
    print(ws.get_formula("B1"))  # =SUM(#REF!)
```

:::

数式が参照している行や列を削除して、操作前後の数式を見比べられます。

<StructureDemo />

定義名、条件付き書式、入力規則、テーブル、グラフの系列も同じ規則に従います。セルに合わせて移動とサイズ変更をする画像、グラフ、図形、フォームコントロール、OLE オブジェクトは、削除がそのすべての行、またはすべての列にかかると削除されます（[描画アンカー](/ja/workbook/comments-images#drawing-anchors)）。セルと一緒に移動するほかの要素は [シート・セル・構造](/ja/workbook/operations#structure) に挙げています。

## セルを挿入・削除する

`insertCells(range, shift)` と `deleteCells(range, shift)`（Python は `insert_cells`、`delete_cells`）は、行や列全体ではなくシートの一部を動かします。挿入には `CellShift.Down` と `Right`、削除には `Up` と `Left` を使います。動くのは範囲がかかる帯だけで、縦方向のシフトなら範囲の列、横方向なら範囲の行です。

::: code-group

```js run [JavaScript]
import createFormulon, { CellShift } from '@libraz/formulon'

const formulon = await createFormulon()
const wb = formulon.Workbook.createDefault()
try {
  const ws = wb.sheet(0)
  ws.setValues('A1', [[1, 10], [2, 20], [3, 30]])
  ws.setFormula('D1', '=SUM(A1:A3)')
  ws.setFormula('D2', '=SUM(B1:B3)')

  ws.insertCells('A2', CellShift.Down)
  console.log(JSON.stringify(ws.getValues('A1:B4'))) // [[1,10],[null,20],[2,30],[3,null]]
  console.log(ws.getFormula('D1'), ws.getFormula('D2')) // =SUM(A1:A4) =SUM(B1:B3)

  ws.deleteCells('A1:A2', CellShift.Up)
  console.log(JSON.stringify(ws.getValues('A1:A2')), ws.getFormula('D1')) // [[2],[3]] =SUM(A1:A2)
} finally {
  wb.dispose()
}
```

```python run [Python]
from formulon import CellShift, Workbook

with Workbook.create_default() as wb:
    ws = wb[0]
    ws["A1:B3"] = [[1, 10], [2, 20], [3, 30]]
    ws.set_formula("D1", "=SUM(A1:A3)")
    ws.set_formula("D2", "=SUM(B1:B3)")

    ws.insert_cells("A2", CellShift.DOWN)
    print(ws["A1:B4"])  # [[1.0, 10.0], [None, 20.0], [2.0, 30.0], [3.0, None]]
    print(ws.get_formula("D1"), ws.get_formula("D2"))  # =SUM(A1:A4) =SUM(B1:B3)

    ws.delete_cells("A1:A2", CellShift.UP)
    print(ws["A1:A2"], ws.get_formula("D1"))  # [[2.0], [3.0]] =SUM(A1:A2)
```

:::

参照が移動に追従するのは、帯の内側に収まっているときだけです。帯をまたぐ参照や、列全体・行全体の参照は番地を保ちます。挿入に `Up` や `Left`、削除に `Down` や `Right` を指定すると `StatusCode.InvalidArgument` が送出されます。詳しい規則は [セルの挿入と削除](/ja/workbook/operations#cells-shift) にあります。

## シートを移動、コピー、名前変更、削除する

`wb.copySheet(source, { insertBefore, newName })` はシートを複製してハンドルを返します。`newName` を省くと `Sheet1 (2)` の形式の名前になります。`ws.move(insertBefore)` はシートの位置を変え、`ws.rename(name)` はそのシートを参照するすべての数式を書き換えます。`Sheet` ハンドルは、どの操作のあとも同じシートを指し続けます。シートを削除すると、そのシートへの参照は `#REF!` になります。

::: code-group

```js run [JavaScript]
import createFormulon from '@libraz/formulon'

const formulon = await createFormulon()
const wb = formulon.Workbook.createDefault()
try {
  const summary = wb.sheet(0)
  const data = wb.addSheet('Data')
  data.setValue('A1', 7)
  summary.setFormula('A1', '=Data!A1*2')

  const copy = wb.copySheet('Data', { newName: 'Data 2025' })
  data.move(0)
  console.log(wb.listSheets().map((s) => s.name).join()) // Data,Sheet1,Data 2025
  console.log(data.index, copy.index) // 0 2

  data.rename('Inputs')
  console.log(summary.getFormula('A1'), summary.getValue('A1')) // =Inputs!A1*2 14

  wb.removeSheet('Inputs')
  console.log(summary.getFormula('A1')) // =#REF!A1*2
} finally {
  wb.dispose()
}
```

```python run [Python]
from formulon import Workbook

with Workbook.create_default() as wb:
    summary = wb[0]
    data = wb.add_sheet("Data")
    data["A1"] = 7
    summary.set_formula("A1", "=Data!A1*2")

    copy = wb.copy_sheet("Data", new_name="Data 2025")
    data.move(0)
    print(",".join(s.name for s in wb.list_sheets()))  # Data,Sheet1,Data 2025
    print(data.index, copy.index)  # 0 2

    data.rename("Inputs")
    print(summary.get_formula("A1"), summary["A1"])  # =Inputs!A1*2 14.0

    wb.remove_sheet("Inputs")
    print(summary.get_formula("A1"))  # =#REF!A1*2
```

:::

`insertBefore` は移動前のシートの並びで解釈され、`null`（Python は `None`）を指定すると末尾に追加されます。大文字小文字を区別せずにほかのシートと重なる名前は `StatusCode.AlreadyExists` になります。空の名前、使えない文字を含む名前、31 文字を超える名前は `StatusCode.InvalidSheetName` です。最後の 1 枚のシートを削除しようとすると `StatusCode.PreconditionFailed` が送出されます。

## 次に読むもの

- [シート・セル・構造](/ja/workbook/operations#structure): 構造編集の規則の全体。
- [エラーを処理する](/ja/tasks/errors): 拒否された編集と誤った呼び出しの見分け方。
- [WASM API](/ja/api/wasm#sheets) と [Python API](/ja/api/python#sheets): シートと構造編集のメンバー。
