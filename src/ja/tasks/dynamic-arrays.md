---
description: 'スピルする動的配列数式の書き方、getSpill でのスピル範囲の取得、#SPILL! の衝突への対処、従来の CSE 配列数式の扱いを説明します。'
---

# 動的配列をスピルさせる

`SORT`、`FILTER`、`SEQUENCE` のように複数の値を返す数式を使うとき、またはワークブックに従来の Ctrl+Shift+Enter 配列数式が含まれているときに使います。

## スピルする数式を書く

数式は 1 つのセル（アンカー）に書きます。結果はその下と右のセルに広がり、どのセルも `getValue` と `getValues` で読めます。数式を持つのはアンカーだけで、スピル先のほかのセルに `getFormula` を呼ぶと `null` が返ります。

::: code-group

```js run [JavaScript]
import createFormulon from '@libraz/formulon'

const formulon = await createFormulon()
const wb = formulon.Workbook.createDefault()
try {
  const ws = wb.sheet(0)
  ws.setValues('A1', [[30], [10], [20]])
  ws.setFormula('C1', '=SORT(A1:A3)')

  console.log(JSON.stringify(ws.getValues('C1:C3'))) // [[10],[20],[30]]
  console.log(ws.getFormula('C1')) // =SORT(A1:A3)
  console.log(ws.getFormula('C2')) // null
} finally {
  wb.dispose()
}
```

```python run [Python]
from formulon import Workbook

with Workbook.create_default() as wb:
    ws = wb[0]
    ws["A1:A3"] = [[30], [10], [20]]
    ws.set_formula("C1", "=SORT(A1:A3)")

    print(ws["C1:C3"])  # [[10.0], [20.0], [30.0]]
    print(ws.get_formula("C1"))  # =SORT(A1:A3)
    print(ws.get_formula("C2"))  # None
```

:::

ほかの数式からはスピル演算子 `C1#` で結果全体を参照できます。結果の大きさが変わっても、参照はそれに追従します。

## スピル範囲を調べる

`getSpill(cell)`（Python は `get_spill`）は、アンカーを含むスピル内のどのセルに対してもレコードを返します。`anchor` は数式のセル、`range` は結果が占める矩形で、`blocked` は `false` です。どのスピルにも属さないセルでは `null` を返します。ただしピボットテーブルのレポートの起点のセルでは、[`pivot.getSpill()`](/ja/workbook/pivots#blocked-report) と同じレコードを返します。

::: code-group

```js run [JavaScript]
import createFormulon from '@libraz/formulon'

const formulon = await createFormulon()
const wb = formulon.Workbook.createDefault()
try {
  const ws = wb.sheet(0)
  ws.setValues('A1', [[30], [10], [20]])
  ws.setFormula('C1', '=SORT(A1:A3)')
  ws.setFormula('E1', '=SUM(C1#)')

  const spill = ws.getSpill('C2')
  console.log(spill.blocked) // false
  console.log(JSON.stringify(spill.range)) // {"firstRow":0,"firstCol":2,"lastRow":2,"lastCol":2}
  console.log(ws.getSpill('D1')) // null
  console.log(ws.getValue('E1')) // 60
} finally {
  wb.dispose()
}
```

```python run [Python]
from formulon import Workbook

with Workbook.create_default() as wb:
    ws = wb[0]
    ws["A1:A3"] = [[30], [10], [20]]
    ws.set_formula("C1", "=SORT(A1:A3)")
    ws.set_formula("E1", "=SUM(C1#)")

    spill = ws.get_spill("C2")
    print(spill.blocked)  # False
    print(spill.range)  # CellRect(first_row=0, first_col=2, last_row=2, last_col=2)
    print(ws.get_spill("D1"))  # None
    print(ws["E1"])  # 60.0
```

:::

## #SPILL! の衝突に対処する

スピル先の矩形内のセルに値があると、アンカーは `#SPILL!` を返し、結果は 1 つも書き込まれません。このときアンカーに `getSpill` を呼ぶと `blocked: true` と、結果が埋めるはずだった矩形が返ります。妨げているセルはこの矩形の中にあります。何が妨げているかは `cause` でわかります。

- 結合範囲なら `SpillCause.Merged` です。
- 矩形がシートの端を越えるなら `SpillCause.BeyondEdge` です。このとき `range` はシート内に切り詰められます。
- それ以外は `SpillCause.Occupied` です。

1 セルより大きい結果は、触れる結合範囲があれば妨げられます。数式のセルを左上とする結合範囲も含みます。1 セルだけの結果は、結合範囲の左上のセルにあれば結合セルに表示されます。

そのセルを空にすれば、次の計算で数式は再びスピルします。

::: code-group

```js run [JavaScript]
import createFormulon from '@libraz/formulon'

const formulon = await createFormulon()
const wb = formulon.Workbook.createDefault()
try {
  const ws = wb.sheet(0)
  ws.setValues('A1', [[30], [10], [20]])
  ws.setFormula('C1', '=SORT(A1:A3)')
  ws.setValue('C3', 'note')

  console.log(String(ws.getValue('C1'))) // #SPILL!
  console.log(ws.getSpill('C1').blocked) // true

  ws.setBlank('C3')
  console.log(ws.getValue('C3'), ws.getSpill('C1').blocked) // 30 false
} finally {
  wb.dispose()
}
```

```python run [Python]
from formulon import Workbook

with Workbook.create_default() as wb:
    ws = wb[0]
    ws["A1:A3"] = [[30], [10], [20]]
    ws.set_formula("C1", "=SORT(A1:A3)")
    ws["C3"] = "note"

    print(ws["C1"])  # #SPILL!
    print(ws.get_spill("C1").blocked)  # True

    ws.set_blank("C3")
    print(ws["C3"], ws.get_spill("C1").blocked)  # 30.0 False
```

:::

複数セルの結果は、矩形がワークシートのテーブルに触れる場合も `#SPILL!` になります。ほかのスピルの規則は [動的配列](/ja/workbook/dynamic-arrays#what-to-expect) にまとめています。

## 従来の配列数式を扱う

従来の CSE 配列数式は、固定されたブロック全体に 1 つの数式を入力したものです。`setArrayFormula({ range, formula })`（Python は `set_array_formula(ArrayFormula(...))`）で入力し、`getArrayFormula(cell)` はブロック内のどのセルに対してもブロックと数式を返します。ブロックの左上以外のセルに書き込むと `StatusCode.PreconditionFailed` が送出されます。左上のセルへの書き込みはブロック全体を置き換えるので、ブロックを消すときは左上のセルを空にします。

::: code-group

```js run [JavaScript]
import createFormulon, { StatusCode } from '@libraz/formulon'

const formulon = await createFormulon()
const wb = formulon.Workbook.createDefault()
try {
  const ws = wb.sheet(0)
  ws.setValues('A1', [[1], [2], [3]])
  ws.setArrayFormula({ range: 'C1:C3', formula: '=A1:A3*10' })

  console.log(JSON.stringify(ws.getValues('C1:C3'))) // [[10],[20],[30]]
  console.log(ws.getArrayFormula('C2').formula) // =A1:A3*10
  try {
    ws.setValue('C2', 0)
  } catch (e) {
    console.log(e.code === StatusCode.PreconditionFailed) // true
  }

  ws.setBlank('C1')
  console.log(ws.getArrayFormula('C2'), JSON.stringify(ws.getValues('C1:C3'))) // null [[null],[null],[null]]
} finally {
  wb.dispose()
}
```

```python run [Python]
from formulon import ArrayFormula, FormulonError, StatusCode, Workbook

with Workbook.create_default() as wb:
    ws = wb[0]
    ws["A1:A3"] = [[1], [2], [3]]
    ws.set_array_formula(ArrayFormula(range="C1:C3", formula="=A1:A3*10"))

    print(ws["C1:C3"])  # [[10.0], [20.0], [30.0]]
    print(ws.get_array_formula("C2").formula)  # =A1:A3*10
    try:
        ws["C2"] = 0
    except FormulonError as e:
        print(e.code == StatusCode.PRECONDITION_FAILED)  # True

    ws.set_blank("C1")
    print(ws.get_array_formula("C2"), ws["C1:C3"])  # None [[None], [None], [None]]
```

:::

ブロック内のどのセルに `FORMULATEXT` を使っても、波かっこ付きの数式 `{=A1:A3*10}` が返ります。従来のブロックは結果の大きさが変わっても同じ大きさのままです。結果が小さくなると、届かないセルには `#N/A` が入ります。

## 次に読むもの

- [動的配列](/ja/workbook/dynamic-arrays): スピルの規則、配列サイズの上限、再計算。
- [数式と再計算](/ja/tasks/formulas): 数式の入力と値の読み取り。
- [WASM API](/ja/api/wasm#dependencies) と [Python API](/ja/api/python#dependencies): `getSpill` と配列数式のメンバー。
