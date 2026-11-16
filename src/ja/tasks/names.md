---
description: 'ワークブック単位とシート単位の定義名を作り、数式で使い、コメントと非表示を設定し、置き換えや削除を行う手順です。名前の大文字小文字の扱いも説明します。'
---

# 名前を定義する

Excel の名前の管理と同じように、定数、範囲、計算をセル番地ではなく名前で数式から参照したいときに使います。

## ワークブック全体で使う名前を定義する

`wb.setDefinedName({ name, formula })`（Python は `set_defined_name(DefinedNameInput(...))`）で名前を 1 つ書き込みます。数式には参照、定数、任意の数式を指定でき、先頭の `=` はあってもなくても構いません。`scope` を省くと、どのシートからも使える名前になります。

::: code-group

```js run [JavaScript]
import createFormulon from '@libraz/formulon'

const formulon = await createFormulon()
const wb = formulon.Workbook.createDefault()
try {
  const ws = wb.sheet(0)
  ws.setValues('A1', [[10], [20], [30]])
  wb.setDefinedName({ name: 'Sales', formula: 'Sheet1!$A$1:$A$3' })
  wb.setDefinedName({ name: 'TaxRate', formula: '0.1' })
  ws.setFormula('B1', '=SUM(Sales)*(1+TaxRate)')

  console.log(ws.getValue('B1')) // 66
  console.log(wb.getDefinedName('Sales').formula) // =Sheet1!$A$1:$A$3
} finally {
  wb.dispose()
}
```

```python run [Python]
from formulon import DefinedNameInput, Workbook

with Workbook.create_default() as wb:
    ws = wb[0]
    ws["A1:A3"] = [[10], [20], [30]]
    wb.set_defined_name(DefinedNameInput("Sales", "Sheet1!$A$1:$A$3"))
    wb.set_defined_name(DefinedNameInput("TaxRate", "0.1"))
    ws.set_formula("B1", "=SUM(Sales)*(1+TaxRate)")

    print(ws["B1"])  # 66.0
    print(wb.get_defined_name("Sales").formula)  # =Sheet1!$A$1:$A$3
```

:::

名前は Excel の規則に従います。`A1` のようにセル番地に見える名前や、空白を含む名前は `StatusCode.InvalidArgument` で拒否されます。

## 1 つのシートだけで使う名前を定義する

`scope`（シートの位置、シート名、`Sheet` のいずれか）を指定すると、名前はそのシートのローカルな名前になります。2 つのシートが同じ名前を別の数式で持つことができ、各シートの数式は自分のシートの名前を読みます。別のシートからローカルな名前を使うには、`Sheet1!Rate` のようにシート名で修飾します。

::: code-group

```js run [JavaScript]
import createFormulon from '@libraz/formulon'

const formulon = await createFormulon()
const wb = formulon.Workbook.createDefault()
try {
  const east = wb.sheet(0)
  const west = wb.addSheet('West')
  wb.setDefinedName({ name: 'Rate', formula: '0.1', scope: east })
  wb.setDefinedName({ name: 'Rate', formula: '0.2', scope: 'West' })
  east.setFormula('A1', '=Rate')
  west.setFormula('A1', '=Rate')
  west.setFormula('A2', '=Sheet1!Rate')

  console.log(east.getValue('A1'), west.getValue('A1'), west.getValue('A2')) // 0.1 0.2 0.1
  console.log(wb.getDefinedName('Rate')) // null
  console.log(wb.getDefinedName('Rate', 'West').scope) // 1
} finally {
  wb.dispose()
}
```

```python run [Python]
from formulon import DefinedNameInput, Workbook

with Workbook.create_default() as wb:
    east = wb[0]
    west = wb.add_sheet("West")
    wb.set_defined_name(DefinedNameInput("Rate", "0.1", scope=east))
    wb.set_defined_name(DefinedNameInput("Rate", "0.2", scope="West"))
    east.set_formula("A1", "=Rate")
    west.set_formula("A1", "=Rate")
    west.set_formula("A2", "=Sheet1!Rate")

    print(east["A1"], west["A1"], west["A2"])  # 0.1 0.2 0.1
    print(wb.get_defined_name("Rate"))  # None
    print(wb.get_defined_name("Rate", scope="West").scope)  # 1
```

:::

`getDefinedName(name, scope?)` は 1 つのスコープだけを探します。`scope` を省いた検索はワークブック単位の名前だけを対象にするので、この例では `null` が返ります。読み取った `scope` はシートの位置で、ワークブック単位の名前では `null` です。

## コメントと非表示を設定する

`comment` は名前の管理に表示されるメモで、`hidden: true` を指定すると名前の管理に表示されなくなります。どちらも数式と同じレコードの一部です。`listDefinedNames()` は、すべての名前を属性付きで返します。

::: code-group

```js run [JavaScript]
import createFormulon from '@libraz/formulon'

const formulon = await createFormulon()
const wb = formulon.Workbook.createDefault()
try {
  wb.setDefinedName({ name: 'TaxRate', formula: '0.1', comment: 'Standard rate' })
  wb.setDefinedName({ name: 'Helper', formula: '42', hidden: true })

  for (const n of wb.listDefinedNames()) {
    console.log(n.name, n.formula, n.comment, n.hidden)
  }
} finally {
  wb.dispose()
}
// TaxRate =0.1 Standard rate false
// Helper =42 null true
```

```python run [Python]
from formulon import DefinedNameInput, Workbook

with Workbook.create_default() as wb:
    wb.set_defined_name(DefinedNameInput("TaxRate", "0.1", comment="Standard rate"))
    wb.set_defined_name(DefinedNameInput("Helper", "42", hidden=True))

    for n in wb.list_defined_names():
        print(n.name, n.formula, n.comment, n.hidden)
# TaxRate =0.1 Standard rate False
# Helper =42 None True
```

:::

## 名前を置き換える・削除する

同じスコープにすでにある名前を書き込むと、レコード全体が置き換わります。省いた `comment` や `hidden` は既定値に戻るので、数式だけを変えたいときも属性を渡し直してください。`removeDefinedName(name, scope?)` は名前を削除し、そのスコープに該当する名前がなければ `StatusCode.NotFound` を送出します。削除した名前を使い続けている数式は `#NAME?` に評価されます。

::: code-group

```js run [JavaScript]
import createFormulon, { StatusCode } from '@libraz/formulon'

const formulon = await createFormulon()
const wb = formulon.Workbook.createDefault()
try {
  const ws = wb.sheet(0)
  wb.setDefinedName({ name: 'TaxRate', formula: '0.1', comment: 'Standard rate' })
  ws.setFormula('A1', '=100*TaxRate')

  const old = wb.getDefinedName('TaxRate')
  wb.setDefinedName({ ...old, formula: '0.2' })
  console.log(ws.getValue('A1'), wb.getDefinedName('TaxRate').comment) // 20 Standard rate

  wb.removeDefinedName('TaxRate')
  console.log(String(ws.getValue('A1'))) // #NAME?
  try {
    wb.removeDefinedName('TaxRate')
  } catch (e) {
    console.log(e.code === StatusCode.NotFound) // true
  }
} finally {
  wb.dispose()
}
```

```python run [Python]
import dataclasses

from formulon import DefinedNameInput, NotFoundError, Workbook

with Workbook.create_default() as wb:
    ws = wb[0]
    wb.set_defined_name(DefinedNameInput("TaxRate", "0.1", comment="Standard rate"))
    ws.set_formula("A1", "=100*TaxRate")

    old = wb.get_defined_name("TaxRate")
    wb.set_defined_name(dataclasses.replace(old, formula="0.2"))
    print(ws["A1"], wb.get_defined_name("TaxRate").comment)  # 20.0 Standard rate

    wb.remove_defined_name("TaxRate")
    print(ws["A1"])  # #NAME?
    try:
        wb.remove_defined_name("TaxRate")
    except NotFoundError:
        print("not found")  # not found
```

:::

定義名には名前を変更する呼び出しがありません。新しい名前を定義して古い名前を削除すると、数式には古い名前が残り、`#NAME?` に評価されます。

## 大文字小文字を区別せずに名前を照合する

追加、名前の変更、コピーで付ける名前は、Excel の文字列比較で既存の名前と等しいときに衝突します。この比較では大文字と小文字、全角と半角、ひらがなとカタカナを区別しないため、`Budget` と `BUDGET` も、`データ` と `ﾃﾞｰﾀ` も衝突します。名前による検索は、完全に一致するものを最初に選び、次に大文字と小文字だけが違うもの（Unicode の単純ケースフォールディング）を 1 つ、最後にこの比較で等しいものが 1 つだけあればそれを選びます。より近い一致がなく、該当するものが 2 つ以上あるときは何も選びません。数式中の `=ä` は名前 `Ä` を参照します。テーブル、スタイル、ピボット、シート名も同じ規則に従います。

::: code-group

```js run [JavaScript]
import createFormulon from '@libraz/formulon'

const formulon = await createFormulon()
const wb = formulon.Workbook.createDefault()
try {
  const ws = wb.sheet(0)
  wb.setDefinedName({ name: 'Budget', formula: '500' })
  wb.setDefinedName({ name: 'Ä', formula: '5' })
  ws.setFormula('A1', '=budget+ä')

  console.log(ws.getValue('A1')) // 505
  console.log(wb.getDefinedName('BUDGET').name) // Budget

  wb.setDefinedName({ name: 'BUDGET', formula: '600' })
  console.log(wb.listDefinedNames().length, ws.getValue('A1')) // 2 605
} finally {
  wb.dispose()
}
```

```python run [Python]
from formulon import DefinedNameInput, Workbook

with Workbook.create_default() as wb:
    ws = wb[0]
    wb.set_defined_name(DefinedNameInput("Budget", "500"))
    wb.set_defined_name(DefinedNameInput("Ä", "5"))
    ws.set_formula("A1", "=budget+ä")

    print(ws["A1"])  # 505.0
    print(wb.get_defined_name("BUDGET").name)  # Budget

    wb.set_defined_name(DefinedNameInput("BUDGET", "600"))
    print(len(wb.list_defined_names()), ws["A1"])  # 2 605.0
```

:::

最後の書き込みは 2 つ目の名前を追加せず、既存の名前を置き換えます。保存される綴りは最後に書き込んだものになります。

## 次に読むもの

- [ワークブック操作](/ja/workbook/operations#names-merges-hyperlinks-and-outlines): 定義名のレコードの詳細。
- [テーブルを使う](/ja/tasks/tables): 名前で参照するもう 1 つの方法である構造化参照。
- [WASM API](/ja/api/wasm#names) と [Python API](/ja/api/python#names): 定義名のメンバー。
