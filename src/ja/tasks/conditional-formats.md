---
description: 強調表示ルール、カラースケール、データバー、アイコンセットをシートに追加し、各ルールが一致するセルを評価して、ルールを読み戻す手順です。
---

# 条件付き書式を追加する

シートに Excel の条件付き書式ルールを追加し、それが各セルにどう効くかを調べるときの手順です。グリッドを描画するときや、送付前にファイルを確認するときに使います。ルールの評価はエンジンが行いますが、セルの描画は行いません。ルールの種類とオプションの一覧は [条件付き書式](/ja/workbook/conditional-formats) に、呼び出しは [WASM API](/ja/api/wasm#conditional-formats) と [Python API](/ja/api/python#conditional-formats) にあります。

## 条件に合うセルを強調する

強調表示ルールは差分書式を参照します。差分書式はワークブックの `dxf` テーブルに置かれる部分的な書式です。`wb.ooxml.addDxf()` で登録してから `ws.addCfRule()` でルールを追加すると、ルールの id が返ります。`CellIs` ルールは各セルの値を比較します。`Expression` ルールは範囲の左上のセルを基準に書いた数式で、ほかのセルでは相対参照がずれて評価されます。単色の塗りつぶしには `foreground` と `background` の両方を指定してください。Excel は差分書式の塗りつぶしを背景色で描くためです。

::: code-group

```js run [JavaScript]
import createFormulon, { CfRuleType, ComparisonOperator, FillPattern } from '@libraz/formulon'

const formulon = await createFormulon()
const wb = formulon.Workbook.createDefault()
try {
  const ws = wb.sheet(0)
  ws.setValues('A1', [['Item', 'Stock'], ['Bolts', 40], ['Nuts', 75], ['Washers', 0]])

  const red = wb.ooxml.addDxf({ fill: { pattern: FillPattern.Solid, foreground: '#FFC7CE', background: '#FFC7CE' } })
  const bold = wb.ooxml.addDxf({ font: { bold: true } })

  const low = ws.addCfRule({
    ranges: 'B2:B4',
    type: CfRuleType.CellIs,
    operator: ComparisonOperator.LessThan,
    formula1: '50',
    dxfIndex: red,
  })
  ws.addCfRule({ ranges: 'A2:B4', type: CfRuleType.Expression, formula1: '$B2=0', dxfIndex: bold })

  console.log(ws.getCfRule(low).formula1) // =50
  const hits = ws.evaluateCfRange('A2:B4')
  console.log(hits.map((c) => `${c.row},${c.col}`).join(' ')) // 1,1 3,0 3,1
} finally {
  wb.dispose()
}
```

```python run [Python]
from formulon import (
    CfCellIsRuleInput,
    CfExpressionRuleInput,
    ComparisonOperator,
    DxfInput,
    Fill,
    FillPattern,
    Font,
    Workbook,
)

with Workbook.create_default() as wb:
    ws = wb[0]
    ws.set_values("A1", [["Item", "Stock"], ["Bolts", 40], ["Nuts", 75], ["Washers", 0]])

    red = wb.ooxml.add_dxf(DxfInput(fill=Fill(pattern=FillPattern.SOLID, foreground="#FFC7CE", background="#FFC7CE")))
    bold = wb.ooxml.add_dxf(DxfInput(font=Font(bold=True)))

    low = ws.add_cf_rule(CfCellIsRuleInput(
        ranges="B2:B4",
        operator=ComparisonOperator.LESS_THAN,
        formula1="50",
        dxf_index=red,
    ))
    ws.add_cf_rule(CfExpressionRuleInput(ranges="A2:B4", formula1="$B2=0", dxf_index=bold))

    print(ws.get_cf_rule(low).formula1)  # =50
    hits = ws.evaluate_cf_range("A2:B4")
    print(" ".join(f"{c.row},{c.col}" for c in hits))  # 1,1 3,0 3,1
```

:::

`evaluateCfRange` が返すのは、少なくとも 1 つのルールに一致したセルだけです。上位・下位 N 件、平均以上、文字列、空白、エラー、日付、重複の各ルールも、それぞれの `CfRuleType` で同じように使えます。

## カラースケールを追加する

カラースケールは 2 つまたは 3 つのしきい値と、同じ数の色を取ります。しきい値は値オブジェクトで、`Min` と `Max` は値を持たず、`Number`、`Percent`、`Percentile`、`Formula` は `value` に文字列を取ります。各セルの一致結果には補間した色が `Color` として入り、その `argb` は `0xAARRGGBB` です。

::: code-group

```js run [JavaScript]
import createFormulon, { CfRuleType, CfValueObjectType } from '@libraz/formulon'

const formulon = await createFormulon()
const wb = formulon.Workbook.createDefault()
try {
  const ws = wb.sheet(0)
  ws.setValues('A1', [[10], [40], [70], [100]])

  ws.addCfRule({
    ranges: 'A1:A4',
    type: CfRuleType.ColorScale,
    colorScale: {
      thresholds: [{ type: CfValueObjectType.Min }, { type: CfValueObjectType.Max }],
      colors: ['#F8696B', '#63BE7B'],
    },
  })

  const hex = (color) => (color.argb & 0xffffff).toString(16).padStart(6, '0')
  const cells = ws.evaluateCfRange('A1:A4')
  console.log(cells.map((c) => hex(c.matches[0].color)).join()) // f8696b,c68570,95a276,63be7b
} finally {
  wb.dispose()
}
```

```python run [Python]
from formulon import (
    CfColorScaleInput,
    CfColorScaleRuleInput,
    CfValueObject,
    CfValueObjectType,
    Workbook,
)

with Workbook.create_default() as wb:
    ws = wb[0]
    ws.set_values("A1", [[10], [40], [70], [100]])

    ws.add_cf_rule(CfColorScaleRuleInput(
        ranges="A1:A4",
        color_scale=CfColorScaleInput(
            [CfValueObject(CfValueObjectType.MIN), CfValueObject(CfValueObjectType.MAX)],
            ["#F8696B", "#63BE7B"],
        ),
    ))

    cells = ws.evaluate_cf_range("A1:A4")
    print(",".join(format(c.matches[0].color.argb & 0xFFFFFF, "06x") for c in cells))  # f8696b,c68570,95a276,63be7b
```

:::

## データバーを追加する

データバーは `min` と `max` のしきい値と、`fill` の色を取ります。一致結果は、バーの長さと軸の位置を、セルの左端から測ったセル幅に対する割合で返します。バーの長さは既定でセルの 10% から 90% の間で、`minLengthPct` と `maxLengthPct` で変えられます。

::: code-group

```js run [JavaScript]
import createFormulon, { CfRuleType, CfValueObjectType } from '@libraz/formulon'

const formulon = await createFormulon()
const wb = formulon.Workbook.createDefault()
try {
  const ws = wb.sheet(0)
  ws.setValues('A1', [[10], [40], [70], [100]])

  ws.addCfRule({
    ranges: 'A1:A4',
    type: CfRuleType.DataBar,
    dataBar: { min: { type: CfValueObjectType.Min }, max: { type: CfValueObjectType.Max }, fill: '#638EC6' },
  })

  const lengths = ws.evaluateCfRange('A1:A4').map((c) => c.matches[0].bar.lengthPct.toFixed(1))
  console.log(lengths.join()) // 10.0,36.7,63.3,90.0
} finally {
  wb.dispose()
}
```

```python run [Python]
from formulon import CfDataBarInput, CfDataBarRuleInput, CfValueObject, CfValueObjectType, Workbook

with Workbook.create_default() as wb:
    ws = wb[0]
    ws.set_values("A1", [[10], [40], [70], [100]])

    ws.add_cf_rule(CfDataBarRuleInput(
        ranges="A1:A4",
        data_bar=CfDataBarInput(
            min=CfValueObject(CfValueObjectType.MIN),
            max=CfValueObject(CfValueObjectType.MAX),
            fill="#638EC6",
        ),
    ))

    lengths = [f"{c.matches[0].bar.length_pct:.1f}" for c in ws.evaluate_cf_range("A1:A4")]
    print(",".join(lengths))  # 10.0,36.7,63.3,90.0
```

:::

負の値、グラデーションと単色の塗りつぶし、枠線、軸の位置も同じ `dataBar` レコードのオプションです。

## アイコンセットを追加する

アイコンセットはセットの名前と、アイコンの数より 1 つ少ないしきい値を取ります。`ThreeArrows` なら 2 つです。一致結果の `iconIndex` は最も低い区分を `0` として数え、ホストはその段階のアイコンを描画します。

::: code-group

```js run [JavaScript]
import createFormulon, { CfRuleType, CfValueObjectType, IconSetName } from '@libraz/formulon'

const formulon = await createFormulon()
const wb = formulon.Workbook.createDefault()
try {
  const ws = wb.sheet(0)
  ws.setValues('A1', [[10], [40], [70], [100]])

  ws.addCfRule({
    ranges: 'A1:A4',
    type: CfRuleType.IconSet,
    iconSet: {
      name: IconSetName.ThreeArrows,
      thresholds: [
        { type: CfValueObjectType.Percent, value: '33' },
        { type: CfValueObjectType.Percent, value: '67' },
      ],
    },
  })

  const icons = ws.evaluateCfRange('A1:A4').map((c) => c.matches[0].icon.iconIndex)
  console.log(icons.join()) // 0,1,1,2
} finally {
  wb.dispose()
}
```

```python run [Python]
from formulon import (
    CfIconSetInput,
    CfIconSetRuleInput,
    CfValueObject,
    CfValueObjectType,
    IconSetName,
    Workbook,
)

with Workbook.create_default() as wb:
    ws = wb[0]
    ws.set_values("A1", [[10], [40], [70], [100]])

    ws.add_cf_rule(CfIconSetRuleInput(
        ranges="A1:A4",
        icon_set=CfIconSetInput(
            IconSetName.THREE_ARROWS,
            [CfValueObject(CfValueObjectType.PERCENT, "33"), CfValueObject(CfValueObjectType.PERCENT, "67")],
        ),
    ))

    icons = [c.matches[0].icon.icon_index for c in ws.evaluate_cf_range("A1:A4")]
    print(icons)  # [0, 1, 1, 2]
```

:::

## 各ルールが一致するセルを調べる

`evaluateCfRange` の一致結果には、`kind`（`CfMatchKind`）と、その結果を出したルールの `priority` が入ります。セルごとの一致結果は優先順位の順に並びます。`listCfRules()` で各ルールの優先順位がわかるので、ホストは一致結果をルールに対応付けられます。`stopIfTrue` を設定したルールが一致したセルでは評価がそこで止まり、優先順位の低いルールは現れません。`evaluateCfFormula(cell, anchor, formula)` は、`anchor` を基準とする `Expression` ルールと同じ方法で数式を評価します。ルールは追加しません。

::: code-group

```js run [JavaScript]
import createFormulon, { CfRuleType, ComparisonOperator, FillPattern } from '@libraz/formulon'

const formulon = await createFormulon()
const wb = formulon.Workbook.createDefault()
try {
  const ws = wb.sheet(0)
  ws.setValues('A1', [[40], [75], [90], [60]])
  const red = wb.ooxml.addDxf({ fill: { pattern: FillPattern.Solid, foreground: '#FFC7CE', background: '#FFC7CE' } })
  const green = wb.ooxml.addDxf({ fill: { pattern: FillPattern.Solid, foreground: '#C6EFCE', background: '#C6EFCE' } })

  ws.addCfRule({
    ranges: 'A1:A4', type: CfRuleType.CellIs, operator: ComparisonOperator.GreaterThan,
    formula1: '80', dxfIndex: red, stopIfTrue: true,
  })
  ws.addCfRule({
    ranges: 'A1:A4', type: CfRuleType.CellIs, operator: ComparisonOperator.GreaterThan,
    formula1: '50', dxfIndex: green,
  })

  const byPriority = new Map(ws.listCfRules().map((r) => [r.priority, r.formula1]))
  const hits = ws.evaluateCfRange('A1:A4')
  const describe = (cell) => `A${cell.row + 1} ${cell.matches.map((m) => byPriority.get(m.priority)).join(' ')}`
  console.log(hits.map(describe).join(', ')) // A2 =50, A3 =80, A4 =50
  console.log(ws.evaluateCfFormula('A2', 'A1', 'A1>70')) // true
} finally {
  wb.dispose()
}
```

```python run [Python]
from formulon import CfCellIsRuleInput, ComparisonOperator, DxfInput, Fill, FillPattern, Workbook

with Workbook.create_default() as wb:
    ws = wb[0]
    ws.set_values("A1", [[40], [75], [90], [60]])
    red = wb.ooxml.add_dxf(DxfInput(fill=Fill(pattern=FillPattern.SOLID, foreground="#FFC7CE", background="#FFC7CE")))
    green = wb.ooxml.add_dxf(DxfInput(fill=Fill(pattern=FillPattern.SOLID, foreground="#C6EFCE", background="#C6EFCE")))

    ws.add_cf_rule(CfCellIsRuleInput(
        ranges="A1:A4", operator=ComparisonOperator.GREATER_THAN,
        formula1="80", dxf_index=red, stop_if_true=True,
    ))
    ws.add_cf_rule(CfCellIsRuleInput(
        ranges="A1:A4", operator=ComparisonOperator.GREATER_THAN,
        formula1="50", dxf_index=green,
    ))

    by_priority = {r.priority: r.formula1 for r in ws.list_cf_rules()}
    hits = ws.evaluate_cf_range("A1:A4")

    def describe(cell):
        return f"A{cell.row + 1} " + " ".join(by_priority[m.priority] for m in cell.matches)

    print(", ".join(describe(c) for c in hits))  # A2 =50, A3 =80, A4 =50
    print(ws.evaluate_cf_formula("A2", "A1", "A1>70"))  # True
```

:::

エンジンは、一致した差分書式をセルの書式に合成しません。セルを描画するホストが、`dxf` レコード（`wb.ooxml.getDxf(index)`）をセル自身の書式に重ねます。

## ルールを読み出し、変更し、削除する

`listCfRules()` はシート上のすべてのルールを、id、種類、範囲、設定とともに返します。読み出したルールは、別のシートにはそのまま `addCfRule` に渡せます。同じシートには `id` を外して渡します。シートがすでに持つ id は `StatusCode.AlreadyExists` で拒否されるためです。`getCfRule`、`updateCfRule`、`removeCfRule` は、ルールの id か一覧内の位置を取ります。位置はルールの追加や削除で変わりますが、id は変わりません。`setCfRulePriority(cfRule, priority)` はルールに優先順位を与え、同じ番号かそれより大きい他のルールの番号を 1 つ増やします。

::: code-group

```js run [JavaScript]
import createFormulon, { CfRuleType, ComparisonOperator, FillPattern, enumName } from '@libraz/formulon'

const formulon = await createFormulon()
const wb = formulon.Workbook.createDefault()
try {
  const ws = wb.sheet(0)
  ws.setValues('A1', [[40], [75], [90], [60]])
  const red = wb.ooxml.addDxf({ fill: { pattern: FillPattern.Solid, foreground: '#FFC7CE', background: '#FFC7CE' } })
  const id = ws.addCfRule({
    ranges: 'A1:A4', type: CfRuleType.CellIs, operator: ComparisonOperator.GreaterThan,
    formula1: '70', dxfIndex: red,
  })

  const [rule] = ws.listCfRules()
  console.log(enumName(CfRuleType, rule.type), JSON.stringify(rule.ranges[0])) // CellIs {"firstRow":0,"firstCol":0,"lastRow":3,"lastCol":0}

  ws.updateCfRule(id, { formula1: '80' })
  console.log(ws.evaluateCfRange('A1:A4').length) // 1

  ws.removeCfRule(id)
  console.log(ws.listCfRules().length) // 0
} finally {
  wb.dispose()
}
```

```python run [Python]
from formulon import (
    CfCellIsRuleInput,
    CfRuleType,
    ComparisonOperator,
    DxfInput,
    Fill,
    FillPattern,
    Workbook,
)

with Workbook.create_default() as wb:
    ws = wb[0]
    ws.set_values("A1", [[40], [75], [90], [60]])
    red = wb.ooxml.add_dxf(DxfInput(fill=Fill(pattern=FillPattern.SOLID, foreground="#FFC7CE", background="#FFC7CE")))
    rule_id = ws.add_cf_rule(CfCellIsRuleInput(
        ranges="A1:A4", operator=ComparisonOperator.GREATER_THAN,
        formula1="70", dxf_index=red,
    ))

    rule = ws.list_cf_rules()[0]
    print(CfRuleType(rule.type).name, rule.ranges[0])  # CELL_IS CellRect(first_row=0, first_col=0, last_row=3, last_col=0)

    ws.update_cf_rule(rule_id, formula1="80")
    print(len(ws.evaluate_cf_range("A1:A4")))  # 1

    ws.remove_cf_rule(rule_id)
    print(len(ws.list_cf_rules()))  # 0
```

:::

ルールはワークブックと一緒に保存されます。Excel が `x14` 拡張に保存するルール（カスタムのアイコンセット、データバーのオプション）も、読み込むとそれぞれ 1 つのルールになります。
