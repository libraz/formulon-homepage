---
description: Excel の条件付き書式を保存・評価・読み戻しする方法です。値のしきい値からカラースケール、データバー、アイコンセットまで扱います。
---

# 条件付き書式

Formulon は条件付き書式のルールをワークシートに保持し、求められたときに評価して、ワークブックと一緒に保存します。セルの描画はエンジンの仕事ではありません。

<CellFeatureDemo feature="conditional-formats" />

`ws.evaluateCfRange()` が各セルで一致したルールと描画内容を返し、ホストがそれをセル自身の書式に重ねて表示します。

## できること

- 差分書式と `cellIs` ルールで、しきい値を超える値を強調する: [しきい値を超える値を強調する](#しきい値を超える値を強調する)
- 数式や日付の期間を含む、ルールの種類と演算子から選ぶ: [ルールの種類と演算子](#ルールの種類と演算子)
- ルールの優先順位を設定する: [優先順位](#優先順位)
- 範囲を評価して、各セルでどのルールが一致したかを調べる: [範囲を評価する](#範囲を評価する)
- カラースケール、データバー、アイコンセットを追加する: [カラースケール、データバー、アイコンセット](#カラースケール、データバー、アイコンセット)
- ルールを読み出して削除する: [ルールの読み出しと削除](#ルールの読み出しと削除)
- ルールをワークブックと一緒に保存し、読み込み直す: [保存と読み込み](#保存と読み込み)

## しきい値を超える値を強調する

::: info 用語: 条件付き書式ルール
ルールは 1 つ以上の範囲（`ranges`）に適用され、種類、条件、優先順位を持ちます。書式ルール（値の比較、数式、上位・下位、文字列の判定など）は **差分書式** を参照します。差分書式はワークブックの `dxf` テーブルに置かれる部分的な書式で、塗りつぶしやフォントの色などを持ち、ルールが一致したセルの書式に重ねられます。視覚ルール（カラースケール、データバー、アイコンセット）は差分書式の代わりに自身の色としきい値を持ちます。どちらのルールも、セルに保存された書式は変更しません。
:::

`wb.ooxml.addDxf()` で塗りつぶしを登録し、`ws.addCfRule()` でそれを参照する `cellIs` ルールをシートに追加します。次の例では `A1:A4` のうち 70 を超える値に色を付けます。

::: code-group

```js run [JavaScript]
import createFormulon, { CfRuleType, ComparisonOperator, FillPattern } from '@libraz/formulon'

const formulon = await createFormulon()
using wb = formulon.Workbook.createDefault()
const ws = wb.sheet(0)
ws.setValues('A1', [[40], [75], [90], [60]])

// Light red fill. Set both colours: Excel paints a solid dxf fill with bgColor.
const dxfIndex = wb.ooxml.addDxf({
  fill: { pattern: FillPattern.Solid, foreground: '#FFC7CE', background: '#FFC7CE' },
})

ws.addCfRule({
  ranges: 'A1:A4',
  type: CfRuleType.CellIs,
  operator: ComparisonOperator.GreaterThan,
  formula1: '70',
  dxfIndex,
})

const hits = ws.evaluateCfRange('A1:A4')
for (const cell of hits) console.log(cell.row, cell.matches[0].dxfIndex)
// 1 0
// 2 0
```

```python run [Python]
from formulon import (CfCellIsRuleInput, ComparisonOperator, DxfInput, Fill, FillPattern,
                      Workbook)

with Workbook.create_default() as wb:
    ws = wb[0]
    ws["A1:A4"] = [[40], [75], [90], [60]]

    # Light red fill. Set both colours: Excel paints a solid dxf fill with bgColor.
    dxf_index = wb.ooxml.add_dxf(DxfInput(
        fill=Fill(pattern=FillPattern.SOLID, foreground="#FFC7CE", background="#FFC7CE"),
    ))

    ws.add_cf_rule(CfCellIsRuleInput(
        ranges="A1:A4",
        operator=ComparisonOperator.GREATER_THAN,
        formula1="70",
        dxf_index=dxf_index,
    ))

    for cell in ws.evaluate_cf_range("A1:A4"):
        print(cell.row, cell.matches[0].dxf_index)
# 1 0
# 2 0
```

:::

### 範囲と Python の入力

Native Node（`@libraz/formulon-native`）も WASM パッケージと同じメソッドを持ちます。`ranges` には A1 形式の文字列（`'A1:A4'`）、`CellRect`、またはそれらの配列を渡せます。`listCfRules()` は `CellRect` で読み戻します。

Python にはルールの種類ごとの入力データクラスがあり、それぞれ種類が使う項目だけを持ちます。

- `CfExpressionRuleInput`
- `CfCellIsRuleInput`
- `CfColorScaleRuleInput`
- `CfDataBarRuleInput`
- `CfIconSetRuleInput`
- `CfTop10RuleInput`
- `CfAboveAverageRuleInput`
- `CfTextRuleInput`
- `CfTimePeriodRuleInput`
- `CfPlainRuleInput`

`ConditionalFormatInput` はそれらの Union で、別の種類の項目を渡すと `TypeError` です。

`dxf_index` は `Optional` で、`None` でない値は保存され、`None` ならその項目は省かれます。ルールが指定していない `ConditionalFormat.operator`、`rank`、`std_dev`、`time_period` は `None` で返るため、読み取ったルールをそのまま `add_cf_rule` に渡せます。

演算子のない `cellIs` ルールはどのセルにも一致せず、`dxfIndex` のないルールは適用する書式がないまま一致します。

## 差分書式

| メンバー | 動作 |
| --- | --- |
| `wb.ooxml.addDxf()` / `wb.ooxml.add_dxf()` | ワークブックの `dxf` テーブルにレコードを追加し、その番号を返します。この番号がルールの `dxfIndex` です |
| `wb.ooxml.getDxf()` / `get_dxf()` | レコードを読み出します |
| `wb.ooxml.listDxfs()` / `list_dxfs()` | テーブル全体を列挙します |

レコードには `font`、`fill`、`border`、`numberFormat`（Python は `font`、`fill`、`border`、`number_format`）を必要なものだけ入れます。入れなかった項目は、セルのその部分の書式を変えません。1 つのレコードを複数のルールで共有できます。

色は `'#RRGGBB'` または `'#AARRGGBB'` の文字列か、`Color` オブジェクト（`{ kind, argb, theme, tint, indexed }`）で渡します。読み戻したレコードの色は `Color` で、`argb` は `0xAARRGGBB` の数値です。

| 部分 | 指針 |
| --- | --- |
| 塗りつぶし | `FillPattern.Solid` を指定し、色を `foreground` だけでなく `background` にも設定します。Excel は単色の差分書式を背景色で塗るためです |
| フォント | 変更したい項目だけを設定します。たとえば太字なら `bold: true`、文字色なら `color: '#9C0006'` です。省略した項目や `null` の項目は、レコードでは指定されません |

差分書式のフォントは、`size` が数値のときだけ `<sz>` を持ちます。サイズのないフォントはセルのサイズを変えません。`size` を持つフォントはレコードと一緒に保存されるので、その場合は既定値の 11 のままにするか、本文フォントのサイズに合わせてください。

## ルールの種類と演算子

`type` には `CfRuleType` のメンバーを渡します（Python は `IntEnum` の `CfRuleType.CELL_IS` など）。種類ごとに参照する入力項目が決まっています。

| `CfRuleType` | ルール | 項目 |
| --- | --- | --- |
| `Expression` | 数式 | `formula1` |
| `CellIs` | セルの値 | `operator`、`formula1`、範囲指定では `formula2` |
| `ColorScale` | カラースケール | `colorScale` |
| `DataBar` | データバー | `dataBar` |
| `IconSet` | アイコンセット | `iconSet` |
| `Top10` | 上位・下位 N | `rank`、`percent`、`bottom` |
| `AboveAverage` | 平均より上・下 | `aboveAverage`、`equalAverage`、`stdDev` |
| `ContainsText`、`NotContainsText`、`BeginsWith`、`EndsWith` | 文字列の判定 | `text` |
| `ContainsBlanks`、`NotContainsBlanks`、`ContainsErrors`、`NotContainsErrors` | 空白とエラーの判定 | なし |
| `TimePeriod` | 日付 | `timePeriod` |
| `DuplicateValues`、`UniqueValues` | 重複する値、一意の値 | なし |

これらのテーブルは序数のオブジェクトで、`enumName(CfRuleType, 3)` は `'DataBar'` を返します（Python は `enum_name(CfRuleType, 3)` で `'DATA_BAR'`）。該当するメンバーがなければ `null`（`None`）です。ルールを読み戻すと番号で返るので、同じ呼び出しで名前に直せます。

### 演算子と比較

`cellIs` の `operator` は `ComparisonOperator` で、`Between`（0）、`NotBetween`、`Equal`、`NotEqual`、`LessThan`、`LessThanOrEqual`、`GreaterThan`、`GreaterThanOrEqual`（7）です。入力規則とオートフィルターのユーザー設定条件も同じ表を使います。範囲内・範囲外のルールは、上限と下限をどちらの順で渡しても構いません。

`cellIs` ルールはワークシートと同じ意味で比較します。空白セルは数値との比較では `0`、文字列との比較では `""` として扱われ、値の大小は数値、文字列、論理値の順です。エラーセルは「含まない」の文字列ルールに一致し、「空白なし」のルールには一致しません。

### 日付の期間

`timePeriod` は `DatePeriod` で、`Today`（0）、`Yesterday`、`Tomorrow`、`Last7Days`、`ThisMonth`、`LastMonth`、`NextMonth`、`ThisWeek`、`LastWeek`、`NextWeek`（9）です。

### 数式

`formula1` / `formula2` は先頭の `=` があってもなくても受け付けます（`'$B1>100'` と `'=$B1>100'` は同じ入力です）。ルールの `formula1`、`formula2` と数式型のしきい値は、先頭に `=` が付いて読み戻されます。`==` で始まる数式は拒否されます。

数式ルールは、ルールのすべての範囲を囲む外接矩形の左上セルを基準に書き、他のセルでは参照がずれます。たとえば `A1:C10` に `formula1: '$B1>100'` を設定すると、各行の B 列を判定します。

<SheetFigure figure="cf-relative-formula" />

| 条件 | 結果 |
| --- | --- |
| 解析できない数式や数式型のしきい値 | パーサーのステータス（1000〜1014）と `parseError` を伴って拒否されます |
| ルールの ID、数式、しきい値に空の文字列を渡す | `StatusCode.InvalidArgument` で失敗します。ID を生成させる場合やテキストのルールの数式を補わせる場合は、省略します |

#### 文字列、空白、エラー、期間のルール

テキストのルール（指定の値を含む、含まない、で始まる、で終わる）は、Excel と同じく、保存された数式が選ぶセルに書式を適用します。エラーのセルに一致するのは「含まない」ルールだけです。

API で追加したルールには、`NOT(ISERROR(SEARCH("abc",A1)))` のように Excel がその `text` から書く数式が保存されます。このため、`text` が空の「含む」ルールは、エラー以外のすべてのセルに一致します。`text` 自体はルールが表示するオペランドで、保存されたとおりに保持して読み戻し、空の `text` と省略した `text` は区別されます。

数式なしで追加した文字列、空白、エラー、期間のルールには Excel が保存する数式が設定され、同じセルを基準にして、`formula1` で読み戻せます。

「指定の文字列を含む」ルールは `SEARCH` と同じくワイルドカード付きで照合し、「で始まる」「で終わる」ルールは実行中のプロファイルの [照合順序](/ja/compatibility/text-collation) で比較します。

ルールを追加せずに 1 つのセルで判定式の結果を確かめるには `ws.evaluateCfFormula()` を使います（[アドホック数式評価](/ja/workbook/operations#ad-hoc-formula-evaluation) を参照）。

### 優先順位

`priority` はシート全体でのルールの順序で、小さい番号から評価されます。省略するか 0 以下を指定すると、新しいルールは既存のすべてのルールの後ろに入ります。`stopIfTrue` を指定したルールが一致すると、そのセルでは優先順位の低いルールを評価しません。

`ws.setCfRulePriority(cfRule, priority)` / `set_cf_rule_priority(cf_rule, priority)` は、既存のルールにその優先順位を与えます。優先順位の番号が同じか、それより大きい他のルールは、読み込んだファイルがモデルの外に保持しているルールも含めて、番号が 1 つ増えます。同じ番号のルールはまとめて動きます。

| 渡した priority | 結果 |
| --- | --- |
| 現在の最大値より大きい | 他のルールは動きません |
| 1 未満 | `StatusCode.InvalidArgument` で失敗します |

`addCfRule` の後に `setCfRulePriority(id, 1)` を呼ぶと、新しいルールが先頭になります。`listCfRules()` の並びは変わりません。

## 範囲を評価する

`ws.evaluateCfRange(range, { today, timePeriodRules })` / `ws.evaluate_cf_range(range, *, today=None, time_period_rules=True)` は、シート上のすべてのルールを両端を含む `CellRect` に対して評価します。ワークブックは変更しません。

オプションは `CfRangeEvaluationOptions` オブジェクトで渡します（Python では 2 つともキーワード専用です）。`timePeriodRules: false`（`time_period_rules=False`）では日付を使わず、`TimePeriod` ルールは一致しません。`today` と併用すると `InvalidArgument` です。

結果は `{ row, col, matches }` の一覧で、含まれるのは 1 つ以上のルールに一致したセルだけです。各セルの一致は優先順位順に並びます。

| `kind`（`CfMatchKind`） | 一致の種類 | 読む項目 |
| --- | --- | --- |
| `DifferentialFormat` | 差分書式 | `dxfIndex`（ルールが書式を適用しない場合は `null`） |
| `ColorScale` | カラースケール | `color` |
| `DataBar` | データバー | `bar`: `lengthPct`、`axisPositionPct`、`isNegative`、`fill`、`border`（枠線を描かないバーでは `null`）、`gradient`、`direction` |
| `IconSet` | アイコンセット | `icon`: `iconSet`、`iconIndex` |

一致結果は `kind` で区別される 4 つの形のいずれかで、それぞれ自分の種類の項目だけを持つため、TypeScript では `if (m.kind === CfMatchKind.DataBar) m.bar` で型が絞り込まれます。どの形にも `priority` があります。一致結果の色は `Color` オブジェクトで、`argb` は `0xAARRGGBB` です。

Python の `CfMatch` は `kind`、`priority`、メンバー `dxf_index`、`color`、`bar`、`icon` を持ち、その種類で使わないものは `None` です。項目名は snake_case で、種類は `IntEnum` の `CfMatchKind` です。

### `today` オプション

`today` は日付ルールが比較の基準にする日付で、`CivilTime` か `Date`（Python は `date` か `datetime`）を渡し、ローカルの年月日時分秒として読みます。省略すると、ワークブックに固定した時刻（`wb.setPinnedNow()`）があればそれを、なければローカルの今日を使います。

現在のローカル日付を渡す場合は次のようにします。

::: code-group

```js run [JavaScript]
import createFormulon, { CfRuleType, DatePeriod, FillPattern } from '@libraz/formulon'

const formulon = await createFormulon()
using wb = formulon.Workbook.createDefault()
const ws = wb.sheet(0)
const dxfIndex = wb.ooxml.addDxf({
  fill: { pattern: FillPattern.Solid, foreground: '#FFC7CE', background: '#FFC7CE' },
})
ws.addCfRule({
  ranges: 'A1:J100',
  type: CfRuleType.TimePeriod,
  timePeriod: DatePeriod.Today,
  dxfIndex,
})

ws.setFormula('A1', '=TODAY()')
const hits = ws.evaluateCfRange('A1:J100', { today: new Date() })
console.log(hits.length) // 1
```

```python run [Python]
from datetime import date

from formulon import CfTimePeriodRuleInput, DatePeriod, DxfInput, Fill, FillPattern, Workbook

with Workbook.create_default() as wb:
    ws = wb[0]
    dxf_index = wb.ooxml.add_dxf(DxfInput(
        fill=Fill(pattern=FillPattern.SOLID, foreground="#FFC7CE", background="#FFC7CE"),
    ))
    ws.add_cf_rule(CfTimePeriodRuleInput(
        ranges="A1:J100", time_period=DatePeriod.TODAY, dxf_index=dxf_index,
    ))

    ws["A1"] = "=TODAY()"
    hits = ws.evaluate_cf_range("A1:J100", today=date.today())
    print(len(hits))  # 1
```

:::

### 結果を描画する

`ws.ooxml.getEffectiveStyle()` の結果に条件付き書式は含まれません。セルを描画するホストは、一致した差分書式を実効書式の上に自分で重ねます。

グリッドの値を書き換えると、`evaluateCfRange()` が返すセルと、各セルに一致するルールがその場で変わります。

<ConditionalFormatDemo />

## カラースケール、データバー、アイコンセット

視覚ルールは、セルの値がしきい値のどこに位置するかで描画を決めます。しきい値は値オブジェクトで、次のフィールドを持ちます。

| フィールド | 内容 |
| --- | --- |
| `type` | `CfValueObjectType` の `Number`、`Percent`、`Percentile`、`Min`、`Max`、`Formula`、`AutoMin`、`AutoMax` |
| `value` | 種類に応じて必要な文字列（その種類に値がなければ読み取りでは `null`） |
| `gte` | 比較のフラグ |

読み取りが返すしきい値は、そのままルールの入力に渡せます。色は `'#RRGGBB'` 文字列か `Color` オブジェクトです。

::: code-group

```js run [JavaScript]
import createFormulon, {
  CfMatchKind, CfRuleType, CfValueObjectType, IconSetName,
} from '@libraz/formulon'

const formulon = await createFormulon()
using wb = formulon.Workbook.createDefault()
const ws = wb.sheet(0)
ws.setValues('A1', [[10], [40], [70], [100]])
const ranges = 'A1:A4'
const min = { type: CfValueObjectType.Min }
const max = { type: CfValueObjectType.Max }

ws.addCfRule({
  ranges, type: CfRuleType.ColorScale,
  colorScale: { thresholds: [min, max], colors: ['#F8696B', '#63BE7B'] },
})
ws.addCfRule({
  ranges, type: CfRuleType.DataBar,
  dataBar: { min, max, fill: '#638EC6' },
})
ws.addCfRule({
  ranges, type: CfRuleType.IconSet,
  iconSet: {
    name: IconSetName.ThreeArrows,
    thresholds: [{ type: CfValueObjectType.Percent, value: '33' }, { type: CfValueObjectType.Percent, value: '67' }],
  },
})

for (const cell of ws.evaluateCfRange(ranges)) {
  const parts = cell.matches.map((m) => {
    if (m.kind === CfMatchKind.ColorScale) {
      const { argb } = m.color
      return `rgb(${(argb >>> 16) & 255},${(argb >>> 8) & 255},${argb & 255})`
    }
    if (m.kind === CfMatchKind.DataBar) return `bar ${m.bar.lengthPct.toFixed(1)}%`
    return `icon ${m.icon.iconIndex}`
  })
  console.log(cell.row, parts.join(' | '))
}
// 0 rgb(248,105,107) | bar 10.0% | icon 0
// 1 rgb(198,133,112) | bar 36.7% | icon 1
// 2 rgb(149,162,118) | bar 63.3% | icon 1
// 3 rgb(99,190,123) | bar 90.0% | icon 2
```

```python run [Python]
from formulon import (CfColorScaleInput, CfColorScaleRuleInput, CfDataBarInput, CfDataBarRuleInput,
                      CfIconSetInput, CfIconSetRuleInput, CfMatchKind, CfValueObject, CfValueObjectType,
                      IconSetName, Workbook)

with Workbook.create_default() as wb:
    ws = wb[0]
    ws["A1:A4"] = [[10], [40], [70], [100]]
    ranges = "A1:A4"
    low, high = CfValueObject(CfValueObjectType.MIN), CfValueObject(CfValueObjectType.MAX)

    ws.add_cf_rule(CfColorScaleRuleInput(
        ranges=ranges,
        color_scale=CfColorScaleInput([low, high], ["#F8696B", "#63BE7B"]),
    ))
    ws.add_cf_rule(CfDataBarRuleInput(
        ranges=ranges,
        data_bar=CfDataBarInput(min=low, max=high, fill="#638EC6"),
    ))
    ws.add_cf_rule(CfIconSetRuleInput(
        ranges=ranges,
        icon_set=CfIconSetInput(IconSetName.THREE_ARROWS, [CfValueObject(CfValueObjectType.PERCENT, "33"), CfValueObject(CfValueObjectType.PERCENT, "67")]),
    ))

    for cell in ws.evaluate_cf_range(ranges):
        color, bar, icon = (m for m in cell.matches if m.kind != CfMatchKind.DIFFERENTIAL_FORMAT)
        r, g, b = (color.color.argb >> 16) & 255, (color.color.argb >> 8) & 255, color.color.argb & 255
        print(cell.row, (r, g, b), round(bar.bar.length_pct, 1), icon.icon.icon_index)
# 0 (248, 105, 107) 10.0 0
# 1 (198, 133, 112) 36.7 1
# 2 (149, 162, 118) 63.3 1
# 3 (99, 190, 123) 90.0 2
```

:::

### カラースケール

**カラースケール** には 2 つか 3 つのしきい値と、同じ数の色を渡します。一致結果の `color` は補間後の色です。

### データバー

**データバー** には `min`、`max`、`fill` を渡し、`showValue` と `minLengthPct` / `maxLengthPct`（既定値は 10 と 90）も指定できます。`x14` 拡張の設定として次のキーも持ちます。

| キー | 意味 |
| --- | --- |
| `gradient` | グラデーション塗りつぶし |
| `axisPosition` | `CfDataBarAxisPosition` の `Automatic`、`Middle`、`None` |
| `negativeFill` | 負の値の塗りつぶし |
| `border`、`negativeBorder` | 罫線 |
| `axisColor` | 軸の色 |
| `direction` | `CfDataBarDirection` の `Context`（シートの表示方向に従う）、`LeftToRight`（左から右）、`RightToLeft`（右から左） |

省略した項目はモデルの既定値になります。既定値はグラデーション、自動の軸、負の値には正の値と同じ塗りつぶし、罫線なし、黒い軸です。

一致結果は棒の長さと軸の位置をセル幅に対するパーセントで返し、どちらも左端から測った値です。`isNegative` は負の値を示します。`RightToLeft` のルールと、右から左のシートに置いた `Context` のルールでは、ホストが棒を左右反転して描きます。

### アイコンセット

**アイコンセット** には、`IconSetName` の `name` と、N 個のアイコンを分ける、ちょうど N−1 個の `thresholds` を渡します。`ThreeArrows` なら 2 つです。個数が違うルールの追加は `StatusCode.InvalidArgument` で拒否され、読み込んだルールの N−1 を超えるしきい値は評価時に無視されます。

メンバーは `ThreeArrows`、`ThreeArrowsGray`、`ThreeFlags`、`ThreeTrafficLights1`、`ThreeTrafficLights2`、`ThreeSigns`、`ThreeSymbols`、`ThreeSymbols2`、`FourArrows`、`FourArrowsGray`、`FourRedToBlack`、`FourRating`、`FourTrafficLights`、`FiveArrows`、`FiveArrowsGray`、`FiveRating`、`FiveQuarters` で、先頭の単語がレベル数です。

`floor` は最も低い区分の下限で、既定値は `percent 0` です。この値を下回るセルにはアイコンが付かず、一致にも含まれません。`iconIndex` は最も低い区分を `0` として数え、`reverse` を指定すると逆順になります。`percent` フラグは保存と読み込みで保持されるだけで、評価には使われません。しきい値の解釈は、それぞれのしきい値の `type` で決まります。

#### 独自アイコン

アイコンセットは、`name` が示す標準のアイコンの代わりに独自のアイコンを描かせることもできます。`icons` に、レベルごとに 1 件（セットのアイコン数ぶん）を渡します。各件は、アイコンの出どころのセットを `IconSetName` で指定し、そのセット内の 0 始まりの `iconIndex` を添えます。JavaScript では `{ iconSet: IconSetName.ThreeTriangles, iconIndex: 0 }`、Python では `CfIcon(IconSetName.THREE_TRIANGLES, 0)` です。

独自アイコンのレベルだけは、上のメンバーに加えて `ThreeStars`（17）、`ThreeTriangles`（18）、`FiveBoxes`（19）、`NoIcons`（20、何も描かないレベル）も指定できます。ルール自身の `name` にこの 4 つを渡すと `StatusCode.InvalidArgument` で拒否されます。

`icons` を省略するとセット標準のアイコンになります。評価は引き続き `name` に対して区分するため、`iconIndex` がレベルを選び、ホストがそのレベルの項目を引きます。独自アイコンはルールの `x14` 拡張に保存され、Excel が `x14` にだけ保存したルールも 1 つのルールとして読み込まれます。

## ルールの読み出しと削除

| メンバー | 動作 |
| --- | --- |
| `ws.listCfRules()` / `list_cf_rules()` | シート上のすべてのルールを 1 つの平坦な一覧として返します |
| `ws.addCfRule()` | 新しいルールの `id` を文字列で返します |
| `ws.removeCfRule(cfRule)` | 1 つのルールを削除します |
| `ws.clearCfRules()` | すべてのルールを削除します |
| `ws.getCfRule(cfRule)` | 1 つのルールを読み出します |
| `ws.updateCfRule(cfRule, patch)` | `patch` に書いたキーだけを変更します |

`cfRule` は一覧での位置かルールの `id`（`ws.removeCfRule(rules[0].id)`）です。

| 条件 | 結果 |
| --- | --- |
| `removeCfRule`、`updateCfRule`、`setCfRulePriority` に存在しない id を渡す | `StatusCode.NotFound` を投げます |
| `getCfRule` に存在しない id を渡す | `null`（Python では `None`）を返します |
| 一覧の末尾を超える位置 | `StatusCode.IndexOutOfRange` を投げます |
| シートがすでに使っている `id` | `StatusCode.AlreadyExists` を投げます |

読み込んだファイルには、同じ id を持つルールが複数含まれることがあります。その場合、id は先頭のルールを指し、2 番目以降は位置で指定します。

ルールを追加・削除すると一覧の番号が振り直されるので、番号を使う前に一覧を読み直してください。id は動きません。

`id` は波括弧付きの GUID（`'{12345678-1234-1234-1234-123456789ABC}'`）で渡し、大文字で保存されます。省略するとエンジンが生成します。読み出したルールを同じシートに追加し直すときは `id` を外して渡します。

読み出したルールは、視覚ルールの設定も含めてそのまま `addCfRule()` / `add_cf_rule()` に渡せます。`formula1` と `formula2` は `=` の有無を問わず受け付けるため、往復しても二重になりません。Python が返す `ConditionalFormat` レコードは、`ConditionalFormatInput` と同じ項目を持ちます。

## 保存と読み込み

### 保存される内容

ルールは `.xlsx` と `.xlsb` のどちらにも保存されます。ルールが使う差分書式、データバーの `x14` 設定、アイコンセットの下限と独自アイコン、読み込んだルールのテーマ色やインデックス色も一緒に保存されます。読み込み後に編集したルールはモデルから書き出されます。

読み込んだファイルで複数のデータバーが 1 つの `x14` の ID を共有しているときは、Excel の表示と同じく、それぞれがその ID を持つ最後のペイロードの設定を使い、保存ではそれぞれに別の ID を付けます。

数式のしきい値も `.xlsb` に書き出します。ただし、しきい値の数式が別のブックの定義名を参照していると、`.xlsb` への保存は `StatusCode.InvalidArgument` で失敗し、何も書き込みません。行や列を挿入・削除すると、ルールの範囲と数式も移動します。

### 開くときのルールの統合

`.xlsx` や `.xlsb` を開くと、Excel が開くときと同じ規則でルールをまとめます。次の条件をすべて満たす 2 つのルールは 1 つになります。

- 種類、演算子、条件を満たす場合は停止、数式（それぞれのルールの範囲からの相対位置で比べます）、差分書式の内容が一致する。
- 2 つの範囲を合わせると 1 つの矩形になる、または同じセルを覆う。
- 優先順位が 2 つの間にあるルールが、後のルールの範囲と重ならない。

まとめたルールは小さいほうの優先順位の番号と、合わせた範囲を持ちます。まとめられる組がなくなるまで繰り返します。

まとめるのは数式で判定するルール（数式、セルの値、文字列、空白、エラー、日付の期間）だけで、上位 / 下位、平均より上 / 下、重複する値 / 一意の値、カラースケール、データバー、アイコンセットはまとめません。

このため、読み込んだワークブックのルールの数はファイルより少なくなることがあり、それは Excel の表示と一致します。評価の結果は変わりません。API で追加したルールはワークブックでは追加したとおりに保ち、保存では同じ規則でまとめて、Excel がファイルを開いた後に残すブロックとして書き出します。Formulon がバイト列のままでしか保持しない条件付き書式を持つシートはまとめません。

### 開くときの範囲の片

ファイルを開くときは、数式で判定するブロックの範囲も書き換えます。これはすべてのシートで行い、ルールがまとめられたかどうかにはよりません。

ブロックのルールがすべて上に挙げた数式で判定する種類なら、Excel が開くときと同じく、1 つの矩形を敷き詰める 2 つの範囲の片を、結合できなくなるまで結合します。結合した片は先にあった片の位置に置き、そのあと片を上端の行の順に並べます。`A3:B3 A1:B2` と保存されたブロックは `A1:B3` として読み込まれます。

それ以外のブロックの片は、Formulon では保存されたとおりに保ちます。

- カラースケール、データバー、アイコンセット、上位 / 下位、平均より上 / 下、重複する値 / 一意の値のルールを含むブロック
- ピボットに属するブロック
- 拡張の内容を持つブロック

このうち 1 つだけは、結合はせずに並びを変えます。データバーまたはカラースケールのルールを 1 つだけ含むブロックで、最初の片が 1 セルのときは、Excel と同じく、開くたびに最初の 2 つの片を入れ替えます。`B2 B3` と保存されたブロックは `B3 B2` として読み込まれるので、保存して開き直すたびに 2 つの並びが入れ替わります。`D4:E4 B2 D5:E5` は並びが変わりません。

### 保存時の配置

保存時は Excel と同じ配置でルールを書きます。範囲が同じルールは 1 つの `<conditionalFormatting>` ブロックに優先順位の順で入り、ブロックは最初の範囲の左端の列、上端の行、右端の列、下端の行の順に並びます。

ワークブックの中で差分書式を共有していても、ファイルではルールごとに別の差分書式のレコードを持ちます。そのため、保存して読み込み直したワークブックでは、下の例のように、ルールの順序や `dxfIndex` が保存前と変わることがあります。

::: code-group

```js run [JavaScript]
import createFormulon, { CfRuleType, DatePeriod, FillPattern } from '@libraz/formulon'

const formulon = await createFormulon()
let bytes
{
  using wb = formulon.Workbook.createDefault()
  const ws = wb.sheet(0)
  const dxfIndex = wb.ooxml.addDxf({
    fill: { pattern: FillPattern.Solid, foreground: '#C6EFCE', background: '#C6EFCE' },
  })
  ws.addCfRule({ ranges: 'A1:A10', type: CfRuleType.TimePeriod, timePeriod: DatePeriod.Today, dxfIndex })
  ws.addCfRule({ ranges: 'A1:A10', type: CfRuleType.DuplicateValues, dxfIndex })
  bytes = wb.save()
}

using loaded = formulon.Workbook.load(bytes)
const lws = loaded.sheet(0)
const rules = lws.listCfRules()
console.log(rules.map((r) => `${formulon.enumName(CfRuleType, r.type)}:${r.priority}:${r.dxfIndex}`)) // [ 'TimePeriod:1:1', 'DuplicateValues:2:0' ]
console.log(loaded.ooxml.getDxf(rules[0].dxfIndex).fill.background.argb.toString(16)) // ffc6efce

lws.removeCfRule(0)
console.log(lws.listCfRules().map((r) => formulon.enumName(CfRuleType, r.type))) // [ 'DuplicateValues' ]
lws.clearCfRules()
```

```python run [Python]
from formulon import (CfPlainRuleInput, CfRuleType, CfTimePeriodRuleInput, DatePeriod, DxfInput, Fill,
                      FillPattern, Workbook, enum_name)

with Workbook.create_default() as wb:
    ws = wb[0]
    dxf_index = wb.ooxml.add_dxf(DxfInput(
        fill=Fill(pattern=FillPattern.SOLID, foreground="#C6EFCE", background="#C6EFCE"),
    ))
    ws.add_cf_rule(CfTimePeriodRuleInput(ranges="A1:A10", time_period=DatePeriod.TODAY, dxf_index=dxf_index))
    ws.add_cf_rule(CfPlainRuleInput(ranges="A1:A10", type=CfRuleType.DUPLICATE_VALUES, dxf_index=dxf_index))
    data = wb.save()

with Workbook.load(data) as loaded:
    lws = loaded[0]
    rules = lws.list_cf_rules()
    print([(enum_name(CfRuleType, r.type), r.priority, r.dxf_index) for r in rules])  # [('TIME_PERIOD', 1, 1), ('DUPLICATE_VALUES', 2, 0)]
    print(hex(loaded.ooxml.get_dxf(rules[0].dxf_index).fill.background.argb))  # 0xffc6efce

    lws.remove_cf_rule(0)
    print([enum_name(CfRuleType, r.type) for r in lws.list_cf_rules()])  # ['DUPLICATE_VALUES']
    lws.clear_cf_rules()
```

:::

コンテナごとに何が保持されるかは [ファイル形式](/ja/workbook/file-formats) を参照してください。

## 次に読むもの

- [書式とワークブック設定](/ja/workbook/styles) ─ 名前付きスタイルと範囲の書式
- [表示とレイアウト](/ja/workbook/presentation) ─ 実効書式と表示文字列
- [フィルターと入力規則](/ja/workbook/filters-validation) ─ 入力規則のルールモデル
