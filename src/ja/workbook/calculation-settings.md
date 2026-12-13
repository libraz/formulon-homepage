---
description: 計算モードとその他の calcPr 設定の読み書き、互換性バージョンの取得と設定、意図的な循環参照を解く反復計算を説明します。
---

# 計算設定と反復計算

計算設定は、エンジンがどのように計算するかを決めるワークブックの状態です。計算モード、その他の `<calcPr>` 設定、互換性バージョン、意図的な循環参照のための反復計算を扱います。

<CellFeatureDemo feature="iterative-calc" />

## 計算設定の保存 {#calculation-settings-and-file-persistence}

計算モード（`wb.getCalcMode()` / `wb.setCalcMode()`。値は `CalcMode.Auto`、`Manual`、`AutoNoTable`。Python では `get_calc_mode()` / `set_calc_mode()`）と反復計算の設定は、ワークブックを開いている間の状態です。計算モードはファイルに保存される設定で、再計算待ちのセルをいつ計算するかを[計算が行われるタイミング](/ja/workbook/recalculation#when-calculation-runs)のとおりに決めます。Manual で保存したワークブックは Manual のまま読み込まれ、`recalc()` を呼ぶまで保存済みの値が読めます。

`<calcPr>` のほかの設定にも型付きのアクセサーがあり、要素の属性はすべて再保存後も保持されます。

| 設定 | JavaScript（`wb`） | Python（`wb`） |
| --- | --- | --- |
| 表示桁数で計算（`fullPrecision`。メタデータのみ） | `getFullPrecision()` / `setFullPrecision(value)` | `get_full_precision()` / `set_full_precision(value)` |
| Manual モードで保存前に再計算（`calcOnSave`。既定はオン） | `getCalcOnSave()` / `setCalcOnSave(value)` | `get_calc_on_save()` / `set_calc_on_save(value)` |
| 参照形式（`refMode`） | `getRefMode()` / `setRefMode(RefMode.A1 \| RefMode.R1C1)` | `get_ref_mode()` / `set_ref_mode(mode)` |
| 1904 日付システム（`<workbookPr date1904>`） | `getDate1904()` / `setDate1904(value)` | `get_date1904()` / `set_date1904(value)` |
| [互換性バージョン](#compatibility-version) | `getCompatibilityVersion()` / `setCompatibilityVersion(version)` | `get_compatibility_version()` / `set_compatibility_version(version)` |

フラグの getter は `boolean`（Python は `bool`）を、参照形式の getter は `RefMode` を返します。`setDate1904()` は保存済みのシリアル値を変換せずに日付システムを切り替えるため、すべての日付が 1462 日ずれます。

XLSX はこれらを `<calcPr>` と `<workbookPr>` に保存します。XLSB ライターは `BrtCalcProp` と `BrtWbProp` として出力するので、手動計算や反復計算の設定はバイナリ保存でも残ります。XLSB が省略するものは [ファイル形式](/ja/workbook/file-formats)を参照してください。

### 互換性バージョン {#compatibility-version}

Excel の互換性バージョンは、`LEN`、`MID`、`FIND`、`SEARCH`、`REPLACE` が文字列の位置をどう数えるかを決めます。バージョン 2 では文字単位で数えるので、絵文字やまれな CJK 漢字のような基本多言語面の外の文字も 1 文字です。バージョン 1 では UTF-16 単位で数えるので、こうした文字は 2 文字になります。`LEFT` と `RIGHT` は、Excel と同じくどのバージョンでも 1 文字と数えます。この規則は Mac と Windows を含むすべてのプロファイルで共通です。

| `A1` が `a😀b😁c` のときの数式 | バージョン 2 | バージョン 1 |
| --- | --- | --- |
| `=LEN(A1)` | `5` | `7` |
| `=FIND("b",A1)` | `3` | `4` |
| `=MID(A1,2,3)` | `😀b😁` | `😀b` |
| `=LEFT(A1,3)` | `a😀b` | `a😀b` |

`wb.getCompatibilityVersion()`（Python は `get_compatibility_version()`）は `CompatibilityVersion` を返します。値は `Version1`、`Version2`、`Version3`（Python は `VERSION_1` から `VERSION_3`）で、1 から 3 の値はファイルに保存される番号そのものです。

- 新しいワークブックはバージョン 2 です。
- バージョンを持たないファイルから読み込んだワークブックは、Excel と同じくバージョン 1 で、`getCompatibilityVersion()` は `Version1` を返します。ほかのツールが書いたファイルや、Excel がバージョン 1 で保存したファイルがこれにあたります。
- バージョン 3 は入れ子の配列を加えるもので、Formulon は実装しておらず、バージョン 2 として計算します。
- 後の Excel が書いた 3 より大きい番号は、そのまま返し（JavaScript では数値、Python では `VERSION_<n>` という名前の `CompatibilityVersion` の値）、バージョン 2 として計算し、保存時もそのまま書きます。

`setCompatibilityVersion(version)` がすべての数式を再計算待ちにするのは、バージョン 1 とほかの 2 つの間で切り替えたときだけです。現在と同じ値を設定しても何も変わらず、enum にない値（ゲッターから返った 3 より大きい番号を含む）は `StatusCode.InvalidArgument` で失敗し、ワークブックは変更されません。

`.xlsx` と `.xlsb` のどちらもバージョンを読み書きします。保存時はワークブックが持つ値をそのまま書きます。読み込んだファイルは持っていたバージョンを保ち、持っていなければ持たないままです。新しいワークブックはバージョン 2 として保存されます。

::: code-group

```js run [JavaScript]
import createFormulon, { CompatibilityVersion } from '@libraz/formulon'

const formulon = await createFormulon()
using wb = formulon.Workbook.createDefault()
const ws = wb.sheet(0)
ws.setValue('A1', 'a😀b😁c')
ws.setFormula('B1', '=LEN(A1)')
console.log(wb.getCompatibilityVersion(), ws.getValue('B1')) // 2 5
wb.setCompatibilityVersion(CompatibilityVersion.Version1)
console.log(ws.getValue('B1')) // 7
```

```python run [Python]
from formulon import CompatibilityVersion, Workbook

with Workbook.create_default() as wb:
    ws = wb[0]
    ws["A1"] = "a😀b😁c"
    ws["B1"] = "=LEN(A1)"
    print(int(wb.get_compatibility_version()), ws["B1"])  # 2 5.0
    wb.set_compatibility_version(CompatibilityVersion.VERSION_1)
    print(ws["B1"])  # 7.0
```

:::

バージョン 1 で `MID` や `REPLACE` が 2 単位の文字の途中で切る場合、Excel はその文字の半分を返しますが、Formulon は文字全体を含めます。

また、バージョンを持たずキャッシュ値もないファイルを開くと、Mac の Excel は次に全体を再計算するまでバージョン 2 で計算します。Formulon は開くときに再計算しないのでキャッシュ値は書かれたまま残り、最初の再計算でバージョン 1 として計算します（[残っている差分](/ja/compatibility/edge-cases/differences)）。

## 反復計算 {#iterative-calculation}

利息計算や goal-seek のように意図的な循環参照を持つワークブックでは反復計算を有効にします。エンジンは独立した循環部分をまとめて走査し、ワークブック全体の変化量を判定します。最大変化量が許容値を下回るか上限回数に達した時点で停止します。

::: code-group

```js run [JavaScript]
import createFormulon from '@libraz/formulon'

const formulon = await createFormulon()
using wb = formulon.Workbook.createDefault()
const ws = wb.sheet(0)
// A1 and B1 read each other: A1 = B1 / 2 + 1 settles at 2.
ws.setFormula('A1', '=B1*0.5+1')
ws.setFormula('B1', '=A1')
wb.updateIterative({ enabled: true, maxIterations: 100, maxChange: 0.001 })
let sweeps = 0
wb.setIterativeProgress(() => {
  sweeps += 1
  return true // false aborts the solve
})
wb.recalc()
console.log(wb.getIterative()) // { enabled: true, maxIterations: 100, maxChange: 0.001 }
const a1 = ws.getValue('A1')
console.log(sweeps > 0, typeof a1 === 'number' && a1.toFixed(2)) // true 2.00
```

```python run [Python]
from formulon import Workbook

with Workbook.create_default() as wb:
    ws = wb[0]
    # A1 and B1 read each other: A1 = B1 / 2 + 1 settles at 2.
    ws["A1"] = "=B1*0.5+1"
    ws["B1"] = "=A1"
    wb.update_iterative(enabled=True, max_iterations=100, max_change=0.001)
    wb.recalc()
    print(wb.get_iterative())  # IterativeSettings(enabled=True, max_iterations=100, max_change=0.001)
    print(f"{ws['A1']:.2f}")  # 2.00
```

:::

`wb.setIterativeProgress(callback)` は、循環しているセルを 1 回走査するたびに `(iteration, maxResidual, maxIterations)` で呼ばれるコールバックを登録します。`null` を渡すと解除します。

上限そのものは `updateIterative()` のパッチのフィールドで指定し、省略したフィールドは保存済みの値のままなので、`wb.updateIterative({ enabled: false })` は上限を保ったまま反復計算だけを切り替えます。Python の `update_iterative()` は同じ 3 つのフィールドをキーワード専用引数として受け取ります。

このコールバックは JavaScript でのみ使えます。コールバックはソルバーがワークブックを走査途中で保持している間に実行されるため、そのワークブックのメソッドを呼んではいけません。読み取りを含め、呼び出すと `code` が `StatusCode.GraphRecalcReentrant`（4005）の `FormulonError` が投げられ、何も変更されません。

`wb.getIterative()` は `{ enabled, maxIterations, maxChange }` を返します。Python の `get_iterative()` は `enabled`、`max_iterations`、`max_change` を持つ `IterativeSettings` レコードを返します。`maxIterations` は `1..32767` でなければならず、0 や上限を超える値は `InvalidArgument` を投げて保存されません。読み込んだワークブックの `iterateCount` がそれを超えている場合は、`32767` として読み戻されます。

`maxChange` が有限でない値だと、`FormulonError`（`StatusCode.InvalidArgument`）を投げます。負の `maxChange` も同じ失敗になり、保存済みの値は変わりません。

不正な `maxIterations` は次のように失敗します。

| 値 | JavaScript | Python |
| --- | --- | --- |
| 型が違う | `Number` でない値に `TypeError` | `float` と `bool` に `TypeError` |
| 小数、有限でない値、32 ビットを超える値 | 小数、有限でない値、32 ビットを超える値に `RangeError` | 32 ビットを超える整数に `ValueError` |
| 0、負数、32767 を超える値 | `StatusCode.InvalidArgument`（`Workbook.updateIterative maxIterations must be in 1..32767`） | `InvalidArgumentError` |

### 反復計算を無効にした循環参照 {#iteration-off}

反復計算が無効なとき、循環参照に含まれるセルは再計算の前の値を保ち、値がまだなかったセルは `0` になります。循環を読む数式も値を保ち、循環の中にあるスピルの結果も同じです。循環を作った数式には以前の値がないため `0` になります。どのセルがそれに当たるかは、Excel と同じく数式を入力した順序で決まります。循環を解消すると、同じ再計算で循環を読むセルも計算し直されます。

<SheetFigure figure="two-cell-cycle" />

どの場合も例外は発生せず、`recalc()` も値の読み取りも通常どおり戻ります。循環の見つけ方は [循環に含まれるセルを調べる](#circular-references) にあります。循環を意図する場合は反復計算を有効にしてください。

::: code-group

```js run [JavaScript]
import createFormulon from '@libraz/formulon'

const formulon = await createFormulon()
using wb = formulon.Workbook.createDefault()
const ws = wb.sheet(0)
ws.setNumber('A1', 5)
ws.setFormula('B1', '=A1+1')
ws.setFormula('C1', '=B1*2')
console.log(ws.getValue('B1'), ws.getValue('C1')) // 6 12
ws.setFormula('A1', '=B1+1') // A1 -> B1 -> A1 の循環ができる
console.log(ws.getValue('A1'), ws.getValue('B1'), ws.getValue('C1')) // 0 6 12
ws.setFormula('A1', '=10') // 循環を解消する
console.log(ws.getValue('A1'), ws.getValue('B1'), ws.getValue('C1')) // 10 11 22
```

```python run [Python]
from formulon import Workbook

with Workbook.create_default() as wb:
    ws = wb[0]
    ws["A1"] = 5
    ws["B1"] = "=A1+1"
    ws["C1"] = "=B1*2"
    print(ws["B1"], ws["C1"])  # 6.0 12.0
    ws["A1"] = "=B1+1"  # A1 -> B1 -> A1 の循環ができる
    print(ws["A1"], ws["B1"], ws["C1"])  # 0.0 6.0 12.0
    ws["A1"] = "=10"  # 循環を解消する
    print(ws["A1"], ws["B1"], ws["C1"])  # 10.0 11.0 22.0
```

:::

### 循環参照を含むワークブックの計算 {#cycle-calculation}

ワークブックに循環参照があり、計算モードが `Auto` か `AutoNoTable` の間は、ワークブックを変更する編集のたびに、戻る前に計算が行われます。Excel が編集ごとに計算するのと同じです。このため反復計算が有効なら、編集のたびに反復する循環が 1 回分解き進められます。対象の編集には、セルと範囲の書き込み、数式、行・列・シートの編集、名前の定義、テーブル、ピボット、ホスト関数の登録、ワークブックの設定（反復計算、計算モード、プロファイル、固定した時刻、日付システム、互換性バージョン、精度）が含まれます。循環参照のないワークブックは従来どおり、次の読み取り、保存、`recalc()` で計算します。

明示的な再計算（`recalc()`、`recalcFull()` と並列版）は、再計算待ちのセルがなくても、反復する循環を設定した上限で 1 回ずつ解き進めます。`Auto` では、その前に保留中の編集を別の計算として処理します。値の読み取りと `save()` が循環を進めるのは、循環のセルが再計算待ちのときだけです。

複数の編集を 1 回の計算にまとめるには、計算モードを控えてから `Manual` に切り替え、編集を済ませてモードを戻します。戻したときに 1 回だけ計算されます。`setValues`（Python は `set_values`）による一括書き込みは、すでに 1 回の編集として扱われます。

::: code-group

```js run [JavaScript]
import createFormulon, { CalcMode } from '@libraz/formulon'

const formulon = await createFormulon()
using wb = formulon.Workbook.createDefault()
const ws = wb.sheet(0)
wb.updateIterative({ enabled: true, maxIterations: 1 })
ws.setFormula('A1', '=A1+1')
console.log(ws.getValue('A1')) // 1
ws.setNumber('B1', 1) // どこを編集しても循環が進む
console.log(ws.getValue('A1')) // 2
wb.recalc()
console.log(ws.getValue('A1')) // 3
const mode = wb.getCalcMode()
wb.setCalcMode(CalcMode.Manual)
ws.setNumber('B2', 1)
ws.setNumber('B3', 1)
wb.setCalcMode(mode) // ここで 1 回だけ計算する
console.log(ws.getValue('A1')) // 4
```

```python run [Python]
from formulon import CalcMode, Workbook

with Workbook.create_default() as wb:
    ws = wb[0]
    wb.update_iterative(enabled=True, max_iterations=1)
    ws["A1"] = "=A1+1"
    print(ws["A1"])  # 1.0
    ws["B1"] = 1  # どこを編集しても循環が進む
    print(ws["A1"])  # 2.0
    wb.recalc()
    print(ws["A1"])  # 3.0
    mode = wb.get_calc_mode()
    wb.set_calc_mode(CalcMode.MANUAL)
    ws["B2"] = 1
    ws["B3"] = 1
    wb.set_calc_mode(mode)  # ここで 1 回だけ計算する
    print(ws["A1"])  # 4.0
```

:::

計算は編集の中で行われるため、変更を適用したあとに、その計算のエラーで編集が失敗することがあります。このとき計算のコードを持つ `FormulonError` が送出され（Python では `RecalcError` などのサブクラス）、エラーの `context` に `edit=applied` が含まれます。変更はワークブックに入っており、失敗したのは計算だけです。`OFFSET` や `INDIRECT` などの動的参照、スピル、`IF` の分岐の切り替わりだけで閉じる循環は、編集の中ではなく次の読み取りで計算されます。

### 循環に含まれるセルを調べる {#circular-references}

`ws.listCircularReferences()`（Python は `list_circular_references()`）は、解決されていない循環参照に含まれるシート上のセルを、行優先の順に `{ row, col }` で返します。該当するセルがなければ空のリストです。

Excel のステータスバーは循環のセルを 1 つだけ示しますが、どのセルになるかは数式を入力した順序で決まり、その順序はワークブックに記録されません。そのため Formulon は循環のセルをすべて返します。

循環を読むだけのセルは含みません。シートをまたぐ循環は、各シートでそのシートのセルだけを返します。`Auto` では先に計算し、反復計算が有効な間は何も返しません。描画のたびではなく、一覧を表示するときに呼んでください。

読み込んだワークブックは、再計算の前から循環を返します。保存時には、Excel と同じく、循環参照のセルとそれを読むセルに常に計算する印（`.xlsx` では `ca="1"`、`.xlsb` では常時計算のフラグ）が付き、読み込み時にはその印から一覧を作ります。

::: code-group

```js run [JavaScript]
import createFormulon from '@libraz/formulon'

const formulon = await createFormulon()
using wb = formulon.Workbook.createDefault()
const ws = wb.sheet(0)
ws.setFormula('C2', '=A1')
ws.setFormula('A1', '=B3')
ws.setFormula('B3', '=C2')
ws.setFormula('D1', '=A1+1') // reads the cycle, is not part of it
console.log(ws.listCircularReferences().map(({ row, col }) => [row, col])) // [ [ 0, 0 ], [ 1, 2 ], [ 2, 1 ] ]
wb.updateIterative({ enabled: true })
console.log(ws.listCircularReferences().length) // 0
```

```python run [Python]
from formulon import Workbook

with Workbook.create_default() as wb:
    ws = wb[0]
    ws["C2"] = "=A1"
    ws["A1"] = "=B3"
    ws["B3"] = "=C2"
    ws["D1"] = "=A1+1"  # reads the cycle, is not part of it
    print([(c.row, c.col) for c in ws.list_circular_references()])  # [(0, 0), (1, 2), (2, 1)]
    wb.update_iterative(enabled=True)
    print(len(ws.list_circular_references()))  # 0
```

:::

下のパネルは、ここで説明した 3 つの引数をそのまま操作できる形で、2 セルの循環を解きます。`maxChange` を小さくするほど、そこへ収まるまでの走査回数は増えます。収束に必要な回数より小さい上限を選ぶと解が途中で打ち切られ、最終残差が判定線の上にあるまま未収束として報告されます。

<IterativeDemo />
