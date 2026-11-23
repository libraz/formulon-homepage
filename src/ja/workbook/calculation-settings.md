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

::: warning 反復計算を無効にした循環は要確認
反復計算が**無効**な場合、数式セルが 1 つだけの循環（例: `A1` に `=A1+1`）は `0` を保持し、複数セルを含む循環は `#REF!` になります。`OFFSET` や `INDIRECT` などの動的参照を通る循環では、直前のキャッシュ値が残る場合があります。これらはホスト側の例外ではなく、`recalc()` は例外を投げずに戻ります。循環参照を意図する場合は反復計算を明示的に有効にしてください。
:::

### 循環に含まれるセルを調べる {#circular-references}

`ws.listCircularReferences()`（Python は `list_circular_references()`）は、解決されていない循環参照に含まれるシート上のセルを、行優先の順に `{ row, col }` で返します。該当するセルがなければ空のリストです。

Excel のステータスバーは循環のセルを 1 つだけ示しますが、どのセルになるかは数式を入力した順序で決まり、その順序はワークブックに記録されません。そのため Formulon は循環のセルをすべて返します。

循環を読むだけのセルは含みません。シートをまたぐ循環は、各シートでそのシートのセルだけを返します。`Auto` では先に計算し、反復計算が有効な間は何も返しません。描画のたびではなく、一覧を表示するときに呼んでください。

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
