---
description: 編集内容を最新の計算結果に反映する再計算の仕組みです。依存関係の追跡、全体再計算と部分再計算、時刻の固定、反復計算、What-If データテーブルを扱います。
---

# 再計算

再計算はワークブックの編集を更新済みの計算値へ反映する工程です。WASM・Python・Native Node・CLI・MCP のいずれも同じ再計算コアを経由するため、実行入口による挙動のずれは起きない設計になっています。

次のように、3 つのセルが数式でつながっているとします。

| セル | 内容 | 全体再計算後の値 |
| --- | --- | --- |
| `A1` | `10` | `10` |
| `B1` | `=A1*2` | `20` |
| `C1` | `=B1+1` | `21` |

`A1` を `12` に変更すると、`B1` と `C1` は再計算待ちになりますが、再計算するまではキャッシュ値 `20` と `21` のままです。全体の `recalc()` が成功すると `24` と `25` に更新されます。ワークブック全体の値を使う前に再計算が必要なのはこのためです。部分再計算は、指定したセルとその数式が読むセルだけを更新します。

再計算は常に明示的です。読み取り（`getValue`、`getValues`、`getDisplayText`）が返すのは最後の全体 `recalc()` または `recalcParallel()` の時点の値で、新たに評価した値ではありません。`wb.hasDirtyCells()`（Python は `has_dirty_cells()`）は、それ以降に編集があったかを返します。対象はセル、名前、プロファイル、行・列・シートの編集で、揮発性関数は含みません。`=NOW()` だけを持つワークブックは `recalc()` の後に `false` を返します。数式を持つワークブックは、読み込んだ数式が再計算待ちで始まるため、`load()` の直後に `true` を返します。`recalcViewport` は必要なセルを計算しますが再計算待ちの集合は縮まないため、指定した矩形の外に残った依存セルがあればフラグは `true` のままです。失敗した `recalc()` はフラグを残します。反復計算の進捗コールバックの中から呼ぶと、ほかの `Workbook` メソッドと同じく `StatusCode.GraphRecalcReentrant` の `FormulonError` を投げます。

::: info 用語: dependency graph（依存関係グラフ）
数式から構築される有向グラフです。各数式セルは参照しているセル・定義名・外部リンクを指しており、エンジンはこれを使って計算順序を決めます。
:::

::: info 用語: dirty cell（再計算待ちのセル）
そのセルが参照しているセル（参照元セル）の値が変わったため、計算値が古い可能性があるとエンジンがマークしたセルです。全体再計算はこの集合を評価して再計算済みに戻します。
:::

::: info 用語: 揮発性関数 (volatile function)
引数以外のもの（時刻、乱数、ワークブックの構造など）に値が依存する関数です。引数が変わらなくても再計算のたびに評価され、その関数の値を使うセル（参照先セル）も毎回再計算待ちになります。
:::

## エンジンが管理する状態

| 状態 | 用途 |
| --- | --- |
| 依存関係グラフ | 数式セル・定義名・テーブル・外部リンク間の前向き / 後ろ向きエッジ |
| 再計算待ちのセル（dirty） | 読み取り前に再評価が必要なセル |
| 揮発性関数 | `NOW` / `TODAY` / `RAND` / `RANDBETWEEN` / `RANDARRAY` / `OFFSET` / `INDIRECT` / `INFO` / `CELL` / `FORMULATEXT` / `SHEET` / `SHEETS`。常に再計算待ちとして扱います |
| ワークブックの時計 | `NOW`、`TODAY`、ピボットの相対期間フィルターで共有する任意の現地時刻 |
| 反復計算の設定 | 循環参照を許容するための反復計算の有効化・最大回数・収束しきい値 |
| 動的配列のスピル形状 | 起点セルごとの結果形状。参照先セルの再形状・無効化に使います |
| 計算モード | Excel の自動 / 手動 / 自動（データテーブル以外）の設定。往復保存のために保持するだけで、モードに関係なく、エンジンはホストが `wb.recalc()` か `ws.recalcViewport()` を呼んだときだけ再計算します。`recalc()` の計算内容を変えるのは `AutoNoTable` だけで、[データテーブル](#what-if-data-tables)を飛ばします |
| データテーブル | What-If の `TABLE()` の範囲。処理対象があった `recalc()` の後で再計算されます |

<DiagramLayers :layers="[
  { title: '編集', nodes: [{ label: '編集 / set_cell', note: 'セルの値や数式を変更' }, { label: '揮発性関数', note: 'NOW・RAND・INDIRECT・…' }] },
  { title: '再計算待ちの追跡', nodes: [{ label: '再計算待ちのマーク', note: '依存関係グラフを逆向きに辿る' }] },
  { title: '再計算', nodes: [{ label: 'recalc / recalcViewport', note: '再計算待ちすべて、または要求範囲' }] },
  { title: 'セル単位', nodes: [{ label: '通常の結果', note: '値を書き込む' }, { label: '動的配列', note: 'スピル形状と依存先を更新' }] },
  { title: '完了', nodes: [{ label: '再計算済みに戻す', note: '全体再計算なら待機セルをすべて解消' }] }
]" label="編集と揮発性関数がセルを再計算待ちにし、再計算が値の書き込みやスピル形状の更新を行ってから再計算済みに戻す" caption="recalcViewport は要求したセルだけを最新にし、再計算待ちをすべて解消するのは全体の recalc() だけです。" />

この依存関係グラフは `Sheet` ハンドルから読み出すこともできます。`C1 = B1+1` の場合、`ws.getPrecedents(0, 2, 1)` は C1 が読むセル `B1`（参照元セル）を返します。`B1 = A1*2` の場合、`ws.getDependents(0, 1, 1)` は B1 を読む数式セル `C1`（参照先セル）を返します。どちらも `(row, col, depth)` を受け取り、`{ sheet, row, col }` のノードを返します。Python では `ws.get_precedents()` と `ws.get_dependents()` で、`depth` の既定値は `1` です。下のパネルで数式を並べたシートのセルを選ぶと、矢印はこの 2 つの呼び出しが返したアドレスから描かれます。`depth` を上げると、`D1` の背後にある数式セルを順にたどり、最終的に A 列の定数まで確認できます。

<TraceDemo />

## 全体再計算と部分再計算

`recalc()` はすべての再計算待ちセルをトポロジカル順で再評価します。セルは決まった順序で訪問されるため、スピルの勝者や従来の配列ブロックは実行のたびに同じ結果になります。`ws.recalcViewport(rect)`（Python は `ws.recalc_viewport(rect)`）は、そのシートの指定した矩形を最新にするために必要な数式セルと、その数式が読む参照元セルを再計算し、再計算したセル数を返します。対象範囲外の再計算待ちセル（直前に再計算したセルを読む参照先セルを含む）は、古いキャッシュ値を保持したまま再計算待ちとして残ります。後で全体再計算を行うか、そのセルを含む依存関係の範囲を部分再計算すると更新されます。表示したい出力セルを指定し、ワークブック全体を更新するときは `recalc()` を使ってください。

矩形は `CellRect` で、境界は両端を含みます。たとえば `B1` が `A1` を、`C1` が `B1` を参照している場合、`A1` の編集後に `B1:C1` を指定すると、表示する 2 セルと参照元セル `A1` が更新されます。

::: code-group

```ts [JavaScript]
const ws = wb.sheet(0)
const recomputed = ws.recalcViewport({ firstRow: 0, firstCol: 1, lastRow: 0, lastCol: 2 })
console.log(`recomputed ${recomputed} cell(s)`)
```

```python [Python]
from formulon import CellRect

ws = wb[0]
recomputed = ws.recalc_viewport(CellRect(0, 1, 0, 2))  # first_row, first_col, last_row, last_col
print(f"recomputed {recomputed} cell(s)")
```

:::

## 時計に依存する計算の固定

ワークブックに固定した時計がない場合、`NOW()`、`TODAY()`、ピボットの相対期間フィルターはホストの時計を読み取ります。読み取りごとに別の時刻になる可能性があり、日付が変わる境界では 1 回の再計算の中でも結果が一致しないことがあります。固定時刻を設定すると、すべてが 1 つの現地時刻を共有して再現可能な再計算になります。

固定時刻は `Workbook` が保持します。JavaScript では `wb.getPinnedNow()` と `wb.setPinnedNow(time)` を使います。`time` は `CivilTime`（`year`、`month`、`day`、`hour`、`minute`、`second`）で、`null` を渡すと固定を解除します。ホストの時計を使う状態では getter が `null` を返します。Python では `wb.get_pinned_now()` と `wb.set_pinned_now(t)` を使い、引数は timezone を持たない `datetime.datetime` または `None` です。CLI では `--now <date[Thh:mm:ss]>` を指定します。

::: code-group

```ts [JavaScript]
wb.setPinnedNow({ year: 2026, month: 8, day: 19, hour: 12, minute: 0, second: 0 })
wb.recalc()
console.log(wb.getPinnedNow()) // { year: 2026, month: 8, day: 19, hour: 12, minute: 0, second: 0 }
wb.setPinnedNow(null)
console.log(wb.getPinnedNow()) // null
```

```python [Python]
import datetime

wb.set_pinned_now(datetime.datetime(2026, 8, 19, 12, 0, 0))
wb.recalc()
print(wb.get_pinned_now())  # 2026-08-19 12:00:00
wb.set_pinned_now(None)
print(wb.get_pinned_now())  # None
```

:::

固定時刻はタイムスタンプではなく現地時刻の各フィールドとして保持するため、タイムゾーンの解釈はありません。不正な値は `FormulonError`（`StatusCode.InvalidArgument`）になります。`setPinnedNow()` は 1900–9999 の範囲外の年、1–12 の範囲外の月、その月に存在しない日、0–23 の範囲外の時、0–59 の範囲外の分 / 秒を拒否し、不正な値を別の日付へ繰り上げません。固定時刻の設定・解除はすべての数式セルを再計算待ちにし、依存する派生ピボット結果を消去しますが、`recalc()` を実行するまではキャッシュ値を再計算しません。固定時刻はファイル状態ではなくモデル状態です。保存時には記録されず、読み込み直後のワークブックは固定されていないためホストの時計に従います。

## ワークブック全体の無効化

反復計算の設定、Excel 互換性プロファイル、固定時計を変更すると、すべての数式セルを再計算待ちにします。コンテキストに依存する変更では、それに依存する派生ピボット結果も消去します。数式と依存するピボット結果を更新するには `recalc()` を呼び出してください。実効値が同じ設定は何もしません。

## 計算設定の保存

計算モード（`wb.getCalcMode()` / `wb.setCalcMode()`。値は `CalcMode.Auto`、`Manual`、`AutoNoTable`。Python では `get_calc_mode()` / `set_calc_mode()`）と反復計算の設定は、ワークブックを開いている間の状態です。計算モードはファイルに保存される設定です。エンジンが再計算するのは `recalc()` を呼んだときだけで、`Auto` でも自動では計算しません。ホストの UI にモードを表示することはできますが、`AutoNoTable` 以外ではエンジンはモードに従って動作を変えません。

`<calcPr>` のほかの設定にも型付きのアクセサーがあり、要素の属性はすべて再保存後も保持されます。

| 設定 | JavaScript（`wb`） | Python（`wb`） |
| --- | --- | --- |
| 表示桁数で計算（`fullPrecision`。メタデータのみ） | `getFullPrecision()` / `setFullPrecision(value)` | `get_full_precision()` / `set_full_precision(value)` |
| 保存前に再計算（`calcOnSave`。既定はオン） | `getCalcOnSave()` / `setCalcOnSave(value)` | `get_calc_on_save()` / `set_calc_on_save(value)` |
| 参照形式（`refMode`） | `getRefMode()` / `setRefMode(RefMode.A1 \| RefMode.R1C1)` | `get_ref_mode()` / `set_ref_mode(mode)` |
| 1904 日付システム（`<workbookPr date1904>`） | `getDate1904()` / `setDate1904(value)` | `get_date1904()` / `set_date1904(value)` |

フラグの getter は `boolean`（Python は `bool`）を、参照形式の getter は `RefMode` を返します。`setDate1904()` は保存済みのシリアル値を変換せずに日付システムを切り替えるため、すべての日付が 1462 日ずれます。

XLSX はこれらを `<calcPr>` と `<workbookPr>` に保存します。XLSB ライターは `BrtCalcProp` と `BrtWbProp` として出力するので、手動計算や反復計算の設定はバイナリ保存でも残ります。XLSB が省略するものは [ファイル形式](/ja/workbook/file-formats) を参照してください。

## What-If データテーブル {#what-if-data-tables}

What-If データテーブル（`<f t="dataTable">`）は、値に固定されずモデルとして保持されます。シートは各テーブルの結果範囲・向き・入力セルを保持し、保存時には起点セルに数式を書き戻します。代入する値は結果範囲の上の行と左の列に置きます。1 変数テーブルは行入力セルか列入力セルのどちらかを持ち、2 変数テーブルは両方を持ちます。

`recalc()` は、各値を入力セルに代入し、それを参照するセルを再計算して入力を元に戻す手順で結果セルを埋めます。`CalcMode.AutoNoTable` のときは `wb.recalcDataTables()`（`recalc_data_tables()`）を呼ぶまで結果セルに触れません。この呼び出しはモードに関係なく、すべてのテーブルをその場で計算します。`ws.recalcViewport()` はデータテーブルを計算しません。

::: code-group

```ts [JavaScript]
// 列入力セル B1 に A3:A5 の値を代入し、B3:B5 に =B1*2 の結果を入れる
const ws = wb.sheet(0)
ws.setNumber('B1', 10)
ws.setFormula('B2', '=B1*2') // 数式の行
ws.setValues('A3', [[1], [2], [3]])
ws.addDataTable({
  rect: { firstRow: 2, firstCol: 1, lastRow: 4, lastCol: 1 },
  colInput: { row: 0, col: 1 },
})
wb.recalc()
console.log(ws.getValue('B4')) // { kind: 1, number: 4 }
console.log(ws.getDataTable(3, 1)?.twoDimensional) // false
```

```python [Python]
from formulon import CellRect

ws = wb[0]
ws.set_number("B1", 10)  # 列入力セル
ws.set_formula("B2", "=B1*2")  # 数式の行
ws.set_values("A3", [[1], [2], [3]])
ws.add_data_table(CellRect(2, 1, 4, 1), col_input=(0, 1))  # first_row, first_col, last_row, last_col
wb.recalc()
print(ws.get_value("B4").to_python())  # 4.0
print(ws.get_data_table(3, 1).two_dimensional)  # False
```

:::

- `ws.addDataTable({ rect, rowInput, colInput })` / `ws.add_data_table(rect, row_input=..., col_input=...)` は結果範囲にテーブルを作ります。範囲の上に行、左に列が必要で、入力セルは範囲の外になければなりません。満たさない場合や、別のテーブルと重なる場合は `FormulonError`（`StatusCode.DataTableInvalid`、8005）を投げます。結果セルは次の再計算まで `0` を返します。
- `ws.getDataTable(row, col)` / `get_data_table(row, col)` は、結果範囲にそのセルを含むテーブルを返します（該当がなければ `null`、Python は `None`）。`ws.removeDataTable(row, col)` はテーブルを削除し、結果セルを空にします。
- 結果範囲へのセル書き込みは `StatusCode.PreconditionFailed`（「cannot change part of a data table」）で拒否されます。結果範囲、または見出しの行・列に食い込む行・列の挿入と削除も同じ `StatusCode` で拒否されます。ブロック全体を削除するとテーブルも削除されます。外側の編集では範囲と入力セルが移動します。
- 入力セルを削除すると、その入力は `deleted` になり、テーブルは `#REF!` に評価されます。
- 結果セルは、数式ゲッターでは `=TABLE(row_input,col_input)` と報告されます。`FORMULATEXT` は配列数式と同様に `{=TABLE(...)}` を返し、`ISFORMULA` は `TRUE` です。

データテーブルは XLSX と XLSB の両方で往復保存でき、XLSB では `BrtTable` として書き出されます。

## 存在しないシートへの参照を回復する

参照先のシートが存在しない状態で入力した数式は、最初は `#REF!` になります。そのシートを追加するか、既存のシートを参照名へ変更すると、影響を受ける数式を再解析して依存関係を再構築します。値を書き込んだ後に `recalc()` を呼ぶと結果が得られ、その後の編集も依存関係に従って伝播します。直接参照、範囲、3-D 範囲、定義名の別名、スピル参照が回復対象で、無関係なスピルは保持されます。

## `INDIRECT` と R1C1 参照

`INDIRECT(ref_text, FALSE)` は `ref_text` を R1C1 文字列として解析します。絶対参照は `R5C2` のように書き、相対軸は `R[-1]C` のように数式を置いたセルを基準に解決します。`R` または `C` だけを指定すると現在の行または列を表し、1 軸だけを持つ端点はもう一方の軸全体を対象にします（`R5` は `5:5` と同じく 5 行全体です）。`a1` 引数はフォールバックを追加するのではなく文法を選択するため、`FALSE` に A1 文字列を渡した場合と、`TRUE` に R1C1 文字列を渡した場合は `#REF!` になります。相対 R1C1 文字列を、基準となる数式セルを持たないアドホック評価入口から評価した場合も `#REF!` になります。

## 反復計算

利息計算や goal-seek のように意図的な循環参照を持つワークブックでは反復計算を有効にします。エンジンは独立した循環部分をまとめて走査し、ワークブック全体の変化量を判定します。最大変化量が許容値を下回るか上限回数に達した時点で停止します。

::: code-group

```ts [JavaScript]
wb.setIterative({ enabled: true, maxIterations: 100, maxChange: 0.001 })
wb.setIterativeProgress((iteration, maxResidual) => {
  console.log(`iteration ${iteration}, max residual ${maxResidual}`)
  return true // false で計算を中断
})
wb.recalc()
console.log(wb.getIterative()) // { enabled: true, maxIterations: 100, maxChange: 0.001 }
```

```python [Python]
wb.set_iterative(enabled=True, max_iterations=100, max_change=0.001)
wb.recalc()
print(wb.get_iterative())  # IterativeSettings(enabled=True, max_iterations=100, max_change=0.001)
```

:::

`wb.setIterativeProgress(callback)` は、循環しているセルを 1 回走査するたびに `(iteration, maxResidual, maxIterations)` で呼ばれるコールバックを登録します。`null` を渡すと解除します。上限そのものは `setIterative()` のパッチのフィールドで指定し、省略したフィールドは保存済みの値のままなので、`wb.setIterative({ enabled: false })` は上限を保ったまま反復計算だけを切り替えます。このコールバックは JavaScript でのみ使えます。コールバックはソルバーがワークブックを走査途中で保持している間に実行されるため、そのワークブックのメソッドを呼んではいけません。読み取りを含め、呼び出すと `code` が `StatusCode.GraphRecalcReentrant`（4005）の `FormulonError` が投げられ、何も変更されません。Python の `set_iterative()` は同じ 3 つのフィールドをキーワード専用引数として受け取ります。

`wb.getIterative()` は `{ enabled, maxIterations, maxChange }` を返します。Python の `get_iterative()` は `enabled`、`max_iterations`、`max_change` を持つ `IterativeSettings` レコードを返します。`maxIterations` を設定すると値は `32767` までに制限され、getter は制限後の値を返します。読み込んだワークブックの `iterateCount` がそれを超えている場合も同じ上限が適用されます。ホスト UI に実際に使われる値を表示するときは、設定後に読み戻してください。

`maxChange` が有限でない値だと、`FormulonError`（`StatusCode.InvalidArgument`）を投げます。負の `maxChange` は JavaScript では無視され、保存済みの値は変わりません。Python は `ValueError` を送出します。`maxIterations` は、JavaScript では整数の `Number` でない値（小数、`NaN`、数値文字列）に `TypeError` を、`[0, 2147483647]` の範囲外に `RangeError` を投げます。受け付けた値はその後 `[1, 32767]` に制限されます。Python は `max_iterations` の小数、`NaN`、数値以外の値に `TypeError` を、範囲外の値に `ValueError` を送出します。

::: warning 反復計算を無効にした循環は要確認
反復計算が無効な場合、数式セルが 1 つだけの循環（例: `A1` に `=A1+1`）は `0` を保持し、複数セルを含む循環は `#REF!` になります。`OFFSET` や `INDIRECT` などの動的参照を通る循環では、直前のキャッシュ値が残る場合があります。これらはホスト側の例外ではなく、`recalc()` は例外を投げずに戻ります。循環参照を意図する場合は反復計算を明示的に有効にしてください。
:::

下のパネルは、ここで説明した 3 つの引数をそのまま操作できる形で、2 セルの循環を解きます。`maxChange` を小さくするほど、そこへ収まるまでの走査回数は増えます。収束に必要な回数より小さい上限を選ぶと解が途中で打ち切られ、最終残差が判定線の上にあるまま未収束として報告されます。

<IterativeDemo />

## 速さより正しさ

すべての再計算は tree-walker で行います。リリース・開発・テストビルドには評価器と評価経路が 1 つだけあります。互換性の判定には Excel から取得したゴールデンデータ（コミット済みの参照値）を使い、これと一致しない速度最適化は受け付けません。

## 次に読むもの

- [数式エンジン](/ja/workbook/formula-engine) ─ 値の種類・座標・エラー伝播
- [動的配列](/ja/workbook/dynamic-arrays) ─ スピル形状と再計算の関係
- [Oracle テスト](/ja/compatibility/oracle-testing) ─ 参照値の取得方法
