---
description: 編集内容を最新の計算結果に反映する再計算の仕組みです。依存関係の追跡、全体再計算と部分再計算、時刻の固定、What-If データテーブルを扱います。
---

# 再計算

再計算はワークブックの編集を更新済みの計算値へ反映する工程です。WASM・Python・Native Node・CLI・MCP のいずれも同じ再計算コアを経由するため、実行入口による挙動のずれは起きない設計になっています。

<CellFeatureDemo feature="recalculation" />

## できること

- 入力値を編集し、それに依存するセルを再計算する: [編集から更新までの流れ](#編集から更新までの流れ)
- 計算モードで、どの呼び出しが再計算待ちのセルを計算するかを選ぶ: [計算が行われるタイミング](#when-calculation-runs)
- 古くなった値を見分ける: [古くなった値を見分ける](#stale-values)
- 再計算待ちのセルをすべて計算するか、範囲に必要な分だけ計算する: [全体再計算と部分再計算](#full-vs-partial-recalculation)
- `NOW()` と `TODAY()` を 1 つの時刻に固定して再計算を再現可能にする: [時計に依存する計算の固定](#pinning-clock-dependent-calculations)
- What-If データテーブルを値に固定せず、モデルとして保持する: [What-If データテーブル](#what-if-data-tables)

## 編集から更新までの流れ

次のように、3 つのセルが数式でつながっているとします。

| セル | 内容 | 全体再計算後の値 |
| --- | --- | --- |
| `A1` | `10` | `10` |
| `B1` | `=A1*2` | `20` |
| `C1` | `=B1+1` | `21` |

<SheetFigure figure="dirty-chain" />

`A1` を `12` に変更すると、`B1` と `C1` は再計算待ちになり、エンジンが計算するまではキャッシュ値 `20` と `21` のままです。

既定の Auto モードでは、値の読み出しやワークブックの保存のときに計算されるので、`recalc()` を呼ばなくても `ws.getValue('C1')` は `25` を返します。`recalc()` は再計算待ちのセルを好きな時点で計算する呼び出しで、Manual モードでは唯一の契機です。部分再計算は、指定したセルとその数式が読むセルだけを更新します。

セルは、編集や読み込みによって計算結果が古くなると再計算待ち（dirty）になります。計算が処理するのは、この再計算待ちのセルです。（キャッシュの変更でシートのセルが古くなったピボットは、別に「保留」と呼びます。[ピボットテーブル](/ja/workbook/pivots)を参照してください。）

`wb.hasDirtyCells()`（Python は `has_dirty_cells()`）は、最後の全体計算以降に編集があったかを返します。対象はセル、名前、プロファイル、行・列・シートの編集で、揮発性関数は含みません。`=NOW()` だけを持つワークブックは計算の後に `false` を返します。

`load()` の直後に `true` を返すのは、数式が再計算待ちで読み込まれるファイルと、再計算の印を付けた数式やキャッシュ値のない数式を持つファイルです（[ファイルに保存された値を読む](#reading-the-values-stored-in-a-file)を参照）。

`recalcViewport` は必要なセルを計算しますが再計算待ちの集合は縮まないため、指定した範囲の外に残った依存セルがあればフラグは `true` のままです。失敗した計算はフラグを残します。

反復計算の進捗コールバックや [ホスト関数](/ja/tasks/host-functions) のコールバックの中から `recalc()` を呼ぶと、ほかの `Workbook` メソッドと同じく `StatusCode.GraphRecalcReentrant` の `FormulonError` を投げます。

## 計算が行われるタイミング {#when-calculation-runs}

計算が行われる呼び出しは、計算モード（`CalcMode`）で決まります。

| `CalcMode` | 値の読み出しと `save()` | `recalc()` |
| --- | --- | --- |
| `Auto`（既定） | 先に再計算待ちのセルを計算する | その場で計算する |
| `AutoNoTable` | `Auto` と同じ。ただし[データテーブル](#what-if-data-tables)は飛ばす | データテーブルも飛ばす。`recalcDataTables()` で計算する |
| `Manual` | 保存済みの値を返す（値のないセルは `null`）。`save()` は `calcOnSave` がオンのときだけ計算する | 計算する |

読み出しとは、値の getter（`getValue`、`getValues`、`getTypedValue`、`getDisplayText`、`listCells`、`getCellsInRange`、`iterRows`）と数式評価です。計算を伴う読み出しは、計算が失敗すると `StatusCode.Graph*`（4000〜4006）で失敗することがあります。たとえば進捗コールバックからの再入です。完了しなかったセルは再計算待ちのまま残り、次の読み出しで再試行されます。

`recalc()` を呼ぶのは次のときです。

- ワークブックが Manual モードで、ほかに計算の契機がない。
- 計測する区間の前や、失敗を処理する `try` の中など、決まった時点で計算したい。
- 並列スケジューラー（`recalcParallel`）や反復計算の進捗コールバックを、ワークブック全体について 1 回だけ動かしたい。

`recalcViewport` は 1 つの範囲に必要なセルだけを計算します。[全体再計算と部分再計算](#full-vs-partial-recalculation)を参照してください。

循環参照を含むワークブックは、これより多く計算します。`Auto` と `AutoNoTable` では編集のたびに戻る前に計算し、`recalc()` は再計算待ちのセルがなくても反復する循環を 1 回ずつ解き進めます。詳しくは [循環参照を含むワークブックの計算](/ja/workbook/calculation-settings#cycle-calculation) を参照してください。

`wb.recalcFull()`（Python は `recalc_full()`、C は `fm_workbook_recalc_full`）は、Excel の完全な再計算と同じく、計算モードにかかわらず、すべてのシートのすべての数式を再計算待ちかどうかに関係なく計算します。保存された値のまま開いたファイルは、何かが再計算するまでその値を保ちます。それらをすべて計算し直すのがこの呼び出しです。

データテーブルは `recalc()` と同じく計算モードに従うので、`AutoNoTable` では `recalcDataTables()` を呼びます。失敗した呼び出しは、すべての数式を再計算待ちのまま残します。例外は `Auto` モードで循環参照を含むワークブックで、先に保留中の編集を計算します。その計算が失敗すると、すべての数式を再計算待ちにする前に戻ります。

`wb.recalcFullParallel(threadCount)`（WASM と Native Node、C は `fm_workbook_recalc_full_parallel`）は、同じ計算を並列スケジューラーで実行し、`recalcParallel` と同じく統計を返します。

### ファイルに保存された値を読む {#reading-the-values-stored-in-a-file}

ファイルは、Excel が開くときと同じように読み込みます。

| ファイル | 読み込み時 |
| --- | --- |
| Auto モードで保存されたファイルのうち、読み込み時の完全な再計算を求めるもの（`fullCalcOnLoad`）と、`calcId` が現在の Excel の付ける値と違うもの | すべての数式が再計算待ちになります。このため最初の読み出しか `save()` で再計算され、ファイルが持っていた値は置き換わります |
| それ以外のファイル | キャッシュ値を保ち、再計算待ちで始まるのは次の 2 種類の数式だけです。ファイルが再計算の印を付けた数式と、キャッシュ値を持たない数式です |
| Manual モードで保存されたファイル | Manual モードのまま、同じようにキャッシュ値を保ち、`fullCalcOnLoad` は無視します。この場合、最初の `recalc()` が再計算待ちの数式とそれを参照するセルを計算します |

保存された値のまま開いたファイルのすべての数式を計算し直すには `recalcFull()` を呼びます。

再計算待ちで読み込まれるファイルの値をそのまま読むには、読み込み直後に Manual モードへ切り替えます。さらに `wb.setCalcOnSave(false)` を設定すると、Manual モードの `save()` は保存済みの値を変えずに書き出します。Auto モードの `save()` は常に先に計算します。

::: code-group

```js run [JavaScript]
import createFormulon, { CalcMode } from '@libraz/formulon'

const formulon = await createFormulon()
let bytes
{
  using wb = formulon.Workbook.createDefault()
  const ws = wb.sheet(0)
  ws.setNumber('A1', 10)
  ws.setFormula('B1', '=A1*2')
  wb.recalc()
  // Change the input without recomputing and save the stored values as they are.
  wb.setCalcMode(CalcMode.Manual)
  wb.setCalcOnSave(false)
  ws.setNumber('A1', 20)
  bytes = wb.save()
}

using loaded = formulon.Workbook.load(bytes)
loaded.setCalcMode(CalcMode.Manual)
console.log(loaded.sheet(0).getValue('B1')) // 20
loaded.setCalcMode(CalcMode.Auto)
console.log(loaded.sheet(0).getValue('B1')) // 40
```

```python run [Python]
from formulon import CalcMode, Workbook

with Workbook.create_default() as wb:
    ws = wb[0]
    ws["A1"] = 10
    ws["B1"] = "=A1*2"
    wb.recalc()
    # Change the input without recomputing and save the stored values as they are.
    wb.set_calc_mode(CalcMode.MANUAL)
    wb.set_calc_on_save(False)
    ws["A1"] = 20
    data = wb.save()

with Workbook.load(data) as loaded:
    loaded.set_calc_mode(CalcMode.MANUAL)
    print(loaded[0]["B1"])  # 20.0
    loaded.set_calc_mode(CalcMode.AUTO)
    print(loaded[0]["B1"])  # 40.0
```

:::

### 古くなった値を見分ける {#stale-values}

`Manual` または `AutoNoTable` では、数式セルが入力の変更より古い値を持ったままになることがあります。`ws.isCellStale(row, col)`（A1 形式のアドレスも可。Python は `is_cell_stale()`）は、そうなっているかどうかを再計算せずに返すので、ホストはそのセルを区別して表示できます。

`ws.isCellStale` は次の場合に `false` を返します。

- `Auto` では、読み取りの前にセルを計算するため、常に `false` です。
- 数式のないセル、空のセル、スピル範囲のメンバーです。スピルはアンカーのセルに問い合わせてください。

未計算の編集が 1 つでもあるあいだは、Excel と同じく、すべての揮発性の数式（`NOW`、`RAND`、`OFFSET`、`INDIRECT` など）と、それを直接またはほかのセルを介して参照する数式も古い値として扱います。

Manual モードの保存は、先に再計算待ちの数式をすべて計算するので、古い値は残りません。ただし `wb.setCalcOnSave(false)`（Python は `set_calc_on_save(False)`）を設定している場合は計算しません。このときの保存は、Excel と同じく、古い値の数式すべてに再計算が必要という印を付け、ワークブックにも計算が完了していないという印を付けます。どちらの場合も、揮発性の数式とそれを参照する数式には再計算が必要という印を付けます。Manual モードで保存したファイルを読み込むと、印の付いた数式が再び古い値として扱われます。

::: code-group

```js run [JavaScript]
import createFormulon, { CalcMode } from '@libraz/formulon'

const formulon = await createFormulon()
using wb = formulon.Workbook.createDefault()
const ws = wb.sheet(0)
wb.setCalcMode(CalcMode.Manual)
ws.setValue('A1', 1)
ws.setFormula('B1', '=A1')
wb.recalc()
ws.setValue('A1', 2)
console.log(ws.isCellStale('B1'), ws.isCellStale('A1')) // true false
wb.recalc()
console.log(ws.isCellStale('B1')) // false
```

```python run [Python]
from formulon import CalcMode, Workbook

with Workbook.create_default() as wb:
    ws = wb[0]
    wb.set_calc_mode(CalcMode.MANUAL)
    ws["A1"] = 1
    ws["B1"] = "=A1"
    wb.recalc()
    ws["A1"] = 2
    print(ws.is_cell_stale("B1"), ws.is_cell_stale("A1"))  # True False
    wb.recalc()
    print(ws.is_cell_stale("B1"))  # False
```

:::

### 揮発性関数

`NOW`、`TODAY`、`RAND` などの揮発性関数は、編集や `recalc()` が計算するときに再評価されます。読み出しでは再評価されません。編集を挟まずに `=RAND()` を 2 回読むと、同じ数値が返ります。

::: info 用語: dependency graph（依存関係グラフ）
数式から構築される有向グラフです。各数式セルは参照しているセル・定義名・外部リンクを指しており、エンジンはこれを使って計算順序を決め、変更のあった部分だけを再計算します。
:::

::: info 用語: dirty cell（再計算待ちのセル）
そのセルが参照しているセル（参照元セル）の値が変わったため、計算値が古い可能性があるとエンジンがマークしたセルです。再計算はこの集合のセルを訪れて評価し、再計算済みに戻します。
:::

::: info 用語: 揮発性関数 (volatile function)
引数以外のもの（時刻、乱数、ワークブックの構造など）に値が依存する関数です。引数が変わらなくても再計算のたびに評価され、その関数の値を使うセル（参照先セル）も毎回再計算待ちになります。
:::

## エンジンが管理する状態

再計算エンジンは、編集をまたいで次の状態を保持します。

| 状態 | 用途 |
| --- | --- |
| 依存関係グラフ | 数式セル・定義名・テーブル・外部リンク間の前向き / 後ろ向きエッジ |
| 再計算待ちのセル（dirty） | 読み出しが現在の値を返すために再評価が必要なセル |
| 揮発性関数 | `NOW` / `TODAY` / `RAND` / `RANDBETWEEN` / `RANDARRAY` / `OFFSET` / `INDIRECT` / `INFO` / `CELL` / `FORMULATEXT` / `SHEET` / `SHEETS`。常に再計算待ちとして扱います |
| ワークブックの時計 | `NOW`、`TODAY`、ピボットの相対期間フィルターで共有する任意の現地時刻 |
| 反復計算の設定 | 反復計算の有効・無効、最大回数、循環するモデル向けの最大変化量 |
| 動的配列のスピル形状 | 起点セルごとの結果形状。参照先セルの再形状・無効化に使います |
| 計算モード | `Auto`、`Manual`、`AutoNoTable`。ファイルに保存されます。読み出しと保存が再計算待ちのセルを計算するかを決めます（[計算が行われるタイミング](#when-calculation-runs)を参照）。`AutoNoTable` は[データテーブル](#what-if-data-tables)を飛ばします |
| データテーブル | What-If の `TABLE()` の範囲。処理対象があった計算パスの後で再計算されます |

<DiagramLayers :layers="[
  { title: '編集', nodes: [{ label: '編集 / set_cell', note: 'セルの値や数式を変更' }, { label: '揮発性関数', note: 'NOW・RAND・INDIRECT・…' }] },
  { title: '再計算待ちの追跡', nodes: [{ label: '再計算待ちのマーク', note: '依存関係グラフを逆向きに辿る' }] },
  { title: '再計算', nodes: [{ label: '読み出し・保存・recalc・recalcViewport', note: '再計算待ちすべて、または要求範囲' }] },
  { title: 'セル単位', nodes: [{ label: '通常の結果', note: '値を書き込む' }, { label: '動的配列', note: 'スピル形状と依存先を更新' }] },
  { title: '完了', nodes: [{ label: '再計算済みに戻す', note: '全体計算なら待機セルをすべて解消' }] }
]" label="編集と揮発性関数がセルを再計算待ちにし、再計算が値の書き込みやスピル形状の更新を行ってから再計算済みに戻す" caption="recalcViewport は要求したセルだけを最新にし、再計算待ちをすべて解消するのは全体の計算だけです。" />

この依存関係グラフは `Sheet` ハンドルから読み出すこともできます。どちらも `(row, col, depth)` を受け取り、`{ sheet, row, col }` のノードを返します。Python では `ws.get_precedents()` と `ws.get_dependents()` で、`depth` の既定値は `1` です。

| 呼び出し | 例 | 返す値 |
| --- | --- | --- |
| `ws.getPrecedents(row, col, depth)` | `C1 = B1+1` の場合の `ws.getPrecedents(0, 2, 1)` | C1 が読むセル `B1`（参照元セル） |
| `ws.getDependents(row, col, depth)` | `B1 = A1*2` の場合の `ws.getDependents(0, 1, 1)` | B1 を読む数式セル `C1`（参照先セル） |

下のシートで `D2` の参照元、続けて `C2` の参照元をトレースすると、数式の連鎖を 1 セルずつ遡れます。さらに `A2` の参照先をトレースし、最後に矢印を削除します。

<CellFeatureDemo feature="trace" />

## 全体再計算と部分再計算 {#full-vs-partial-recalculation}

全体計算（`recalc()`、または読み出しや保存が行う計算）は、すべての再計算待ちセルをトポロジカル順で再評価します。セルは決まった順序で訪問されるため、スピルの勝者や従来の配列ブロックは実行のたびに同じ結果になります。

`ws.recalcViewport(rect)`（Python は `ws.recalc_viewport(rect)`）は、そのシートの指定した矩形を最新にするために必要な数式セルと、その数式が読む参照元セルを再計算し、再計算したセル数を返します。

対象範囲外の再計算待ちセル（直前に再計算したセルを読む参照先セルを含む）は、古いキャッシュ値を保持したまま再計算待ちとして残ります。後で Auto モードの読み出しを行うか、`recalc()` を呼ぶか、そのセルを含む依存関係の範囲を部分再計算すると更新されます。

表示したい出力セルを指定してください。Manual モードでワークブック全体を更新するときは `recalc()` を使います。

<DiagramFlow :steps="[
  { label: 'A1', note: '編集した' },
  { label: 'B1', note: 'A1 を参照。再計算される' },
  { label: 'C1', note: 'B1 を参照。再計算される' },
  { label: 'D1', note: 'C1 を参照。読み出されるまで再計算待ちのまま', tone: 'alt' }
]" label="A1 を編集します。B1 は A1 を、C1 は B1 を参照しており、recalcViewport('B1:C1') で両方が再計算されます。D1 は C1 を参照し、読み出されるまで再計算待ちのままです。" caption="A1 の編集後に recalcViewport('B1:C1') を呼ぶと、B1 と C1 が最新になり、D1 は直前のキャッシュ値のままです。" />

範囲は A1 形式の文字列か、境界を両端含みで表す `CellRect` です。上の連鎖では、`A1` の編集後に `B1:C1` を指定すると、表示する 2 セルが更新され、`D1` は読み出されるまで再計算待ちのままです。

::: code-group

```js run [JavaScript]
import createFormulon from '@libraz/formulon'

const formulon = await createFormulon()
using wb = formulon.Workbook.createDefault()
const ws = wb.sheet(0)
ws.setNumber('A1', 10)
ws.setFormula('B1', '=A1*2')
ws.setFormula('C1', '=B1+1')
ws.setFormula('D1', '=C1+1')
const recomputed = ws.recalcViewport('B1:C1')
console.log(`recomputed ${recomputed} cell(s)`) // recomputed 2 cell(s)
console.log(wb.hasDirtyCells()) // true
console.log(ws.getValue('D1')) // 22
console.log(wb.hasDirtyCells()) // false
```

```python run [Python]
from formulon import Workbook

with Workbook.create_default() as wb:
    ws = wb[0]
    ws["A1"] = 10
    ws["B1"] = "=A1*2"
    ws["C1"] = "=B1+1"
    ws["D1"] = "=C1+1"
    recomputed = ws.recalc_viewport("B1:C1")
    print(f"recomputed {recomputed} cell(s)")  # recomputed 2 cell(s)
    print(wb.has_dirty_cells())  # True
    print(ws["D1"])  # 22.0
    print(wb.has_dirty_cells())  # False
```

:::

## 時計に依存する計算の固定 {#pinning-clock-dependent-calculations}

ワークブックに固定した時計がない場合、`NOW()`、`TODAY()`、ピボットの相対期間フィルターはホストの時計を読み取ります。読み取りごとに別の時刻を観測する可能性があり、日付をまたぐ場合も同様です。

固定時刻を設定すると、すべてが 1 つの現地時刻を共有して再現可能な再計算になります。

固定時刻は `Workbook` が保持します。

| バインディング | 呼び出し |
| --- | --- |
| JavaScript | `wb.getPinnedNow()` と `wb.setPinnedNow(time)`。`time` は `CivilTime`（`year`、`month`、`day`、`hour`、`minute`、`second`）か `Date`（ローカルのゲッターで読み、ミリ秒は切り捨てます）で、`null` を渡すと固定を解除します。ホストの時計を使う状態では getter が `null` を返します |
| Python | `wb.get_pinned_now()` と `wb.set_pinned_now(t)`。引数は `datetime.datetime`、`datetime.date`（0 時）または `None` |
| CLI | `--now <date[Thh:mm:ss]>` |

::: code-group

```js run [JavaScript]
import createFormulon from '@libraz/formulon'

const formulon = await createFormulon()
using wb = formulon.Workbook.createDefault()
const ws = wb.sheet(0)
ws.setFormula('A1', '=TODAY()')
wb.setPinnedNow({ year: 2026, month: 8, day: 19, hour: 12, minute: 0, second: 0 })
console.log(ws.getValue('A1')) // 46253
console.log(wb.getPinnedNow()) // { year: 2026, month: 8, day: 19, hour: 12, minute: 0, second: 0 }
wb.setPinnedNow(null)
console.log(wb.getPinnedNow()) // null
```

```python run [Python]
import datetime

from formulon import Workbook

with Workbook.create_default() as wb:
    ws = wb[0]
    ws["A1"] = "=TODAY()"
    wb.set_pinned_now(datetime.datetime(2026, 8, 19, 12, 0, 0))
    print(ws["A1"])  # 46253.0
    print(wb.get_pinned_now())  # 2026-08-19 12:00:00
    wb.set_pinned_now(None)
    print(wb.get_pinned_now())  # None
```

:::

固定時刻はタイムスタンプではなく現地時刻の各フィールドとして保持するため、タイムゾーンの解釈はありません。

不正な値は `FormulonError`（`StatusCode.InvalidArgument`）になります。`setPinnedNow()` は 1900–9999 の範囲外の年、1–12 の範囲外の月、その月に存在しない日、0–23 の範囲外の時、0–59 の範囲外の分 / 秒を拒否し、不正な値を別の日付へ繰り上げません。

固定時刻の設定・解除はすべての数式セルを再計算待ちにし、依存する派生ピボット結果を消去します。キャッシュ値は、Auto モードの次の読み出しか `recalc()` で再計算されます。

固定時刻はファイル状態ではなくモデル状態です。保存時には記録されず、読み込み直後のワークブックは固定されていないためホストの時計に従います。

## ワークブック全体の無効化

反復計算の設定、Excel プロファイル、固定時計を変更すると、すべての数式セルを再計算待ちにします。

`Workbook.load` に渡したプロファイル（`{ profileId }`、Python は `profile_id=`）は変更として扱いません。ワークブックはそのプロファイルのもとで、ファイルが決める再計算待ちの状態のまま開くので、Manual モードで保存したファイルは自身の古い値の数式を保ちます。読み込んだ後に `setProfileId` でプロファイルを選ぶと、すべての数式が再計算待ちになります。

コンテキストに依存する変更では、それに依存する派生ピボット結果も消去します。数式と依存するピボット結果は、次の計算、つまり Auto モードの次の読み出しか `recalc()` で更新されます。実効値が同じ設定は何もしません。

## 互換性バージョン {#compatibility-version}

互換性バージョン、その他の計算設定、反復計算は [計算設定と反復計算](/ja/workbook/calculation-settings#compatibility-version) で説明しています。

## What-If データテーブル {#what-if-data-tables}

What-If データテーブル（`<f t="dataTable">`）は、値に固定されずモデルとして保持されます。シートは各テーブルの結果範囲・向き・入力セルを保持し、保存時には起点セルに数式を書き戻します。

代入する値は結果範囲の上の行と左の列に置きます。1 変数テーブルは行入力セルか列入力セルのどちらかを持ち、2 変数テーブルは両方を持ちます。

全体計算は、各値を入力セルに代入し、それを参照するセルを再計算して入力を元に戻す手順で結果セルを埋めます。

`CalcMode.AutoNoTable` のときは、`wb.recalcDataTables()`（`recalc_data_tables()`）を呼ぶまで計算はデータテーブルに触れません。この呼び出しはモードに関係なく、すべてのテーブルをその場で計算します。`ws.recalcViewport()` はデータテーブルを計算しません。

::: code-group

```js run [JavaScript]
import createFormulon from '@libraz/formulon'

const formulon = await createFormulon()
using wb = formulon.Workbook.createDefault()
const ws = wb.sheet(0)
// Column input B1 receives the values in A3:A5; B3:B5 holds =B1*2 results.
ws.setNumber('B1', 10)
ws.setFormula('B2', '=B1*2') // the formula row
ws.setValues('A3', [[1], [2], [3]])
ws.addDataTable({ range: 'B3:B5', columnInput: 'B1' })
console.log(ws.getValue('B4')) // 4
console.log(ws.getDataTable('B4')?.twoDimensional) // false
```

```python run [Python]
from formulon import DataTableInput, Workbook

with Workbook.create_default() as wb:
    ws = wb[0]
    # Column input B1 receives the values in A3:A5; B3:B5 holds =B1*2 results.
    ws["B1"] = 10
    ws["B2"] = "=B1*2"  # the formula row
    ws["A3:A5"] = [[1], [2], [3]]
    ws.add_data_table(DataTableInput(range="B3:B5", column_input="B1"))
    print(ws["B4"])  # 4.0
    print(ws.get_data_table("B4").two_dimensional)  # False
```

:::

- `ws.addDataTable({ range, rowInput, columnInput })` / `ws.add_data_table(DataTableInput(range=range, row_input=..., column_input=...))` は結果範囲にテーブルを作ります（`range` と入力セルは A1 形式の文字列でもレコード形式でも渡せ、読み取りが返す `DataTable` もそのまま渡せます）。範囲の上に行、左に列が必要で、入力セルは範囲の外になければなりません。満たさない場合や、別のテーブルと重なる場合は `FormulonError`（`StatusCode.DataTableInvalid`、8005）を投げます。結果セルは次の計算で埋まります。
- `ws.getDataTable(row, col)` / `get_data_table(row, col)` は、結果範囲にそのセルを含むテーブルを返します（該当がなければ `null`、Python は `None`）。`ws.removeDataTable(row, col)` はテーブルを削除し、結果セルを空にします。
- 結果範囲へのセル書き込みは `StatusCode.PreconditionFailed`（「cannot change part of a data table」）で拒否されます。結果範囲、または見出しの行・列に食い込む行・列の挿入と削除も同じステータスで拒否されます。ブロック全体を削除するとテーブルも削除されます。外側の編集では範囲と入力セルが移動します。
- 入力セルを削除すると、その入力は `deleted` になり、テーブルは `#REF!` に評価されます。
- 結果セルは、数式ゲッターでは `=TABLE(row_input,column_input)` と報告されます。`FORMULATEXT` は配列数式と同様に `{=TABLE(...)}` を返し、`ISFORMULA` は `TRUE` です。

データテーブルは XLSX と XLSB の両方で往復保存でき、XLSB では `BrtTable` として書き出されます。

## 存在しないシートへの参照を回復する

参照先のシートが存在しない状態で入力した数式は、最初は `#REF!` になります。そのシートを追加するか、既存のシートの名前を参照されている名前に変更すると、影響を受ける数式を再解析して依存関係を再構築します。次の計算で結果が得られ、その後の編集も依存関係に従って伝播します。

直接参照、範囲、3-D 範囲、定義名の別名、スピル参照が回復対象で、無関係なスピルは保持されます。

## `INDIRECT` と R1C1 参照

`INDIRECT(ref_text, FALSE)` は `ref_text` を R1C1 文字列として解析します。絶対参照は `R5C2` のように書き、相対軸は `R[-1]C` のように数式を置いたセルを基準に解決します。`R` または `C` だけを指定すると現在の行または列を表し、1 軸だけを持つ端点はもう一方の軸全体を対象にします（`R5` は `5:5` と同じく 5 行全体です）。

`a1` 引数はフォールバックを追加するのではなく文法を選択するため、`FALSE` に A1 文字列を渡した場合と、`TRUE` に R1C1 文字列を渡した場合は `#REF!` になります。相対 R1C1 文字列を、基準となる数式セルを持たないアドホック評価入口から評価した場合も `#REF!` になります。

## 速さより正しさ

すべての再計算は tree-walker で行います。リリース、開発、テストのどのビルドも、同じ評価器と評価経路を使います。互換性の判定には Excel から取得したゴールデンデータ（コミット済みの参照値）を使い、これと一致しない速度最適化は受け付けません。

## 次に読むもの

- [計算設定と反復計算](/ja/workbook/calculation-settings) — 計算モード、互換性バージョン、反復計算。
- [数式エンジン](/ja/workbook/formula-engine) — 値の種類、座標、エラー伝播。
- [動的配列](/ja/workbook/dynamic-arrays) — スピル形状と再計算の関係。
- [Oracle テスト](/ja/compatibility/oracle-testing) — 参照値の取得方法。
