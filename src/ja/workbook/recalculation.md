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

`A1` を `12` に変更すると、`B1` と `C1` は再計算待ちになり、エンジンが計算するまではキャッシュ値 `20` と `21` のままです。既定の Auto モードでは、値の読み出しやワークブックの保存のときに計算されるので、`recalc()` を呼ばなくても `ws.getValue('C1')` は `25` を返します。`recalc()` は再計算待ちのセルを好きな時点で計算する呼び出しで、Manual モードでは唯一の契機です。部分再計算は、指定したセルとその数式が読むセルだけを更新します。

セルは、編集や読み込みによって計算結果が古くなると再計算待ち（dirty）になります。計算が処理するのは、この再計算待ちのセルです。（キャッシュの変更でシートのセルが古くなったピボットは、別に「保留」と呼びます。[ピボットテーブル](/ja/workbook/pivots)を参照してください。）

`wb.hasDirtyCells()`（Python は `has_dirty_cells()`）は、最後の全体計算以降に編集があったかを返します。対象はセル、名前、プロファイル、行・列・シートの編集で、揮発性関数は含みません。`=NOW()` だけを持つワークブックは計算の後に `false` を返します。`load()` の直後に `true` を返すのは、数式が再計算待ちで読み込まれるファイルと、再計算の印を付けた数式やキャッシュ値のない数式を持つファイルです（[ファイルに保存された値を読む](#reading-the-values-stored-in-a-file)を参照）。`recalcViewport` は必要なセルを計算しますが再計算待ちの集合は縮まないため、指定した範囲の外に残った依存セルがあればフラグは `true` のままです。失敗した計算はフラグを残します。反復計算の進捗コールバックの中から `recalc()` を呼ぶと、ほかの `Workbook` メソッドと同じく `StatusCode.GraphRecalcReentrant` の `FormulonError` を投げます。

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

`wb.recalcFull()`（Python は `recalc_full()`、C は `fm_workbook_recalc_full`）は、Excel の完全な再計算と同じく、計算モードにかかわらず、すべてのシートのすべての数式を再計算待ちかどうかに関係なく計算します。保存された値のまま開いたファイルは、何かが再計算するまでその値を保ちます。それらをすべて計算し直すのがこの呼び出しです。データテーブルは `recalc()` と同じく計算モードに従うので、`AutoNoTable` では `recalcDataTables()` を呼びます。失敗した呼び出しは、すべての数式を再計算待ちのまま残します。`wb.recalcFullParallel(threadCount)`（WASM と Native Node、C は `fm_workbook_recalc_full_parallel`）は、同じ計算を並列スケジューラーで実行し、`recalcParallel` と同じく統計を返します。

### ファイルに保存された値を読む {#reading-the-values-stored-in-a-file}

ファイルは、Excel が開くときと同じように読み込みます。Auto モードで保存されたファイルのうち、読み込み時の完全な再計算を求めるもの（`fullCalcOnLoad`）と、`calcId` が現在の Excel の付ける値と違うものは、すべての数式が再計算待ちになります。このため最初の読み出しか `save()` で再計算され、ファイルが持っていた値は置き換わります。それ以外のファイルはキャッシュ値を保ち、再計算待ちで始まるのは次の 2 種類の数式だけです。ファイルが再計算の印を付けた数式と、キャッシュ値を持たない数式です。Manual モードで保存されたファイルは Manual モードのまま、同じようにキャッシュ値を保ち、`fullCalcOnLoad` は無視します。この場合、最初の `recalc()` が再計算待ちの数式とそれを参照するセルを計算します。保存された値のまま開いたファイルのすべての数式を計算し直すには `recalcFull()` を呼びます。再計算待ちで読み込まれるファイルの値をそのまま読むには、読み込み直後に Manual モードへ切り替えます。さらに `wb.setCalcOnSave(false)` を設定すると、Manual モードの `save()` は保存済みの値を変えずに書き出します。Auto モードの `save()` は常に先に計算します。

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

`Manual` または `AutoNoTable` では、数式セルが入力の変更より古い値を持ったままになることがあります。`ws.isCellStale(row, col)`（A1 形式のアドレスも可。Python は `is_cell_stale()`）は、そうなっているかどうかを再計算せずに返すので、ホストはそのセルを区別して表示できます。`Auto` では読み取りの前にセルを計算するため、常に `false` です。数式のないセル、空のセル、スピル範囲のメンバーは `false` を返すので、スピルはアンカーのセルに問い合わせてください。未計算の編集が 1 つでもあるあいだは、Excel と同じく、すべての揮発性の数式（`NOW`、`RAND`、`OFFSET`、`INDIRECT` など）と、それを直接またはほかのセルを介して参照する数式も古い値として扱います。Manual モードの保存は、先に再計算待ちの数式をすべて計算するので、古い値は残りません。ただし `wb.setCalcOnSave(false)`（Python は `set_calc_on_save(False)`）を設定している場合は計算しません。このときの保存は、Excel と同じく、古い値の数式すべてに再計算が必要という印を付け、ワークブックにも計算が完了していないという印を付けます。どちらの場合も、揮発性の数式とそれを参照する数式には再計算が必要という印を付けます。Manual モードで保存したファイルを読み込むと、印の付いた数式が再び古い値として扱われます。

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

この依存関係グラフは `Sheet` ハンドルから読み出すこともできます。`C1 = B1+1` の場合、`ws.getPrecedents(0, 2, 1)` は C1 が読むセル `B1`（参照元セル）を返します。`B1 = A1*2` の場合、`ws.getDependents(0, 1, 1)` は B1 を読む数式セル `C1`（参照先セル）を返します。どちらも `(row, col, depth)` を受け取り、`{ sheet, row, col }` のノードを返します。Python では `ws.get_precedents()` と `ws.get_dependents()` で、`depth` の既定値は `1` です。下のパネルで数式を並べたシートのセルを選ぶと、矢印はこの 2 つの呼び出しが返したアドレスから描かれます。`depth` を上げると、`D1` の背後にある数式セルを順にたどり、最終的に A 列の定数まで確認できます。

<TraceDemo />

## 全体再計算と部分再計算 {#full-vs-partial-recalculation}

全体計算（`recalc()`、または読み出しや保存が行う計算）は、すべての再計算待ちセルをトポロジカル順で再評価します。セルは決まった順序で訪問されるため、スピルの勝者や従来の配列ブロックは実行のたびに同じ結果になります。`ws.recalcViewport(rect)`（Python は `ws.recalc_viewport(rect)`）は、そのシートの指定した矩形を最新にするために必要な数式セルと、その数式が読む参照元セルを再計算し、再計算したセル数を返します。対象範囲外の再計算待ちセル（直前に再計算したセルを読む参照先セルを含む）は、古いキャッシュ値を保持したまま再計算待ちとして残ります。後で Auto モードの読み出しを行うか、`recalc()` を呼ぶか、そのセルを含む依存関係の範囲を部分再計算すると更新されます。表示したい出力セルを指定してください。Manual モードでワークブック全体を更新するときは `recalc()` を使います。

範囲は A1 形式の文字列か、境界を両端含みで表す `CellRect` です。たとえば `B1` が `A1` を、`C1` が `B1` を、`D1` が `C1` を参照している場合、`A1` の編集後に `B1:C1` を指定すると、表示する 2 セルが更新され、`D1` は読み出されるまで再計算待ちのままです。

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

ワークブックに固定した時計がない場合、`NOW()`、`TODAY()`、ピボットの相対期間フィルターはホストの時計を読み取ります。読み取りごとに別の時刻を観測する可能性があり、日付をまたぐ場合も同様です。固定時刻を設定すると、すべてが 1 つの現地時刻を共有して再現可能な再計算になります。

固定時刻は `Workbook` が保持します。JavaScript では `wb.getPinnedNow()` と `wb.setPinnedNow(time)` を使います。`time` は `CivilTime`（`year`、`month`、`day`、`hour`、`minute`、`second`）か `Date`（ローカルのゲッターで読み、ミリ秒は切り捨てます）で、`null` を渡すと固定を解除します。ホストの時計を使う状態では getter が `null` を返します。Python では `wb.get_pinned_now()` と `wb.set_pinned_now(t)` を使い、引数は `datetime.datetime`、`datetime.date`（0 時）または `None` です。CLI では `--now <date[Thh:mm:ss]>` を指定します。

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

固定時刻はタイムスタンプではなく現地時刻の各フィールドとして保持するため、タイムゾーンの解釈はありません。不正な値は `FormulonError`（`StatusCode.InvalidArgument`）になります。`setPinnedNow()` は 1900–9999 の範囲外の年、1–12 の範囲外の月、その月に存在しない日、0–23 の範囲外の時、0–59 の範囲外の分 / 秒を拒否し、不正な値を別の日付へ繰り上げません。固定時刻の設定・解除はすべての数式セルを再計算待ちにし、依存する派生ピボット結果を消去します。キャッシュ値は、Auto モードの次の読み出しか `recalc()` で再計算されます。固定時刻はファイル状態ではなくモデル状態です。保存時には記録されず、読み込み直後のワークブックは固定されていないためホストの時計に従います。

## ワークブック全体の無効化

反復計算の設定、Excel プロファイル、固定時計を変更すると、すべての数式セルを再計算待ちにします。`Workbook.load` に渡したプロファイル（`{ profileId }`、Python は `profile_id=`）は変更として扱いません。ワークブックはそのプロファイルのもとで、ファイルが決める再計算待ちの状態のまま開くので、Manual モードで保存したファイルは自身の古い値の数式を保ちます。読み込んだ後に `setProfileId` でプロファイルを選ぶと、すべての数式が再計算待ちになります。コンテキストに依存する変更では、それに依存する派生ピボット結果も消去します。数式と依存するピボット結果は、次の計算、つまり Auto モードの次の読み出しか `recalc()` で更新されます。実効値が同じ設定は何もしません。

## 計算設定の保存

計算モード（`wb.getCalcMode()` / `wb.setCalcMode()`。値は `CalcMode.Auto`、`Manual`、`AutoNoTable`。Python では `get_calc_mode()` / `set_calc_mode()`）と反復計算の設定は、ワークブックを開いている間の状態です。計算モードはファイルに保存される設定で、再計算待ちのセルをいつ計算するかを[計算が行われるタイミング](#when-calculation-runs)のとおりに決めます。Manual で保存したワークブックは Manual のまま読み込まれ、`recalc()` を呼ぶまで保存済みの値が読めます。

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

`wb.getCompatibilityVersion()`（Python は `get_compatibility_version()`）は `CompatibilityVersion` を返します。値は `Version1`、`Version2`、`Version3`（Python は `VERSION_1` から `VERSION_3`）で、1 から 3 の値はファイルに保存される番号そのものです。新しいワークブックはバージョン 2 です。バージョンを持たないファイルから読み込んだワークブックは、Excel と同じくバージョン 1 で、`getCompatibilityVersion()` は `Version1` を返します。ほかのツールが書いたファイルや、Excel がバージョン 1 で保存したファイルがこれにあたります。バージョン 3 は入れ子の配列を加えるもので、Formulon は実装しておらず、バージョン 2 として計算します。後の Excel が書いた 3 より大きい番号は、そのまま返し（JavaScript では数値、Python では `VERSION_<n>` という名前の `CompatibilityVersion` の値）、バージョン 2 として計算し、保存時もそのまま書きます。`setCompatibilityVersion(version)` がすべての数式を再計算待ちにするのは、バージョン 1 とほかの 2 つの間で切り替えたときだけです。現在と同じ値を設定しても何も変わらず、enum にない値（ゲッターから返った 3 より大きい番号を含む）は `StatusCode.InvalidArgument` で失敗し、ワークブックは変更されません。`.xlsx` と `.xlsb` のどちらもバージョンを読み書きします。保存時はワークブックが持つ値をそのまま書きます。読み込んだファイルは持っていたバージョンを保ち、持っていなければ持たないままです。新しいワークブックはバージョン 2 として保存されます。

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

バージョン 1 で `MID` や `REPLACE` が 2 単位の文字の途中で切る場合、Excel はその文字の半分を返しますが、Formulon は文字全体を含めます。また、バージョンを持たずキャッシュ値もないファイルを開くと、Mac の Excel は次に全体を再計算するまでバージョン 2 で計算します。Formulon は開くときに再計算しないのでキャッシュ値は書かれたまま残り、最初の再計算でバージョン 1 として計算します（[残っている差分](/ja/compatibility/edge-cases#differences-that-remain)）。

## What-If データテーブル {#what-if-data-tables}

What-If データテーブル（`<f t="dataTable">`）は、値に固定されずモデルとして保持されます。シートは各テーブルの結果範囲・向き・入力セルを保持し、保存時には起点セルに数式を書き戻します。代入する値は結果範囲の上の行と左の列に置きます。1 変数テーブルは行入力セルか列入力セルのどちらかを持ち、2 変数テーブルは両方を持ちます。

全体計算は、各値を入力セルに代入し、それを参照するセルを再計算して入力を元に戻す手順で結果セルを埋めます。`CalcMode.AutoNoTable` のときは、`wb.recalcDataTables()`（`recalc_data_tables()`）を呼ぶまで計算はデータテーブルに触れません。この呼び出しはモードに関係なく、すべてのテーブルをその場で計算します。`ws.recalcViewport()` はデータテーブルを計算しません。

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
- 結果範囲へのセル書き込みは `StatusCode.PreconditionFailed`（「cannot change part of a data table」）で拒否されます。結果範囲、または見出しの行・列に食い込む行・列の挿入と削除も同じ `StatusCode` で拒否されます。ブロック全体を削除するとテーブルも削除されます。外側の編集では範囲と入力セルが移動します。
- 入力セルを削除すると、その入力は `deleted` になり、テーブルは `#REF!` に評価されます。
- 結果セルは、数式ゲッターでは `=TABLE(row_input,column_input)` と報告されます。`FORMULATEXT` は配列数式と同様に `{=TABLE(...)}` を返し、`ISFORMULA` は `TRUE` です。

データテーブルは XLSX と XLSB の両方で往復保存でき、XLSB では `BrtTable` として書き出されます。

## 存在しないシートへの参照を回復する

参照先のシートが存在しない状態で入力した数式は、最初は `#REF!` になります。そのシートを追加するか、既存のシートの名前を参照されている名前に変更すると、影響を受ける数式を再解析して依存関係を再構築します。次の計算で結果が得られ、その後の編集も依存関係に従って伝播します。直接参照、範囲、3-D 範囲、定義名の別名、スピル参照が回復対象で、無関係なスピルは保持されます。

## `INDIRECT` と R1C1 参照

`INDIRECT(ref_text, FALSE)` は `ref_text` を R1C1 文字列として解析します。絶対参照は `R5C2` のように書き、相対軸は `R[-1]C` のように数式を置いたセルを基準に解決します。`R` または `C` だけを指定すると現在の行または列を表し、1 軸だけを持つ端点はもう一方の軸全体を対象にします（`R5` は `5:5` と同じく 5 行全体です）。`a1` 引数はフォールバックを追加するのではなく文法を選択するため、`FALSE` に A1 文字列を渡した場合と、`TRUE` に R1C1 文字列を渡した場合は `#REF!` になります。相対 R1C1 文字列を、基準となる数式セルを持たないアドホック評価入口から評価した場合も `#REF!` になります。

## 反復計算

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

`wb.setIterativeProgress(callback)` は、循環しているセルを 1 回走査するたびに `(iteration, maxResidual, maxIterations)` で呼ばれるコールバックを登録します。`null` を渡すと解除します。上限そのものは `updateIterative()` のパッチのフィールドで指定し、省略したフィールドは保存済みの値のままなので、`wb.updateIterative({ enabled: false })` は上限を保ったまま反復計算だけを切り替えます。このコールバックは JavaScript でのみ使えます。コールバックはソルバーがワークブックを走査途中で保持している間に実行されるため、そのワークブックのメソッドを呼んではいけません。読み取りを含め、呼び出すと `code` が `StatusCode.GraphRecalcReentrant`（4005）の `FormulonError` が投げられ、何も変更されません。Python の `update_iterative()` は同じ 3 つのフィールドをキーワード専用引数として受け取ります。

`wb.getIterative()` は `{ enabled, maxIterations, maxChange }` を返します。Python の `get_iterative()` は `enabled`、`max_iterations`、`max_change` を持つ `IterativeSettings` レコードを返します。`maxIterations` は `1..32767` でなければならず、0 や上限を超える値は `InvalidArgument` を投げて保存されません。読み込んだワークブックの `iterateCount` がそれを超えている場合は、`32767` として読み戻されます。

`maxChange` が有限でない値だと、`FormulonError`（`StatusCode.InvalidArgument`）を投げます。負の `maxChange` も同じ失敗になり、保存済みの値は変わりません。`maxIterations` は、JavaScript では `Number` でない値に `TypeError` を、小数、有限でない値、32 ビットを超える値に `RangeError` を、0、負数、32767 を超える値に `StatusCode.InvalidArgument` を投げます（`Workbook.updateIterative maxIterations must be in 1..32767`）。Python は `float` と `bool` に `TypeError` を、32 ビットを超える整数に `ValueError` を、0、負数、32767 を超える値に `InvalidArgumentError` を送出します。

::: warning 反復計算を無効にした循環は要確認
反復計算が**無効**な場合、数式セルが 1 つだけの循環（例: `A1` に `=A1+1`）は `0` を保持し、複数セルを含む循環は `#REF!` になります。`OFFSET` や `INDIRECT` などの動的参照を通る循環では、直前のキャッシュ値が残る場合があります。これらはホスト側の例外ではなく、`recalc()` は例外を投げずに戻ります。循環参照を意図する場合は反復計算を明示的に有効にしてください。
:::

### 循環に含まれるセルを調べる {#circular-references}

`ws.listCircularReferences()`（Python は `list_circular_references()`）は、解決されていない循環参照に含まれるシート上のセルを、行優先の順に `{ row, col }` で返します。該当するセルがなければ空のリストです。Excel のステータスバーは循環のセルを 1 つだけ示しますが、どのセルになるかは数式を入力した順序で決まり、その順序はワークブックに記録されません。そのため Formulon は循環のセルをすべて返します。循環を読むだけのセルは含みません。シートをまたぐ循環は、各シートでそのシートのセルだけを返します。`Auto` では先に計算し、反復計算が有効な間は何も返しません。描画のたびではなく、一覧を表示するときに呼んでください。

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

## 速さより正しさ

すべての再計算は tree-walker で行います。リリース、開発、テストのどのビルドも、同じ評価器と評価経路を使います。互換性の判定には Excel から取得したゴールデンデータ（コミット済みの参照値）を使い、これと一致しない速度最適化は受け付けません。

## 次に読むもの

- [数式エンジン](/ja/workbook/formula-engine) — 値の種類、座標、エラー伝播。
- [動的配列](/ja/workbook/dynamic-arrays) — スピル形状と再計算の関係。
- [Oracle テスト](/ja/compatibility/oracle-testing) — 参照値の取得方法。
