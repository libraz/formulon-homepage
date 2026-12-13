---
description: ワークブックを開いてから保存するまでの流れです。.xlsx・.xlsb のバイト列の読み込み、セルの編集、再計算、値の読み取りと保存、スレッドと再利用の注意点を扱います。
---

# ワークブックの流れ

ほとんどの組み込みは同じ流れです。ワークブックのバイト列を読み込み、編集を行い、値を取得するかファイルに保存します。その間に再計算が入ります。どこで何が起きるかを把握すると、計算・入出力・UI・永続化の責務を分けやすくなります。

<CellFeatureDemo feature="save-reload" />

<DiagramFlow :steps="[
  { label: 'ワークブックのバイト列を開く', note: 'XLSX / XLSB は内容から判別' },
  { label: 'ワークブックモデルにパース', note: 'シート・セル・スタイル・名前' },
  { label: '編集を適用', note: '値・数式・構造を変更' },
  { label: '依存関係グラフを更新', note: '順方向・逆方向の辺' },
  { label: '再計算', note: '読み出しや保存の前、または recalc()' },
  { label: '読む / 保存', note: '値、またはバイト列' }
]" label="ワークブックのライフサイクル: バイト列を開き、モデルにパースし、編集を適用し、依存関係グラフを更新して再計算し、値を読むかバイト列を保存する" caption="編集はセルを再計算待ちにするだけです。値が最新になるのは、エンジンが計算した後、つまり Auto モードでは次の読み出しか保存のとき、または recalc() のときです。" />

::: info 用語: ワークブックモデル
パース後のワークブックを表すメモリ上の表現です。シート、セル、スタイル、定義名、テーブルと、再計算を駆動するエンジン状態をまとめます。ホスト API は生バイト列ではなくこのモデルに対して操作します。
:::

## プロファイルに合わせたワークブックを作成する

`createDefault()` / `create_default()` は、既定の実行時プロファイル `win-365-en_US` と `Sheet1` という 1 枚のシートを持つワークブックを作成します。このシートは既定の行の高さを宣言しないため、画面上の行はプロファイルのホストでの標準フォントの行の高さ（このブックでは 15 pt）で並び、印刷レイアウトは 102/7 pt を使います（[シートの既定値](/ja/workbook/presentation#sheet-defaults)）。

Excel が指定ロケールで新規作成するテンプレートから始める場合は、JavaScript（WASM と Native Node）で `Workbook.createForProfile(profileId)`、Python で `Workbook.create_for_profile(profile_id)` を呼び出します。このファクトリはプロファイル、本文フォント、ローカライズされた標準スタイル名と最初のシート名、ページ余白、Mac の行高と基準列幅、Windows の既定の行高を設定します。CJK ロケールには、ふりがなフォントと垂直方向中央揃えの標準スタイルも設定します。

Mac の既定値は実測値です。Windows のプロファイルでは、Calibri、ＭＳ Ｐゴシック、游ゴシック、Meiryo UI を 8〜12、14、16、18 pt で使ったときの既定の行高が実測値です。Aptos Narrow は Calibri 11 の 15 pt を使い、列の寸法は推定値です。テーマパーツは作成せず、エンジンは Office の既定テーマを解決します。

::: code-group

```js run [JavaScript]
import createFormulon from '@libraz/formulon'

const formulon = await createFormulon()
using wb = formulon.Workbook.createForProfile('mac-365-ja_JP')
console.log(wb.getProfileId(), wb.ooxml.getFont(0).name) // mac-365-ja_JP 游ゴシック
```

```python run [Python]
from formulon import Workbook

with Workbook.create_for_profile("mac-365-ja_JP") as wb:
    print(wb.get_profile_id(), wb.ooxml.get_font(0).name)  # mac-365-ja_JP 游ゴシック
```

:::

Native Node では、ステージ済みエントリの `createFormulon()` から同じ `Workbook` を使えます。[Native Node](/ja/runtimes/node-native) を参照してください。

### プロファイルを指定して読み込む {#load-under-a-profile}

`Workbook.load(bytes, { profileId })`（Python は `Workbook.load(source, profile_id=...)`）は、プロファイルを指定してファイルを読み込みます。省略すると、新しい既定のワークブックと同じく `win-365-en_US` になります。未知の ID や空の ID は `FormulonError`（`StatusCode.InvalidArgument`）を送出します。

プロファイルを指定した読み込みは、ファイルが持つキャッシュ値と古い値の印をそのまま保ちます。読み込み中のシート名の検査は、既定のホストの規則で行います。読み込んだワークブックに `wb.setProfileId()` / `wb.set_profile_id()` を呼んでもプロファイルは変わりますが、すべての数式が再計算待ちになります。どちらの方法でも、新規作成用のフォント、シート名、余白などのテンプレート既定値は適用されません。

## 開く {#open}

`.xlsx` または `.xlsb` のバイト列を `Workbook.load` で読み込みます。`Uint8Array`、Node の `Buffer`、`ArrayBuffer` を渡せます（`Blob` は `await blob.arrayBuffer()` で読みます）。形式はファイル名ではなくパッケージの中身から判定します。

読み込みに失敗すると `FormulonError` が投げられます。空の入力は `StatusCode.InvalidArgument`、ZIP パッケージではないバイト列は `StatusCode.Io*` のコードです。Python の `Workbook.load` はパスやバイナリのファイルオブジェクトも受け取り、失敗時は `FormulonError`（空の入力なら `InvalidArgumentError`）を送出します。

::: code-group

```js run [JavaScript]
import createFormulon, { StatusCode } from '@libraz/formulon'

const formulon = await createFormulon()
let bytes
{
  using source = formulon.Workbook.createDefault()
  bytes = source.save()
}

using wb = formulon.Workbook.load(bytes)
console.log(wb.listSheets().length) // 1

try {
  formulon.Workbook.load(new Uint8Array(0))
} catch (e) {
  console.log(e.name, e.code === StatusCode.InvalidArgument) // FormulonError true
}
```

```python run [Python]
from formulon import FormulonError, InvalidArgumentError, Workbook

with Workbook.create_default() as source:
    blob = source.save()

with Workbook.load(blob) as wb:
    print(len(wb))  # 1

try:
    Workbook.load(b"")
except InvalidArgumentError as e:
    print(isinstance(e, FormulonError))  # True
```

:::

リーダーは、セル、数式、スタイル、定義名、テーブル、コメント、ハイパーリンク、結合、入力規則、条件付き書式、ピボットキャッシュ、外部リンク表からモデルを組み立てます。モデル化していないパーツはバイト列のまま保持するので、ファイルを往復させても欠落しません。保持しているパーツのパスは `wb.ooxml.listPassthroughs()` / `wb.ooxml.list_passthroughs()` で列挙でき、あるパーツがこの形で保持されているかは `hasPassthrough(path)` / `has_passthrough(path)` で確かめられます。

どちらも、リーダーがモデル化せずにそのまま保持しているパーツだけが対象です。ワークブックがモデルから書き出すパーツは列挙されません。

- スタイルパーツとモデルに取り込んだすべてのピボットテーブル。
- シートのノートの VML 描画。
- `.xlsb` では、シートごとのバイナリインデックスと外部ブックリンクのパーツ。

計算チェーンと揮発性依存関係は保持しません。`.xlsb` ファイルにあってリーダーが読み取れないピボットテーブルは `ws.listPivots()` に現れず、そのパーツが列挙されます。

読み込みの時点では何も計算しません。

- 数式は再計算待ちになります。
- ピボットキャッシュを元の範囲から作り直すことはありません。
- `[1]Sheet1!A1` のような外部参照は、ファイルに保存されたキャッシュ値を読みます。

参照元ワークブックを開いたり、ネットワーク先から取得したりはしません。形式ごとに何が保持されるかは [ファイル形式](/ja/workbook/file-formats)を参照してください。

::: warning WASM の Workbook ハンドルはネイティブメモリを保持する
WASM の `Workbook` インスタンスは WASM ヒープ内の C++ メモリを所有します。使い終わったら必ず `wb.dispose()` を呼ぶか、`using wb = ...` 宣言で解放してください。`dispose()` は何度呼んでも安全で、呼んだ後は `wb.disposed` が `true` になり、そのワークブックと `Sheet` ハンドルへの呼び出しはすべて `FormulonError`（`StatusCode.BindingInvalidHandle`）を投げます。

どちらの npm パッケージも、解放し忘れたワークブックをガベージコレクターが回収したときに解放することがありますが、これはベストエフォートです。回収は遅れることも起きないこともあるので、メモリを決まった時点で戻したいときは `dispose()` を呼んでください。

Python は `with Workbook.load(...)` ブロックが `close()` を呼び、閉じたワークブックは `WorkbookClosedError` を送出します。CLI プロセスでは解放の操作は不要です。
:::

## 編集する

セル・数式・シート構造・定義名・テーブル・スタイルなど、各実行入口が公開しているプロパティは更新できます。WASM、Native Node、Python は広い Workbook API を公開し、CLI はセル直接編集ではなく再計算と調査コマンドに絞っています。

## 再計算

既定の Auto 計算モードでは、エンジン自身が再計算待ちのセルを計算します。値を読む前と `save()` の前です。

- `wb.recalc()` は好きな時点で計算を行う呼び出しで、Manual モードはこれに頼ります。
- `ws.recalcViewport(range)` は、1 枚のシートについて表示したい範囲とその範囲が参照する依存関係だけを更新し、それ以外の再計算待ちセルを残します。
- `wb.hasDirtyCells()`（Python は `has_dirty_cells()`）は、最後の全体計算以降に編集があったかを返します。数式が再計算待ちで読み込まれるファイルでは `load` の直後から `true` で、`recalcViewport` では下がりません。
- `wb.recalcFull()`（Python は `recalc_full()`）は、再計算待ちかどうかに関係なくすべての数式を計算します。

計算モード、揮発性関数、依存関係の閉包、反復計算は [再計算](/ja/workbook/recalculation)を参照してください。

## 読む / 保存する

読み出しには `recalc()` を先に呼ぶ必要がなく、現在の値が返ります。`save()` は先に再計算待ちのセルを計算するので、書き出したバイト列には、計算エンジンを持たない下流ツールが参照できる数式とキャッシュ値の組が入ります。

::: code-group

```js run [JavaScript]
import createFormulon, { CalcMode } from '@libraz/formulon'

const formulon = await createFormulon()
let saved
{
  using wb = formulon.Workbook.createDefault()
  const ws = wb.sheet(0)
  ws.setNumber('A1', 4)
  ws.setFormula('B1', '=A1*A1')
  console.log(ws.getValue('B1')) // 16
  ws.setNumber('A1', 5)
  saved = wb.save() // Uint8Array; B1 is computed before writing
}

// Manual mode reads the value cached in the file instead of recomputing it.
using reloaded = formulon.Workbook.load(saved)
reloaded.setCalcMode(CalcMode.Manual)
console.log(reloaded.sheet(0).getValue('B1')) // 25
```

```python run [Python]
from formulon import CalcMode, Workbook

with Workbook.create_default() as wb:
    ws = wb[0]
    ws["A1"] = 4
    ws["B1"] = "=A1*A1"
    print(ws["B1"])  # 16.0
    ws["A1"] = 5
    saved = wb.save()  # bytes; B1 is computed before writing

# Manual mode reads the value cached in the file instead of recomputing it.
with Workbook.load(saved) as reloaded:
    reloaded.set_calc_mode(CalcMode.MANUAL)
    print(reloaded[0]["B1"])  # 25.0
```

:::

ワークブックを読み込むかサンプルを生成して、再計算の結果を確認し、保存したバイト列をダウンロードできます。

<RecalcDemo />

JavaScript では `wb.save(formulon.WorkbookFormat.Xlsb)` で XLSB を書き出せます。Python の `wb.save("out.xlsx")` はファイルに書き出し、形式は拡張子 `.xlsx` または `.xlsb` から選びます。それ以外の拡張子では `format=` が必要で、パスなしの `save()` はバイト列を返します。ファイルが保存している値を再計算せずに読む場合や、保存済みの値をそのまま保存する場合は、Manual モードにして `calcOnSave` を切ります。[ファイルに保存された値を読む](/ja/workbook/recalculation#reading-the-values-stored-in-a-file)を参照してください。

ワークブックを反復するとシートが順に得られます（JavaScript は `for (const ws of wb)`、Python は `for ws in wb`）。`ws.getUsedRange()` / `get_used_range()` は値を持つセルを囲む矩形を返し、空のシートでは `null`（`None`）です。

## スレッドと再利用 {#threading-and-reuse}

`recalc()` はどの実行入口でも直列に計算します。再計算待ちかどうかに関係なくすべての数式を計算する `recalcFull()`（Python は `recalc_full()`）も直列です。`wb.recalcParallel(threadCount)`（WASM と Native Node）は、ビルドがワーカースレッドを持っていれば同じ計算をワーカーで実行します。`threadCount` は次のとおりです。

- `0` ならスレッド数を自動検出します（上限 8）。
- `1` なら呼び出し元スレッドだけで計算します。
- `2`〜`8` なら、その数をスレッド数の上限にします。

どちらの経路でも結果は `recalc()` と同じです。`wb.recalcFullParallel(threadCount)` は `recalcFull()` の並列版です。

- 標準の `@libraz/formulon` WASM パッケージは単一スレッドで、クロスオリジン分離を必要としません。`recalcParallel()` も動作し、`workerThreadsStarted: 0` を返します。pthread ワーカーを使う場合は `@libraz/formulon/threads` をインポートします。ブラウザでは COOP/COEP ヘッダーが必要です。
- `@libraz/formulon-native` は pthread 付きでビルドされています。
- Python は直列に再計算します。プロセスは WASM インスタンスを 1 つだけ実行し、異なるスレッドからの呼び出しは直列化され、インスタンスが広げたメモリは返却されず、アドレス空間は 32 ビットで、トラップが起きると開いているすべてのワークブックが使えなくなります。並列処理には `multiprocessing` を使い、各プロセスが自分のワークブックを持つようにします。
- CLI は、`recalc` に `--threads` を指定しない限り直列です。

`Workbook` ハンドルは **複数のスレッドや Worker で共有できません**。並行して再計算する場合は、Worker ごとに独立した `Workbook` インスタンスを用意してください。

<DiagramLayers :layers="[
  { title: 'Worker', nodes: [
      { label: 'Worker 1', note: 'Workbook ハンドルを 1 つ所有' },
      { label: 'Worker 2', note: 'Workbook ハンドルを 1 つ所有' },
      { label: 'Worker N', note: 'Workbook ハンドルを 1 つ所有' }
    ] },
  { title: 'ハンドル', nodes: [
      { label: 'Workbook A', note: '1 つの Worker だけが使う' },
      { label: 'Workbook B', note: '1 つの Worker だけが使う' },
      { label: 'Workbook N', note: '1 つの Worker だけが使う' }
    ] }
]" label="各 Worker が独立した Workbook ハンドルを所有し、Worker 間でハンドルを共有することはない" caption="Workbook ハンドルは複数のスレッドや Worker で共有できないため、並行して再計算するなら Worker ごとに 1 つずつインスタンスを持たせます。" />

## 次に読むもの

- [シート・セル・構造](/ja/workbook/operations) — シート、セル、構造の編集。
- [再計算](/ja/workbook/recalculation) — 編集と読み取りの間で起きる処理。
- [トラブルシュート](/ja/start/troubleshooting) — ライフサイクル中によくある失敗と対処。
