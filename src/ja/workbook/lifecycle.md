---
description: ワークブックを開いてから保存するまでの流れです。.xlsx・.xlsb のバイト列の読み込み、セルの編集、再計算、値の読み取りと保存、スレッドと再利用の注意点を扱います。
---

# ワークブックの流れ

ほとんどの組み込みは同じ流れです。ワークブックのバイト列を読み込み、編集と再計算を行い、結果の値を取得するかファイルに保存します。どこで何が起きるかを把握すると、計算・入出力・UI・永続化の責務を分けやすくなります。

<DiagramFlow :steps="[
  { label: 'ワークブックのバイト列を開く', note: 'XLSX / XLSB は内容から判別' },
  { label: 'ワークブックモデルにパース', note: 'シート・セル・スタイル・名前' },
  { label: '編集を適用', note: '値・数式・構造を変更' },
  { label: '依存関係グラフを更新', note: '順方向・逆方向の辺' },
  { label: '再計算', note: '再計算待ちのセルを評価' },
  { label: '読む / 保存', note: 'キャッシュ値、またはバイト列' }
]" label="ワークブックのライフサイクル: バイト列を開き、モデルにパースし、編集を適用し、依存関係グラフを更新して再計算し、値を読むかバイト列を保存する" caption="編集はセルを再計算待ちにするだけで、ホストが再計算するまで値は最新になりません。" />

::: info 用語: ワークブックモデル
パース後のワークブックを表すメモリ上の表現です。シート、セル、スタイル、定義名、テーブルと、再計算を駆動するエンジン状態をまとめます。ホスト API は生バイト列ではなくこのモデルに対して操作します。
:::

## プロファイルに合わせたワークブックを作成する

`createDefault()` / `create_default()` は、既定の実行時プロファイル `win-365-en_US` と `Sheet1` という 1 枚のシートを持つワークブックを作成します。Excel が指定ロケールで新規作成するテンプレートから始める場合は、JavaScript（WASM と Native Node）で `Workbook.createForProfile(profileId)`、Python で `Workbook.create_for_profile(profile_id)` を呼び出します。このファクトリはプロファイル、本文フォント、ローカライズされた標準スタイル名と最初のシート名、ページ余白、Mac の行高と基準列幅を設定します。CJK ロケールには、ふりがなフォントと垂直方向中央揃えの標準スタイルも設定します。Mac の既定値は実測値、Windows の既定値は推定値です。テーマパーツは作成せず、エンジンは Office の既定テーマを解決します。

::: code-group

```ts [JavaScript]
import createFormulon from '@libraz/formulon'

const formulon = await createFormulon()
using wb = formulon.Workbook.createForProfile('mac-365-ja_JP')
console.log(wb.getExcelProfileId(), wb.getFont(0).name) // mac-365-ja_JP 游ゴシック
```

```python [Python]
from formulon import Workbook

with Workbook.create_for_profile("mac-365-ja_JP") as wb:
    print(wb.get_excel_profile_id(), wb.get_font(0).name)  # mac-365-ja_JP 游ゴシック
```

:::

Native Node では、ステージ済みエントリの `createFormulon()` から同じ `Workbook` を使えます。[Native Node](/ja/runtimes/node-native) を参照してください。

ロード済みワークブックで `wb.setExcelProfileId()` / `wb.set_excel_profile_id()` を呼び出すと、実行時の Excel プロファイルが変わり、依存する状態が再計算待ちになります。新規作成用のフォント、シート名、余白などのテンプレート既定値は適用されません。

## 開く

`.xlsx` または `.xlsb` のバイト列を `Workbook.load` で読み込みます。形式はファイル名ではなくパッケージの中身から判定します。読み込みに失敗すると `FormulonError` が投げられます。空の入力は `StatusCode.InvalidArgument`、ZIP パッケージではないバイト列は `StatusCode.Io*` のコードです。Python の `Workbook.load` はパスやバイナリのファイルオブジェクトも受け取り、失敗時は `FormulonError`（空の入力なら `InvalidArgumentError`）を送出します。

::: code-group

```ts [JavaScript]
using wb = formulon.Workbook.load(bytes) // 失敗時は FormulonError を投げる
```

```python [Python]
with Workbook.load(blob) as wb:  # 失敗時は FormulonError を送出
    ...
```

:::

リーダーは、セル、数式、スタイル、定義名、テーブル、コメント、ハイパーリンク、結合、入力規則、条件付き書式、ピボットキャッシュ、外部リンク表からモデルを組み立てます。モデル化していないパーツはバイト列のまま保持するので、ファイルを往復させても欠落しません。読み込みの時点では何も計算しません。ピボットキャッシュを元の範囲から作り直すことはなく、`[1]Sheet1!A1` のような外部参照はファイルに保存されたキャッシュ値を読みます。参照元ワークブックを開いたり、ネットワーク先から取得したりはしません。形式ごとに何が保持されるかは [ファイル形式](/ja/workbook/file-formats) を参照してください。

::: warning WASM の Workbook ハンドルはネイティブメモリを保持する
WASM の `Workbook` インスタンスは WASM ヒープ内の C++ メモリを所有し、解放の時期を自分で決められません。使い終わったら必ず `wb.dispose()` を呼ぶか、`using wb = ...` 宣言で解放してください。`dispose()` は何度呼んでも安全で、呼んだ後は `wb.disposed` が `true` になり、そのワークブックと `Sheet` ハンドルへの呼び出しはすべて `FormulonError`（`StatusCode.BindingInvalidHandle`）を投げます。どちらの npm パッケージも、解放し忘れたワークブックをガベージコレクターが回収したときに解放することがありますが、これはベストエフォートです。回収は遅れることも起きないこともあるので、メモリを決まった時点で戻したいときは `dispose()` を呼んでください。Python は `with Workbook.load(...)` ブロックが `close()` を呼び、閉じたワークブックは `WorkbookClosedError` を送出します。CLI プロセスでは解放の操作は不要です。
:::

## 編集する

セル・数式・シート構造・定義名・テーブル・スタイルなど、各実行入口が公開しているプロパティは更新できます。WASM、Native Node、Python は広い Workbook API を公開し、CLI はセル直接編集ではなく再計算と調査コマンドに絞っています。

## 再計算

編集を適用したら `wb.recalc()` を呼び、すべての再計算待ちセルのキャッシュ値を数式の最新結果に揃えます。`ws.recalcViewport(rect)` は、1 枚のシートについて表示したい矩形とその範囲が参照する依存関係だけを更新し、それ以外の再計算待ちセルを残します。`wb.hasDirtyCells()`（Python は `has_dirty_cells()`）は、最後の全体再計算以降に編集があったかを返します。数式を持つワークブックは `load` の直後から `true` で、`recalcViewport` では下がりません。詳しくは [再計算](/ja/workbook/recalculation) を参照してください。

## 読む / 保存する

すべての数式キャッシュを最新にする必要がある場合は、読み取りや保存の前に `recalc()` が成功したことを確認してください。`save()` は現在のワークブック状態を書き出す処理であり、独自に再計算はしません。部分再計算では、対象外の数式キャッシュが古いまま残る場合があります。全体再計算が成功した後、値を直接読み出すか、

::: code-group

```ts [JavaScript]
const ws = wb.sheet(0)
wb.recalc()
const value = ws.getValue('A1') // { kind: ValueKind.Number, number: ... }
```

```python [Python]
with Workbook.load(blob) as wb:
    wb.recalc()
    value = wb[0].get_value("A1")
    saved = wb.save()
```

:::

または、ワークブック全体をバイト列として書き出せます。

```ts
const saved = wb.save() // Uint8Array。wb.save(formulon.WorkbookFormat.Xlsb) は XLSB を書き出す。Python の wb.save("out.xlsb") は拡張子から XLSB を選ぶ
```

全体再計算の成功後に保存したバイト列には、計算エンジンを持たない下流ツールが参照できる数式とキャッシュ値が含まれます。

## スレッドと再利用

`recalc()` はどの実行入口でも直列に計算します。`wb.recalcParallel(threadCount)`（WASM と Native Node）は、ビルドがワーカースレッドを持っていれば同じ計算をワーカーで実行します。`threadCount` は、`0` なら自動検出（上限 8）、`1` なら呼び出し元スレッドのみ、`2`〜`8` ならその数を上限にします。どちらの経路でも結果は `recalc()` と同じです。

- 標準の `@libraz/formulon` WASM パッケージは単一スレッドで、クロスオリジン分離を必要としません。`recalcParallel()` も動作し、`workerThreadsStarted: 0` を返します。pthread ワーカーを使う場合は `@libraz/formulon/threads` をインポートします。ブラウザでは COOP/COEP ヘッダーが必要です。
- `@libraz/formulon-native` は pthread 付きでビルドされています。
- Python は直列に再計算します。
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

- [ワークブック操作](/ja/workbook/operations) ─ シート / セル / 構造編集
- [再計算](/ja/workbook/recalculation) ─ 編集と読み取りの間で起きる処理
- [トラブルシュート](/ja/start/troubleshooting) ─ ライフサイクル中によくある失敗
