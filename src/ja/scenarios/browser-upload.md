---
description: ユーザーがアップロードした .xlsx をブラウザ内で WebAssembly により再計算し、ファイルをサーバーに送らずに値の読み取りや保存を行う方法です。
---

# ブラウザでワークブックを開く

ユーザーが `.xlsx` をアップロードし、アプリがブラウザ内で再計算し、値または変更済みワークブックを返すパターンです。ファイルをサーバーに送らずに完結します。

::: warning ブラウザホスティングの要件
既定の `@libraz/formulon` WASM 入口は単一スレッドで動作し、オリジン間分離を必要としません。`@libraz/formulon/threads` 入口を使う場合は必要です。[クロスオリジン分離](/ja/runtimes/wasm#cross-origin-isolation)、[バンドラ設定](/ja/cell/bundler) と [トラブルシュート](/ja/start/troubleshooting) を参照してください。
:::

::: info 用語: ArrayBuffer / Uint8Array
ブラウザでは、ファイルのバイト列を `ArrayBuffer` で受け取り、`Uint8Array` として読み出せます。`Workbook.load()` は `ArrayBuffer`、型付き配列、その他の `ArrayBufferView` を受け取るため、`await blob.arrayBuffer()` の戻り値（`File` は `Blob`）をそのまま渡せます。`Blob` そのものを渡すと `TypeError` になります。読み込みが終わるまで、そのバッファを別のワーカーへ転送しないでください。
:::

## 流れ

<DiagramFlow
  :steps="[
    { label: 'ユーザーが .xlsx を選択', note: 'ファイルはブラウザの外へ出ない' },
    { label: 'ArrayBuffer を読み込む', note: 'await file.arrayBuffer()' },
    { label: 'formulon.Workbook.load', note: '不正なファイルは FormulonError を送出' },
    { label: '入力値を変更', note: '入力セルへ書き込む' },
    { label: '値を読む / 保存', note: 'どちらも再計算待ちのセルを先に計算' }
  ]"
  label="ブラウザでのアップロード処理の流れ。ユーザーが .xlsx を選び、ページが ArrayBuffer を読み込み、読み込んだワークブックの入力値を変更し、値を読むかバイト列を保存する（このとき再計算待ちのセルが計算される）"
  caption="ファイルはブラウザ内で再計算されるため、サーバーへアップロードされません。"
/>

## 最小実装

```js no-run
import createFormulon from '@libraz/formulon'

const formulon = await createFormulon()

/** @param {File} file */
export async function recalcUpload(file) {
  const wb = formulon.Workbook.load(await file.arrayBuffer())

  try {
    // 値の読み取りと保存は、再計算待ちのセルを先に計算する。
    const cell = wb.sheet(0).getValue('A1')
    return { cell, bytes: wb.save() }
  } finally {
    wb.dispose()
  }
}
```

`try / finally` の形が重要です。ヘルパーやアプリケーションが読み取りや保存の途中で例外を送出しても、`wb.dispose()` が WASM ヒープを解放します。ワークブックとして読めないファイルは、解放するものができる前に `Workbook.load()` が `FormulonError` を送出します。

下のパネルは、この関数にファイル選択とライブのシートを組み合わせたものです。ワークブックを選ぶと `File.arrayBuffer()` で読み取ったバイト列を `Workbook.load()` に渡し、再計算後の結果を埋め込みの `formulon-cell` グリッドに表示して、保存したバイト列をダウンロードできます。ワークブックとして読めないファイルは `Workbook.load()` で止まり、エラーメッセージが表示されます。後述の [エラー表](#error-surfaces) の 1 行目にあたる挙動です。

<RecalcDemo />

## メインスレッドの外でエンジンを動かす {#running-the-engine-off-the-main-thread}

大規模ワークブックは、再計算中に UI の描画を止めることがあります。専用ワーカーにエンジンを切り出します。

```js no-run
// worker.js
import createFormulon from '@libraz/formulon'

const formulon = await createFormulon()

self.onmessage = (event) => {
  try {
    const wb = formulon.Workbook.load(event.data)
    try {
      const saved = wb.save()
      self.postMessage({ ok: true, bytes: saved }, { transfer: [saved.buffer] })
    } finally {
      wb.dispose()
    }
  } catch (e) {
    self.postMessage({ ok: false, message: e instanceof Error ? e.message : String(e) })
  }
}
```

```js no-run
// main.js
const worker = new Worker(new URL('./worker.js', import.meta.url), { type: 'module' })
worker.onmessage = (/** @type {MessageEvent} */ event) => updateUi(event.data)

/** @param {File} file */
export async function recalcInWorker(file) {
  const buffer = await file.arrayBuffer()
  worker.postMessage(buffer, [buffer])
}

/** @param {{ ok: boolean }} result */
function updateUi(result) {
  document.title = result.ok ? 'Recalculated' : 'Failed'
}
```

転送リストに載せたバッファは、コピーされずに受信側へ移ります。送信側のバッファは切り離され、以後は使えません。バッファは 1 回だけ読み込み、同じ参照を送信データと転送リストの両方に渡してください。`file.arrayBuffer()` をもう一度呼ぶと別のバッファができ、転送リストに載っていない方はコピーされます。

<DiagramFlow
  :steps="[
    { label: 'ArrayBuffer を読み込む', note: 'メインスレッドで 1 回だけ' },
    { label: 'ワーカーへ転送', note: 'postMessage(buffer, [buffer])' },
    { label: '読み込みと保存', note: 'ワーカーがバッファを所有', tone: 'alt' },
    { label: '結果を転送し返す', note: 'postMessage(bytes, [bytes.buffer])', tone: 'alt' },
    { label: '結果を受け取る', note: 'メインスレッドが出力を所有' }
  ]"
  label="メインスレッドが ArrayBuffer を読み込み、転送リスト付きの postMessage でワーカーに所有権を渡す。ワーカーが読み込み、保存して（その間に再計算が行われる）結果のバッファをメインスレッドへ転送し返し、メインスレッドが出力バイト列の所有権を取り戻す図"
  caption="転送したバッファはコピーされず移動するため、送り側では以降使えません。"
/>

## エラーの分岐 {#error-surfaces}

| 失敗 | 検出箇所 | 対応 |
| --- | --- | --- |
| `.xlsx` として不正 | `Workbook.load()` が `FormulonError` を送出（`e.code`、`e.message`） | 「対応していない Excel ファイルです」と表示 |
| セルの Excel エラー | 読み取った値が `ExcelError`（`cell instanceof formulon.ExcelError`） | `String(cell)` で `#DIV/0!` などの表示文字列にして表示。アップロード自体は成功扱い |
| 保存失敗 | `wb.save()` が `FormulonError` を送出 | メッセージを出し、元のバイト列を保持 |
| 簡易エンジンが有効（`formulon-cell` の `Workbook.createDefault({ engine: 'stub' })` を使った場合） | `workbook.engine` が `'stub'` | 計算機能が無効である旨をユーザーに通知 |

## UX チェックリスト

- 読み込み前にファイルタイプ / サイズをクライアント側で検証する
- 未対応関数の失敗はアップロード失敗ではなく互換性問題として見せる
- 再計算後の出力を永続化できるまで、元の `File` / `ArrayBuffer` を保持する（保存に失敗してもアップロードを失わないため）
- UI の応答性が必要ならワーカーで計算する
- `@libraz/formulon/threads` を読み込む場合は [クロスオリジン分離](/ja/runtimes/wasm#cross-origin-isolation) を整え、`SharedArrayBuffer` が使えないブラウザへの対応を用意する

## 適合性の確認

データをブラウザ内に留めたい、プライバシーやオフライン挙動を重視する場面に適しています。大規模ワークブックを扱う場合やサーバー側でまとめて計算したい場合は Native Node / Python のサーバー側経路を検討してください。

## 次に読むもの

- [WASM 連携](/ja/runtimes/wasm) ─ ホスティングとバンドラ要件
- [ワークブックの流れ](/ja/workbook/lifecycle) ─ シナリオを支えるエンジンの流れ
- [formulon-cell](/ja/cell/) ─ 同じエンジンを使ったブラウザ向け表計算 UI キット
