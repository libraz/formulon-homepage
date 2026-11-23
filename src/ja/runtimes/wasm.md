---
title: WebAssembly でブラウザから Excel の数式を計算する
description: '@libraz/formulon で Formulon を WebAssembly としてブラウザ・ワーカー・Node で動かします。エントリポイント、スレッド版、メモリ上限、バンドラーを説明します。'
---

# WebAssembly でブラウザから Excel の数式を計算する

`@libraz/formulon` は、ブラウザ、ワーカー、Node でエンジンを WebAssembly として動かします。

## インストールと最初の呼び出し

```sh
yarn add @libraz/formulon@{{ DOCS_VERSION }}
```

```js run
import createFormulon from '@libraz/formulon'

const formulon = await createFormulon()
console.log(formulon.evaluateFormula('=SUM(1,2,3)')) // 6
```

`evaluateFormula` は素の JavaScript 値（`null`、数値、真偽値、文字列、`ExcelError`、2 次元配列）を返します。タグ付きの `Value` が必要なら `evaluateTypedFormula` を使います。

パッケージは ESM 専用で、ブラウザ以外では Node 22 以降が必要です。`createFormulon()` は非同期で `formulon.wasm` を読み込みます。ワーカーまたはプロセスごとに 1 回だけ呼び、返される `Formulon` オブジェクトを保持してください。このオブジェクトは凍結されており、`Workbook`、`evaluateFormula`、関数カタログとロケールのヘルパー、値のテーブルを持ちます。このオブジェクトに破棄の手段はなく、メモリとワーカーは JS のレルムとともに解放されます。ワークブックは 1 つずつ `dispose()` で破棄してください。

## 入口を選ぶ

パッケージは同じ API を持つ 2 つの入口を公開します。`@libraz/formulon` は単一スレッドの既定ビルドです。通常のメモリを使うため、ブラウザでオリジン間分離なしに読み込めます。`@libraz/formulon/threads` は並列再計算用の pthread ビルドで、必要な場合だけ使います。`formulon_threads.wasm` を読み込んでワーカープールを起動し、ブラウザでは `SharedArrayBuffer` が必要で、そのために [クロスオリジン分離](#cross-origin-isolation) を整える必要があります。`formulon-cell` の標準ローダーは単一スレッドの入口を使います。

```js run [JavaScript]
import createFormulon from '@libraz/formulon/threads'

const threaded = await createFormulon()
console.log(threaded.evaluateFormula('=SUM(1,2,3)')) // 6
```

::: warning ホスティングが重要
ブラウザでの成功はサーバーのヘッダー、Worker 形式、バンドラ挙動に依存します。ローカル開発環境だけでなく、デプロイ先で必ず確認してください。
:::

::: info 用語: pthread ワーカー
`-pthread` 付きでビルドされるのは `@libraz/formulon/threads` 入口だけです。この再計算スケジューラは Emscripten 経由で Web ワーカーを起動し、ワーカー間で WASM ヒープを共有するために `SharedArrayBuffer` を使います。既定の `@libraz/formulon` 入口は単一スレッドです。
:::

<DiagramFlow
  :steps="[
    { label: 'ページ読み込み', note: '分離用のヘッダーはこの応答で決まる' },
    { label: '入口を選ぶ', note: '@libraz/formulon か /threads' },
    { label: 'モジュールを作成', note: '既定は逐次、/threads はワーカープール' },
    { label: 'Workbook.load()', note: 'バイト列を渡す。終了時に dispose()' }
  ]"
  label="ブラウザでの起動順。ページの応答がヘッダーを決め、既定の入口か threads の入口を選び、モジュールが逐次またはワーカープールで起動し、Workbook.load() がバイト列を受け取る"
  caption="クロスオリジン分離が必要なのは /threads の入口だけで、既定の入口はクロスオリジン分離なしで動作します。"
/>

## クロスオリジン分離 {#cross-origin-isolation}

ブラウザが `SharedArrayBuffer` を公開するのは、クロスオリジン分離されたページだけです。ページのレスポンスに次の 2 つのヘッダーを両方付けると分離されます。

```http
Cross-Origin-Opener-Policy: same-origin
Cross-Origin-Embedder-Policy: require-corp
```

分離が必要なのは 2 つです。pthread プールが `SharedArrayBuffer` で WASM ヒープを共有する `@libraz/formulon/threads` 入口と、そのほかの pthread 統合です。既定の `@libraz/formulon` 入口、Node、Python には必要ありません。

ヘッダーがない場合、`/threads` のファクトリはプールを作成できず、Promise が失敗します。生の WASM ローダーにフォールバックはないため、pthread 入口を直接呼ぶコードは失敗を処理してください。

`formulon-cell` の `Workbook.createDefault({ engine: 'stub' })` はテストやデモで簡易エンジンを選ぶためのオプションです。この挙動は `formulon-cell` 側のもので、設定は [formulon-cell](/ja/cell/) を参照してください。

`require-corp` の下では、ページが読み込むサブリソースも許可されている必要があります（同一オリジン、または `Cross-Origin-Resource-Policy` ヘッダー付きで配信）。ヘッダーが効いたかどうかは、ページのコンソールで `crossOriginIsolated` を見て確認できます。

## 並列再計算

`Workbook.recalc()` は呼び出し元スレッドで直列に実行する API です。`Workbook.recalcParallel(threadCount)` は同期 API で `ParallelRecalcStats` を返し、失敗すると `FormulonError` を送出します。既定の入口では直列に評価して `workerThreadsStarted === 0` を返し、`@libraz/formulon/threads` では最大 `threadCount` 個のワーカー（`0` は自動検出で最大 8）を起動して、すべて終了してから返ります。指定できる値は [WASM API](/ja/api/wasm#method-notes) を参照してください。

```js run [JavaScript]
import createFormulon from '@libraz/formulon'

const formulon = await createFormulon()
using wb = formulon.Workbook.createDefault()
const ws = wb.sheet(0)
ws.setValues('A1', [[1], [2], [3]])
ws.setFormula('B1', '=SUM(A1:A3)')
ws.setFormula('B2', '=B1*2')
const stats = wb.recalcParallel(0) // the default entry evaluates serially
console.log(stats.workerThreadsStarted, stats.cellsEvaluated) // 0 2
```

ブラウザで threads 入口を使う場合は、ES module ワーカーと [クロスオリジン分離](#cross-origin-isolation) が必要です。スケジューラは要求より少ないワーカーで済ませることがあり、実際に起動した数と使った数は `workerThreadsStarted` と `workerThreadsUsed` で確認できます。

## バイト列を明示的に渡す

ワークブックの入出力はバイト列で行います。UI 層・アップロード層・永続化層と計算層を切り離す設計です。`Workbook.load` は `Uint8Array`、そのほかの型付き配列や `ArrayBufferView`、`ArrayBuffer` を受け取ります。`Blob` や `File` はまだバイト列ではないため、渡すと `TypeError` になります。先に `await blob.arrayBuffer()` で読み取り、その結果を渡します。

WASM `Workbook` ハンドルはネイティブメモリを持ち、GC による解放はベストエフォートの予備にすぎません。使い終わったら必ず `wb.dispose()` してください。`dispose()` のあとは `wb.disposed` が `true` になり、それ以外の呼び出しは、ワークブックの `Sheet` ハンドルへの呼び出しも含めて、`StatusCode.BindingInvalidHandle` の `FormulonError` を送出します。

```js run
import { readFile } from 'node:fs/promises'
import createFormulon from '@libraz/formulon'

const formulon = await createFormulon()
const wb = formulon.Workbook.load(await readFile('input.xlsx'))
try {
  const output = wb.save()
  console.log(output instanceof Uint8Array) // true
} finally {
  wb.dispose()
}
```

`Workbook.load` は不正な入力に対して `FormulonError` を送出し、`save()` と `recalc()` も失敗時に送出します。そのため呼び出しのあとにステータスを確認する必要はありません。既定の `CalcMode.Auto` では、値の読み取りと `save()` が再計算待ちのセルを先に計算します。`recalc()` は明示的な「今すぐ計算」です。明示的なリソース管理に対応した実行環境では、`using wb = formulon.Workbook.load(bytes)` で try / finally を置き換えられます。

::: tip ライフタイムをヘルパーで包む
try / finally を `withWorkbook(bytes, fn)` のようなヘルパーに閉じ込めると、毎回の呼び出しが揃います。`dispose()` を忘れると、ガベージコレクターがたまたまハンドルを回収するまで、メモリは WASM ヒープ内に残ります。回収はベストエフォートで、ページをリロードするまで起きないこともあります。
:::

## メモリの上限 {#memory-limits}

WASM ビルドはワークシート XML を DOM として、1 枚ずつ解析します。そのため解析時のピークメモリはパッケージ全体ではなく最大のワークシート XML で決まり、作業領域は 32-bit の WASM アドレス空間に収める必要があります。

`wb.getMemoryUsage()` はワークブックが保持するバイト数の見積りを返し、この上限と照らして見る値です。Python の wheel もエンジンを WebAssembly で動かすため、同じ上限があります。長時間動くプロセスでの影響は [スレッドとメモリ](/ja/runtimes/python#threads-and-memory) を参照してください。

ネイティブの CLI は、ワークシート XML が 256 KiB を超えるとストリーミング解析に切り替えます。どの実行環境でも、まず各ワークシートのパートを丸ごとメモリに展開します（zip の展開上限は 1 エントリ 100 MiB、1 回の読み込みで 256 MiB）。ストリーミング解析で省けるのは DOM ツリーだけで、展開したバッファは残ります。

## サイズ上限

WASM ビルドにはサイズ上限があります。ブラウザ向けのコードには、必要で、サイズへの影響を測定した依存関係だけを追加してください。具体的な上限は [サイズ上限](/ja/development/size-budgets) を参照してください。

## バンドラ設定 {#bundler-requirements}

`@libraz/formulon/threads` を読み込む場合、Vite では ES module ワーカーを指定します。これはプログラムではなく Vite のビルド設定なので、ドキュメントの検査では実行せず、型だけを確認しています。

```js no-run [JavaScript]
// vite.config.js
export default {
  worker: { format: 'es' },
  optimizeDeps: { exclude: ['@libraz/formulon'] },
  build: {
    target: 'es2022',
    rollupOptions: { external: [/^node:/] }
  }
}
```

既定の `@libraz/formulon` 入口には ES module ワーカーもクロスオリジン分離も必要ありません。threads 入口を有効にする場合は、[クロスオリジン分離](#cross-origin-isolation) のヘッダーを配信してください。`formulon-cell` の標準ローダーはシリアルです。pthread ワーカーを明示的に使う場合は [バンドラ設定](/ja/cell/bundler) と [トラブルシュート](/ja/start/troubleshooting) を参照してください。

## 次に読むもの

- [WASM API](/ja/api/wasm) ─ API の詳細
- [ワークブックの流れ](/ja/workbook/lifecycle) ─ 開く / 編集 / 再計算 / 保存
- [ブラウザでアップロード](/ja/scenarios/browser-upload) ─ 一連の処理例
