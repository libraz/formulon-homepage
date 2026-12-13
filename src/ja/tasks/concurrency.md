---
description: Formulon をメインスレッドの外で動かす手順です。Node のワーカースレッド、ブラウザの Web Worker、クロスオリジン分離が必要な pthread ビルド、Python のスレッドとプロセスを扱います。
---

# エンジンをメインスレッドの外で動かす

再計算で UI やサーバーのイベントループを止めたくないとき、また複数のワークブックを同時に計算したいときの手順です。`Workbook` はそれを作ったスレッドやワーカーに属します。並行して動かすには、ワーカーごとにエンジンとワークブックを持たせ、ワークブックをバイト列でやり取りします。スレッドに関する規則は [ワークブックのライフサイクル](/ja/workbook/lifecycle#threading-and-reuse) に、npm の 2 つのエントリーは [WebAssembly](/ja/runtimes/wasm) に、wheel のプロセスモデルは [Python](/ja/runtimes/python#threads-and-memory) にあります。

## Node のワーカースレッドで計算する

`node:worker_threads` の各ワーカーは、パッケージを読み込んで自分で `createFormulon()` を呼びます。ワークブックのハンドルは別のスレッドに渡せません。ワークブックはバイト列で送ってください。`wb.save()` が返す `Uint8Array` は自身のバッファーを持つので、転送リストに入れればコピーせずにワーカーへ移せます。

::: code-group

```js run [JavaScript]
import { Worker, isMainThread, parentPort, workerData } from 'node:worker_threads'
import createFormulon from '@libraz/formulon'

if (isMainThread) {
  const formulon = await createFormulon()
  const wb = formulon.Workbook.createDefault()
  let bytes
  try {
    const ws = wb.sheet(0)
    ws.setValues('A1', Array.from({ length: 1000 }, (_, i) => [i + 1]))
    ws.setFormula('B1', '=SUM(A1:A1000)')
    bytes = wb.save()
  } finally {
    wb.dispose()
  }

  const worker = new Worker(new URL(import.meta.url), { workerData: bytes, transferList: [bytes.buffer] })
  const result = await new Promise((resolve, reject) => {
    worker.once('message', resolve)
    worker.once('error', reject)
  })
  console.log(result.total) // 500500
  console.log(bytes.byteLength) // 0
} else {
  if (!parentPort) throw new Error('expected to run in a worker thread')
  const formulon = await createFormulon()
  const wb = formulon.Workbook.load(workerData)
  try {
    parentPort.postMessage({ total: wb.sheet(0).getValue('B1') })
  } finally {
    wb.dispose()
  }
}
```

:::

転送したあと送信側の配列は切り離され、長さが 0 になります。多数のリクエストを処理するワーカーは `Formulon` オブジェクトを保持し、リクエストごとにワークブックを読み込んで、終わったら破棄します。

## ブラウザのページの応答性を保つ

ブラウザでは、エンジンをモジュール形式の Web Worker に置き、メッセージでやり取りします。既定の `@libraz/formulon` ビルドはシングルスレッドで、サーバー側の特別なヘッダーは要りません。次の `worker.js` は 1 つのワークブックを開いたまま編集と読み取りの要求に応えるので、ページが再計算を待つことはありません。アップロードしたファイルを 1 回だけ再計算する例は [アップロード、再計算、ダウンロード](/ja/scenarios/browser-upload#running-the-engine-off-the-main-thread) にあります。次の 2 つのファイルはブラウザのページで動くものなので、型チェックだけを行い、実行はしていません。

::: code-group

```js no-run [JavaScript]
// worker.js
import createFormulon from '@libraz/formulon'

const formulon = await createFormulon()
const wb = formulon.Workbook.createDefault()
const ws = wb.sheet(0)

/** @param {MessageEvent} event */
self.onmessage = (event) => {
  const { id, op, cell, value } = event.data
  try {
    if (op === 'set') ws.setValue(cell, value)
    self.postMessage({ id, ok: true, value: op === 'get' ? ws.getDisplayText(cell).text : null })
  } catch (e) {
    self.postMessage({ id, ok: false, message: e instanceof Error ? e.message : String(e) })
  }
}
```

:::

ページ側はワーカーを作成し、要求ごとに Promise を返します。

::: code-group

```js no-run [JavaScript]
// main.js
const worker = new Worker(new URL('./worker.js', import.meta.url), { type: 'module' })
const pending = new Map()
let nextId = 0

/** @param {MessageEvent} event */
worker.onmessage = (event) => {
  const { id, ok, value, message } = event.data
  const request = pending.get(id)
  pending.delete(id)
  if (ok) request.resolve(value)
  else request.reject(new Error(message))
}

/**
 * @param {'set' | 'get'} op
 * @param {string} cell
 * @param {unknown} [value]
 */
function call(op, cell, value) {
  const id = nextId++
  return new Promise((resolve, reject) => {
    pending.set(id, { resolve, reject })
    worker.postMessage({ id, op, cell, value })
  })
}

await call('set', 'A1', 2)
await call('set', 'B1', '=A1*21')
document.title = String(await call('get', 'B1'))
```

:::

ワーカーはメッセージを 1 つずつ処理するので、2 つの呼び出し元が同時にワークブックを使うことはありません。

## スレッド版のビルドを使う

`@libraz/formulon/threads` は pthread 版のビルドです。`wb.recalcParallel(threadCount)` は、内部で起動する最大 8 個のワーカーに 1 つのワークブックの再計算を分散し、ワーカーの終了を待って統計を返します。結果は `recalc()` と同じです。既定のビルドでは `recalcParallel` は逐次に実行され、`workerThreadsStarted: 0` を返すので、同じコードがどちらのビルドでも動きます。Node では、スレッド版のビルドに追加の設定は要りません。

::: code-group

```js run [JavaScript]
import createFormulon from '@libraz/formulon/threads'

const formulon = await createFormulon()
const wb = formulon.Workbook.createDefault()
try {
  const ws = wb.sheet(0)
  ws.setValues('A1', Array.from({ length: 2000 }, (_, i) => [i]))
  for (let row = 0; row < 2000; row++) ws.setFormula(row, 1, `=A${row + 1}*2+SUM(A1:A${row + 1})`)

  const stats = wb.recalcParallel(2)
  console.log(stats.cellsEvaluated) // 2000
  console.log(stats.workerThreadsStarted <= 2) // true
  console.log(ws.getValue('B2000')) // 2002998
} finally {
  wb.dispose()
}
```

:::

ブラウザでは、スレッド版のビルドは `SharedArrayBuffer` を通じて WebAssembly のヒープをワーカーと共有します。`SharedArrayBuffer` を使えるのは、クロスオリジン分離されたページだけです。ページを次の 2 つのヘッダー付きで配信し、すべてのサブリソースを同一オリジンにするか、`Cross-Origin-Resource-Policy` ヘッダー付きで配信してください。

```text
Cross-Origin-Opener-Policy: same-origin
Cross-Origin-Embedder-Policy: require-corp
```

これらのヘッダーなしで配信される可能性があるページでは、実行時にビルドを選べます。この例はブラウザのページだけが設定する `crossOriginIsolated` を読むので、型チェックだけを行い、実行はしていません。

::: code-group

```js no-run [JavaScript]
const { default: createFormulon } = globalThis.crossOriginIsolated
  ? await import('@libraz/formulon/threads')
  : await import('@libraz/formulon')

const formulon = await createFormulon()
const wb = formulon.Workbook.createDefault()
try {
  wb.sheet(0).setFormula('A1', '=SUM(1,2)')
  const stats = wb.recalcParallel(0)
  console.log(`workers: ${stats.workerThreadsStarted}`)
} finally {
  wb.dispose()
}
```

:::

スレッド版のビルドでは、バンドラーが ES モジュール形式のワーカーを出力する必要があります。Vite の設定とヘッダーの要件は [WebAssembly](/ja/runtimes/wasm#cross-origin-isolation) にあります。`@libraz/formulon-native` と CLI の `recalc --threads` は、こうした設定なしで同じ並列スケジューラーを使います。

## Python でスレッドとプロセスを使う

wheel はプロセスごとに WebAssembly インスタンスを 1 つ動かし、その呼び出しは直列化されます。Python のスレッドがそれぞれ別のワークブックを使うことは安全ですが、順番に実行されるので計算は速くなりません。並列に計算するにはプロセスを使い、プロセスごとにワークブックを持たせてください。`Workbook` オブジェクトはプロセスの境界を越えられないので、ファイルのパスか `wb.save()` の `bytes` を渡します。また、プロセスはインスタンスが確保したメモリーを終了するまで保持します。ワーカープロセスを入れ替えれば（Python 3.11 以降の `max_tasks_per_child`）メモリーが解放されます。

::: code-group

```python run [Python]
from concurrent.futures import ProcessPoolExecutor, ThreadPoolExecutor

from formulon import Workbook


def build(n):
    with Workbook.create_default() as wb:
        ws = wb[0]
        ws.set_values("A1", [[i] for i in range(1, n + 1)])
        ws.set_formula("B1", f"=SUM(A1:A{n})")
        return wb.save()


def total(data):
    with Workbook.load(data) as wb:
        return wb[0]["B1"]


if __name__ == "__main__":
    books = [build(n) for n in (10, 100, 1000)]

    with ThreadPoolExecutor(max_workers=2) as pool:
        print(list(pool.map(total, books)))  # [55.0, 5050.0, 500500.0]

    with ProcessPoolExecutor(max_workers=2) as pool:
        print(list(pool.map(total, books)))  # [55.0, 5050.0, 500500.0]
```

:::

WebAssembly インスタンス内でトラップが起きると、そのプロセスのワークブックはすべて使えなくなります。長いバッチ処理を、入れ替え可能なワーカープロセスで動かす理由のひとつです。
