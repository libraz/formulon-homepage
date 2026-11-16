---
description: API の背後にある Node サービスで、アップロードされた .xlsx や生成したワークブックを再計算する流れと、Native Node と WASM の選び方を説明します。
---

# Node サービスで再計算

サーバー側の Node サービスで、アップロードされたワークブックや社内で生成したワークブックを再計算し、値・診断結果・保存済みファイルを返すパターンです。ソースツリーからプラットフォーム別バイナリをビルドして配置できるなら Native Node、移植性を優先するなら WASM を選びます。

::: tip 実行入口はデプロイ条件で選ぶ
Native Node はワークブックのバイト列を WASM ヒープへコピーせずに済みますが、対象プラットフォームごとに `packages/npm-native` からビルドした `.node` バイナリが必要です。WASM はどの Node 環境にも同じ方法で配置できます。数式の結果は一致するはずなので、違いがあれば不具合または文書化された互換性差分として扱います。
:::

## 流れ

<DiagramFlow
  :steps="[
    { label: 'HTTP アップロード / 社内ジョブ', note: 'アップロードか社内生成の入力' },
    { label: '検証', note: '読み込み前にバイト数の上限を確認' },
    { label: 'バイト列を読み込む', note: '読み込み後にセル数の上限を確認' },
    { label: '入力値とプロファイルを設定', note: 'win-365-en_US などを指定' },
    { label: '再計算', note: 'Auto では読み取りが行う。recalc() は今すぐ計算' },
    { label: '検査値と結果を読む', note: '値と診断情報' },
    { label: '応答を返す', note: 'JSON、または保存したワークブック' }
  ]"
  label="Node サービスの処理の流れ。アップロードまたは社内ジョブを受け付け、ファイルを検証し、バイト列を読み込み、入力値とプロファイルを設定して再計算し、検査値と結果を読んで、JSON または保存したワークブックを返す"
  caption="サービスの入口でサイズとセル数の上限を確認し、プロファイルを固定するので、再計算を再現できます。"
/>

## 実行入口の選択

| 条件 | 推奨 |
| --- | --- |
| 大きなワークブックを高頻度で処理し、配布環境を管理できる | Native Node |
| サーバーレスや移植性重視の Node 配置 | WASM |
| ブラウザアップロードと同じコード経路を使いたい | WASM |
| プラットフォーム別ネイティブバイナリを今は用意したくない | WASM |

<DiagramLayers
  :layers="[
    {
      title: 'このデプロイで、.node バイナリを今ビルド・配置できるか',
      nodes: [
        { label: '@libraz/formulon-native', note: 'できる。環境ごとにソースからビルド' },
        { label: '@libraz/formulon', note: 'できない。どの Node 環境でも同じ' }
      ]
    }
  ]"
  label="判断図。配布環境に合うネイティブバイナリをビルドして配置できるなら、処理性能を優先して Native Node を選ぶ。できないなら、移植性を優先して WASM を選ぶ"
  caption="Native Node を選ぶのはバイナリを用意できる環境だけで、数式の結果はどちらでも同じになるはずです。"
/>

Native Node と WASM は、同じ `Workbook` と `Sheet` のメソッド、同じ `FormulonError` による失敗、同じ値の意味を持ちます。JavaScript の 2 つのバインディングと Python の違いは [パッケージと実行入口](/ja/api/surfaces) にまとめています。エラー処理と明示的な解放を含むサービス向けの例は [Native Node 連携](/ja/runtimes/node-native) にあります。

## HTTP ハンドラの完全な例

次のハンドラは `node:http` だけで書いています。アップロードされた `.xlsx` をリクエストボディとして受け取り、入力値と数式を設定して、再計算した値を JSON で返します。ワークブックはどの経路でも `finally` で解放します。

```js run:node-server
import { createServer } from 'node:http'
import createFormulon from '@libraz/formulon'

const formulon = await createFormulon()
const MAX_BYTES = 10 * 1024 * 1024

async function readBody(req) {
  const chunks = []
  let size = 0
  for await (const chunk of req) {
    size += chunk.length
    if (size > MAX_BYTES) throw new RangeError('upload too large')
    chunks.push(chunk)
  }
  return Buffer.concat(chunks)
}

function reply(res, status, body) {
  res.writeHead(status, { 'content-type': 'application/json' })
  res.end(JSON.stringify(body))
}

const server = createServer(async (req, res) => {
  try {
    const bytes = await readBody(req)
    const wb = formulon.Workbook.load(bytes)
    try {
      const ws = wb.sheet(0)
      ws.setValue('A1', 100)
      ws.setValue('D1', '=SUM(A1:C1)')
      // 今すぐ計算し、再計算の失敗をレスポンス組み立て前に表面化させる。
      wb.recalc()
      reply(res, 200, { total: ws.getValue('D1') })
    } finally {
      wb.dispose()
    }
  } catch (e) {
    if (e instanceof formulon.FormulonError) reply(res, 422, { error: e.message })
    else if (e instanceof RangeError) reply(res, 413, { error: e.message })
    else reply(res, 500, { error: 'internal error' })
  }
})

server.listen(Number(process.env.PORT))

// {"total":240}
```

既定の `CalcMode.Auto` では、`getValue` と `save()` が再計算待ちのセルを先に計算するため、ここでは `recalc()` の呼び出しは省略できます。`recalc()` は「今すぐ計算する」ための動詞として残ります。再計算の失敗を決まった位置で捕まえたいときや、`CalcMode.Manual` に切り替えて編集をまとめるときに使います。セルのエラーは例外ではなく値です。`ExcelError` を `JSON.stringify` すると `{"code":1}` になるので、クライアントが Excel の表記を必要とするなら `String(value)`（`'#DIV/0!'`）を返します。再計算したワークブック自体を返すなら、`Uint8Array` を返す `wb.save()` をレスポンスにします。

構文として解釈できない数式を `setValue` に渡すと `FormulonError` が送出され、位置が `e.parseError` に入ります。4xx のレスポンスに対応づけてください。ユーザーが入力した文字列を数式にしたくないときは `ws.setText(cell, text)` を使います。

## サービス境界

API 境界では、再計算の結果を再現するための条件を明示します。

- ファイルサイズのポリシーを超えるファイルは読み込み前に拒否し、セル数のポリシーは読み込み後に適用する。
- エンジンのバージョンと Excel プロファイルを固定する。たとえば既定の `win-365-en_US`。
- 結果を再現する必要がある場合は、時計や乱数など変動する入力を制御する。
- ホスト失敗とセルの Excel エラーを分けて扱う。
- `save()` が成功するまで元のバイト列を保持する。
- 外部サービス依存関数の扱いを、本番投入前に決めておく。

## 互換性ゲート

Microsoft 365 の関数のうち、Node サービス内で実行できるのはローカルで計算できるものだけです。Formulon は認識対象 {{ FUNCTION_COUNT }} 件のうち **{{ FUNCTION_IMPLEMENTED }} 件を実装**しています（状態に依存する `CELL`・`INFO` を含む）。`COPILOT`、`PY`、`IMAGE`、`WEBSERVICE`、`STOCKHISTORY`、`RTD`、CUBE 関数のように外部サービスやライブ接続を必要とする関数は、名前を認識しますが、利用不可を示す固定の Excel エラーを返します。

ユーザーアップロードでは、これはアップロード失敗ではなくワークブック互換性の問題として表示します。社内テンプレートでは、明示的な例外がない限り、これらの関数が数式スナップショットに現れた時点で CI を失敗させてください。

## 運用チェック

- 再計算処理にはリクエストタイムアウトとキュー上限を設ける。
- Formulon バージョン、プロファイル、ワークブックを識別するハッシュ、失敗の種類をログに残す。
- Formulon をアップグレードする前に、代表的なテンプレートを CI でスナップショットする。
- パッチリリースで数式やファイル形式の挙動変更がある場合、重要テンプレートを Excel 由来の検証データと比較する。

## 次に読むもの

- [Native Node 連携](/ja/runtimes/node-native) ─ ネイティブサービス配置
- [WASM 連携](/ja/runtimes/wasm) ─ 移植性の高い Node / ブラウザ互換配置
- [数式カバレッジ](/ja/compatibility/formula-coverage) ─ {{ FUNCTION_IMPLEMENTED }} / {{ FUNCTION_COUNT }} の実装と外部サービススタブ
- [CI でワークブックの回帰を検出](/ja/scenarios/ci-regression) ─ デプロイ前にアップグレード差分を捕える
