---
description: WASM と同じ Workbook API を持つ N-API アドオン @libraz/formulon-native を、ソースからビルドして Node サービスで使う方法です。
---

# Native Node 連携

`@libraz/formulon-native`（エンジンのリポジトリでは `packages/npm-native`）は、WASM パッケージと同じ Workbook API を持つ Node.js の [N-API](https://nodejs.org/api/n-api.html) アドオンです。ネイティブバイナリとして動くため、WASM ヒープへのコピー、32-bit アドレス空間の上限、オリジン間分離の要件がありません。

::: info 用語: N-API
Node がネイティブアドオン向けに提供する安定した C インターフェースです。ある N-API バージョンでビルドしたアドオンは、そのバージョンに対応する以降の Node でも読み込めます。そのため OS と CPU ごとに `.node` バイナリを 1 つ用意すれば、複数の Node バージョンで使えます。
:::

## ビルドと最初の呼び出し

アドオンは npm に公開していません。ソースを取得してビルドし、配置します（C++17 のツールチェーン、CMake、Node 22 以降が必要です）。

```sh
git clone https://github.com/libraz/formulon.git
cd formulon
git checkout v{{ DOCS_VERSION }}
make NODE_NATIVE_BUILD_DIR=build-node-native node-package
```

`node-package` は `formulon.node` をビルドし（`node-native` の工程）、JavaScript の入口とともに `packages/npm-native/dist/` に配置します。`make node-test` は同じ処理の後にアドオンのテストも実行します。

チェックアウトにビルド済みの `.node` は含まれません。`prebuild` の CI ワークフローが OS とアーキテクチャごとにバイナリを作りますが、置き場はワークフローのアーティファクトだけです。パッケージの import 自体は失敗しません。プラットフォームに合うネイティブビルドがないと、`createFormulon()` はプラットフォーム名と探したパスを示す通常の `Error`（`FormulonError` ではありません）で reject されます。`FORMULON_NATIVE_ROOT` で探すディレクトリを置き換えられます。

配置した入口をパス（`./packages/npm-native/dist/index.mjs`）で直接インポートするか、`npm install /path/to/formulon/packages/npm-native` で `packages/npm-native` ディレクトリを自分のプロジェクトにリンクします。リンクすると、下の例で使うパッケージ名が使えます。

```js run
import createFormulon from '@libraz/formulon-native'

const formulon = await createFormulon()
console.log(formulon.evaluateFormula('=SUM(1,2,3)')) // 6

const wb = formulon.Workbook.createDefault()
try {
  const ws = wb.sheet(0)
  ws.setFormula('A1', '=1+2')
  console.log(ws.getValue('A1')) // 3
} finally {
  wb.dispose()
}
```

読み取りはネイティブ値（`null`、数値、真偽値、文字列、`ExcelError`、2 次元配列）を返します。既定の `CalcMode.Auto` では読み取りが、書き込みで再計算待ちになったセルを先に計算するため、`setFormula` と `getValue` の間に `recalc()` は要りません。`recalc()` は明示的な「今すぐ計算」として残ります。

ワークブックが不要になったら `dispose()` を呼びます。呼び忘れたハンドルは JavaScript の GC が最終化しますが、これは予備の仕組みです。

Native Node が向いているのは次の場合です。

- 配置先にプラットフォーム別の `.node` バイナリを置ける
- 大きなワークブックで、WASM ヒープへのコピーや 32-bit アドレス空間が制約になる
- ブラウザの分離要件なしに並列スケジューラを使いたい

ブラウザで動かす場合や、ネイティブアドオンを置けない場合は WASM を使います。

## API の範囲

Native Node は、WASM パッケージと同じ `Workbook` と `Sheet` のメソッドと enum を持ちます。[WASM API](/ja/api/wasm#main-workbook-methods) に記載があり、引数、戻り値、`FormulonError` による失敗も同じです。

WASM パッケージと同様に、`createFormulon()`（既定のエクスポートであり名前付きエクスポートでもあります）は凍結された `Formulon` オブジェクトを返します。このオブジェクトは `Workbook`、`FormulonError`、値のテーブル、`ErrorDisplayName`、モジュール関数の `evaluateFormula`、`getVersion`、`enumName`、`setLogMinLevel`、`setLogSink`、`mergeFunctionMetadata`、および状態を持たないヘルパー（`getFunctionMetadata`、`listFunctionNames`、`localizeFormula`、`canonicalizeFormula`、`getLocaleFacts`、`compareText`、`getImageInfo` など。一覧は [WASM API](/ja/api/wasm#module) にあります）を持ちます。

正確な定義は配置された `index.d.ts` を確認してください。

| 違い | WASM | Native Node |
| --- | --- | --- |
| `createFormulon(options)` | `formulon.wasm` を読み込む。`locateFile`、`print`、`printErr` が有効 | すぐに解決する。options は受け付けるが使わない。プラットフォームに合うプリビルドがないと、プラットフォーム名を示す通常の `Error` で reject する |
| `getMemoryUsage()` | 推定値を返す | 推定値を返し、V8 へ報告する外部メモリ量も更新する |
| `recalcParallel()` のワーカー | `/threads` 入口だけがワーカーを起動する | 並列スケジューラを常に使える |
| ログシンクへの配送 | 同期 | エンジンのスレッドで発生した記録は、ネイティブ呼び出しが戻ったあとにシンクへ届く |
| `FormulonError` の同一性 | `@libraz/formulon` のクラス | 別のクラス。両方のパッケージを読み込む場合は `e.name === 'FormulonError'` で判定する |

`getMemoryUsage()` は、セル、共有文字列、そのまま保持するパート、ワークブックのメタデータが使うバイト数の推定値で、割り当ての正確な集計ではありません。Native Node では呼び出すたびに V8 へ報告する外部メモリ量も更新するため、大きなネイティブワークブックが GC から見えるようになります。この値はヒントで、アドオンが更新する時点の間では古くなります。`dispose()` 後は、`disposed` を除くすべてのメンバーと同じく `BindingInvalidHandle` を送出します。

## 次に読むもの

- [API 一覧](/ja/api/surfaces) ─ バインディングごとの現状
- [シート・セル・構造](/ja/workbook/operations) ─ 共有 Workbook API で何ができるか
