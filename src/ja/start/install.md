---
description: JavaScript と WebAssembly、Python、CLI 向けの Formulon のインストール方法です。ソースからのビルドと、Node・Python のバージョン要件も扱います。
---

# インストール

ワークブックを動かす場所に合う実行入口を選びます。

::: warning バージョンを固定する
Formulon は 1.0 より前の段階で、API とパッケージ構成はリリースごとに変わる可能性があります。実験や社内ツールでも `latest` に追従せず、正確なバージョンを指定してインストールしてください。
:::

以下のインストール例は、ここで説明する API を含む Formulon 0.18.0 と formulon-cell 0.14.0 を固定しています。同じリリースを自分でビルドする場合は、[ソースからビルドする](/ja/development/build-from-source)を参照してください。cell パッケージは別のリリース周期です。実行時のロケールと Excel プロファイルの操作は [言語切り替え](/ja/cell/language-switching)にまとめています。

## JavaScript / WebAssembly

::: code-group

```sh [npm]
npm install --save-exact @libraz/formulon@0.18.0
```

```sh [yarn]
yarn add --exact @libraz/formulon@0.18.0
```

```sh [pnpm]
pnpm add --save-exact @libraz/formulon@0.18.0
```

:::

ブラウザ、ワーカー、Node サービスで WASM ビルドを使う場合はこのパッケージを使います。ESM 専用で、Node で使う場合は Node 22 以降が必要です。TypeScript で使う場合は TypeScript 5.2 以降が必要です。型定義が `esnext.disposable` の lib を参照しており、それより古いコンパイラーにはないためです。

既定の WASM 入口と `formulon-cell` の標準ローダーは単一スレッドで動作し、オリジン間分離を必要としません。並列版の `@libraz/formulon/threads` を使う場合は、次のヘッダーを設定してください。

```http
Cross-Origin-Opener-Policy: same-origin
Cross-Origin-Embedder-Policy: require-corp
```

### 対応する実行環境

| 環境 | 状況 |
|---|---|
| Node.js | 22 以降。WASM パッケージもネイティブアドオンも同じ |
| ブラウザー | Chrome、Edge、Firefox、Safari の現行のメジャーバージョン |
| `@libraz/formulon/threads` | オリジン間分離されたページ（上の 2 つのヘッダー）が必要。ヘッダーを付けられない場合は既定の入口を使う |
| Deno、Bun | 未検証。動くとも動かないとも言っていない |

## Python

```sh
python -m pip install formulon==0.18.0
```

スクリプト、ノートブック、バッチジョブで使います。wheel は Python 3.9 以降を対象とし、Formulon C ABI の単独の WebAssembly モジュールと、それを `wasmtime` 経由で呼び出す純 Python ラッパーを同梱しています。NumPy、Cython、pybind11 は実行時には不要です。

## CLI

シェルや CI から `eval`、`recalc`、ワークブックの検査を行うには単体バイナリを使います。[GitHub Releases](https://github.com/libraz/formulon/releases) にはプラットフォームごと（`darwin-arm64`、`linux-x64`、`linux-arm64`）のアーカイブがあり、それぞれ `.sha256` のチェックサムファイルが付いています。

```sh
curl -LO https://github.com/libraz/formulon/releases/download/v0.18.0/formulon-0.18.0-linux-x64.tar.gz
tar -xzf formulon-0.18.0-linux-x64.tar.gz
export PATH="$PWD/formulon-0.18.0-linux-x64:$PATH"

formulon --version
formulon eval '=SUM(1,2,3)'
formulon recalc input.xlsx -o output.xlsx
```

`eval`、`recalc`、`dump`、`paginate` は、Excel プロファイルを指定する `--profile` と、評価時刻を固定する `--now` を受け付けます。

## formulon-cell

::: code-group

```sh [npm]
npm install --save-exact @libraz/formulon-cell@0.14.0 @libraz/formulon-cell-vue@0.14.0
```

```sh [yarn]
yarn add --exact @libraz/formulon-cell@0.14.0 @libraz/formulon-cell-vue@0.14.0
```

```sh [pnpm]
pnpm add --save-exact @libraz/formulon-cell@0.14.0 @libraz/formulon-cell-vue@0.14.0
```

:::

`@libraz/formulon-cell` はフレームワークに依存しないコアです。使うフレームワークに合わせて `@libraz/formulon-cell-vue` または `@libraz/formulon-cell-react` を追加してください。詳しくは [formulon-cell のインストール](/ja/cell/install) を参照してください。

## ソースから

このドキュメントが対象とするタグをチェックアウトしてビルドします。

```sh
git clone https://github.com/libraz/formulon.git
cd formulon
git checkout v0.18.0
make build
make test
```

`make build` はデバッグビルドの CLI を `build/bin/formulon_cli` に生成します。WASM、Python、Native Node のバインディングには個別のビルドターゲットがあります。手順は [ソースからビルド](/ja/development/build-from-source)、`.node` アドオンの配置は [Native Node 連携](/ja/runtimes/node-native) を参照してください。
