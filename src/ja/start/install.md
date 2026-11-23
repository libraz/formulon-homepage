---
description: JavaScript と WebAssembly、Python、CLI 向けの Formulon のインストール方法です。ソースからのビルドと、Node・Python のバージョン要件も扱います。
---

# インストール

ワークブックを動かす場所に合う実行入口を選びます。

::: warning 本番での導入
README のコマンドは、Formulon を試すためのものです。本番のサービスでは、ロックファイルをコミットし、記録された正確なバージョンをインストールして、アップグレードは意図して行ってください。[CHANGELOG](https://github.com/libraz/formulon/blob/main/CHANGELOG.md) と [アップグレードガイド](/ja/guides/upgrading) を読み、新しいバージョンで自分のワークブックを試してから出荷します。Formulon は 1.0 より前なので、マイナーリリースで API が変わることがあります。
:::

以下のインストール例は、このドキュメントが説明するバージョンを入れます。同じリリースを自分でビルドする場合は、[ソースからビルドする](/ja/development/build-from-source) を参照してください。cell パッケージは別のリリース周期です。実行時のロケールと Excel プロファイルの操作は [言語切り替え](/ja/cell/language-switching) にまとめています。

## JavaScript / WebAssembly

::: code-group

```sh [npm]
npm install --save-exact @libraz/formulon@{{ DOCS_VERSION }}
```

```sh [yarn]
yarn add --exact @libraz/formulon@{{ DOCS_VERSION }}
```

```sh [pnpm]
pnpm add --save-exact @libraz/formulon@{{ DOCS_VERSION }}
```

:::

ブラウザ、ワーカー、Node サービスで WASM ビルドを使う場合はこのパッケージを使います。ESM 専用で、Node で使う場合は Node 22 以降が必要です。TypeScript で使う場合は TypeScript 5.7 以降が必要です。型定義が `Uint8Array<ArrayBuffer>` を使い、`esnext.disposable` の lib を参照しており、それより古いコンパイラーはこれらを扱えないためです。ネイティブアドオンの型定義も同じ最低バージョンです。

既定の WASM 入口と `formulon-cell` の標準ローダーは単一スレッドで動作し、オリジン間分離を必要としません。並列版の `@libraz/formulon/threads` にはオリジン間分離されたページが必要です。ヘッダーは [オリジン間分離](/ja/runtimes/wasm#cross-origin-isolation) を参照してください。

### 対応する実行環境

| 環境 | 状況 |
|---|---|
| Node.js | 22 以降。WASM パッケージもネイティブアドオンも同じ |
| ブラウザー | Chrome、Edge、Firefox、Safari の現行のメジャーバージョン |
| `@libraz/formulon/threads` | オリジン間分離されたページが必要。分離できない場合は既定の入口を使う |
| Deno、Bun | 未検証。動くとも動かないとも言っていない |

## Python

```sh
python -m pip install formulon=={{ DOCS_VERSION }}
```

スクリプト、ノートブック、バッチジョブで使います。wheel は Python 3.10 以降が必要で、Formulon C ABI の単独の WebAssembly モジュールと、それを `wasmtime` 経由で呼び出す純 Python ラッパーを同梱しています。NumPy、Cython、pybind11 は実行時には不要です。

## CLI

シェルや CI から `eval`、`recalc`、ワークブックの検査を行うには単体バイナリを使います。[GitHub Releases](https://github.com/libraz/formulon/releases) にはプラットフォームごと（`darwin-arm64`、`linux-x64`、`linux-arm64`）のアーカイブがあり、それぞれ `.sha256` のチェックサムファイルが付いています。

```sh
curl -LO https://github.com/libraz/formulon/releases/download/v{{ DOCS_VERSION }}/formulon-{{ DOCS_VERSION }}-linux-x64.tar.gz
tar -xzf formulon-{{ DOCS_VERSION }}-linux-x64.tar.gz
export PATH="$PWD/formulon-{{ DOCS_VERSION }}-linux-x64:$PATH"

formulon --version
formulon eval '=SUM(1,2,3)'
formulon recalc input.xlsx -o output.xlsx
```

`formulon --version` は `formulon <version>` を出力します。`PATH` 上のバイナリが、入れたものと同じか確かめる最も手早い方法です。`eval`、`recalc`、`dump`、`paginate` は、Excel プロファイルを指定する `--profile` と、評価時刻を固定する `--now` を受け付けます。

## formulon-cell

::: code-group

```sh [npm]
npm install --save-exact @libraz/formulon-cell@0.15.2 @libraz/formulon-cell-vue@0.15.2
```

```sh [yarn]
yarn add --exact @libraz/formulon-cell@0.15.2 @libraz/formulon-cell-vue@0.15.2
```

```sh [pnpm]
pnpm add --save-exact @libraz/formulon-cell@0.15.2 @libraz/formulon-cell-vue@0.15.2
```

:::

`@libraz/formulon-cell` はフレームワークに依存しないコアです。使うフレームワークに合わせて `@libraz/formulon-cell-vue` または `@libraz/formulon-cell-react` を追加してください。詳しくは [formulon-cell のインストール](/ja/cell/install) を参照してください。

## ソースから

このドキュメントが対象とするタグをチェックアウトしてビルドします。

```sh
git clone https://github.com/libraz/formulon.git
cd formulon
git checkout v{{ DOCS_VERSION }}
make build
make test
```

`make build` はデバッグビルドの CLI を `build/bin/formulon_cli` に生成します。WASM、Python、Native Node のバインディングには個別のビルドターゲットがあります。手順は [ソースからビルド](/ja/development/build-from-source)、`.node` アドオンの配置は [Native Node 連携](/ja/runtimes/node-native) を参照してください。
