---
description: WASM、Native Node、Python、CLI、C の各実行環境について、パッケージと選ぶ条件、導入ガイド、API リファレンス、共通ページへ案内します。
---

# 実行環境と API リファレンス

Formulon は 1 つの計算コアを複数の実行環境から使えるようにします。数式の意味ではなく、どこに配置してどう動かすかで選びます。2 つの実行環境でワークブックの結果が変わる場合は、不具合か、文書化された互換性差分として扱います。

::: info 同じエンジン、異なる実行環境
WASM、Python、Native Node、CLI は共通の計算処理を使います。変わるのはパッケージ構成、ファイルアクセス、メモリ所有権、起動コスト、ホスト側のエラーの受け渡しです。
:::

## 実行環境の一覧 {#runtime-map}

| 実行環境 | パッケージ | 選ぶ条件 | ガイド | リファレンス |
| --- | --- | --- | --- | --- |
| WASM | npm の `@libraz/formulon` | ブラウザ、ワーカー、ネイティブアドオン前提なしの Node | [WASM ガイド](/ja/runtimes/wasm) | [WASM API](/ja/api/wasm): `@libraz/formulon` モジュール、ネイティブ値、`FormulonError`、`Workbook` と `Sheet` のメソッド |
| Native Node | `@libraz/formulon-native`（ソースからビルド） | プラットフォーム別の `.node` アドオンを配置できる Node サービス | [Native Node ガイド](/ja/runtimes/node-native) | 個別のリファレンスはなし。アドオンは WASM と同じ `Workbook` のメソッドを持つ（ソースからビルドする N-API アドオン、ワークブックメソッド、明示的な解放）。[API とパッケージの一覧](/ja/api/surfaces)を参照 |
| Python | PyPI の `formulon` | スクリプト、ノートブック、データパイプライン、一括再計算 | [Python ガイド](/ja/runtimes/python) | [Python API](/ja/api/python): `formulon`、`Workbook`、`Sheet`、ネイティブ値、`FormulonError` |
| CLI | GitHub Releases の `formulon` バイナリ | シェル処理、CI スナップショット、問題の再現 | [CLI ガイド](/ja/runtimes/cli) | [CLI リファレンス](/ja/api/cli): `eval`、`recalc`、`dump`、`paginate`、`profiles`、各コマンドの動作 |
| C | 安定した C11 ABI（ソースからビルド。`formulon_static` または共有ライブラリ `formulon`） | 独自の言語バインディングやネイティブホスト | なし | [C API](/ja/api/c): 安定した C11 ABI、レコードのバージョン管理、ポインタの有効期間、独自バインディング |

## 共通ページ {#shared-pages}

| ページ | 範囲 |
| --- | --- |
| [API とパッケージの一覧](/ja/api/surfaces) | API・パッケージごとの成熟度と構成の違い |
| [API の規約](/ja/api/conventions) | サーフェス共通のネイティブ値、エラー、A1 文字列、部分更新 |
| [シンボル索引](/ja/api/index-symbols) | WASM・Python・C の全シンボルと、それを説明するページ |
| [アップグレード](/ja/api/upgrading) | バージョン間の移行で注意する変更点 |

## 選び方 {#choosing}

これらの実行環境に MCP と C ABI を加えた選び方は、[実行入口を選ぶ](/ja/start/choose-runtime) にまとめています。

正確なシグネチャとバインディングごとの違いは上のリファレンスにあります。まず [API とパッケージの一覧](/ja/api/surfaces) から確認してください。概念的な挙動は先に [ワークブックエンジン](/ja/workbook/) と [互換性](/ja/compatibility/) を読んでください。

## 互換性の確認 {#not-decided-here}

実行環境の選択だけでは Excel 互換性は保証できません。重要なワークブックで使う前に [互換性](/ja/compatibility/) を確認し、自分のファイルで検証してください。
