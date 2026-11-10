---
description: WASM、Python、Native Node、CLI は同じエンジンを共有し、パッケージ形態・メモリ・エラーの扱いが異なります。各実行環境のパッケージとページを一覧にしています。
---

# 実行環境

Formulon は 1 つの計算コアを複数の実行環境から使えるようにします。数式の意味ではなく、どこに配置してどう動かすかで選びます。2 つの実行環境でワークブックの結果が変わる場合は、不具合か、文書化された互換性差分として扱います。

::: info 同じエンジン、異なる実行環境
WASM、Python、Native Node、CLI は共通の計算処理を使います。変わるのはパッケージ構成、ファイルアクセス、メモリ所有権、起動コスト、ホスト側のエラーの受け渡しです。
:::

| 実行環境 | パッケージ | 選ぶ条件 |
| --- | --- | --- |
| [WASM](/ja/runtimes/wasm) | npm の `@libraz/formulon` | ブラウザ、ワーカー、ネイティブアドオン前提なしの Node |
| [Python](/ja/runtimes/python) | PyPI の `formulon` | スクリプト、ノートブック、データパイプライン、一括再計算 |
| [Native Node](/ja/runtimes/node-native) | `@libraz/formulon-native`（ソースからビルド） | プラットフォーム別の `.node` アドオンを配置できる Node サービス |
| [CLI](/ja/runtimes/cli) | GitHub Releases の `formulon` バイナリ | シェル処理、CI スナップショット、問題の再現 |

## 選び方

これらの実行環境に MCP と C ABI を加えた選び方は、[実行入口を選ぶ](/ja/start/choose-runtime) にまとめています。

正確なシグネチャとバインディングごとの違いは [API リファレンス](/ja/api/) にあります。まず [API とパッケージの一覧](/ja/api/surfaces) から確認してください。

## 互換性の確認

実行環境の選択だけでは Excel 互換性は保証できません。重要なワークブックで使う前に [互換性](/ja/compatibility/) を確認し、自分のファイルで検証してください。
