---
description: Formulon の API リファレンスの入口です。C API、WASM API、Native Node、Python API、CLI の各ページと、それらを比較する一覧へ案内します。
---

# API リファレンス

実行入口が決まっていて、具体的な API 詳細が必要な場合に読むセクションです。

| ページ | 範囲 |
| --- | --- |
| [API とパッケージの一覧](/ja/api/surfaces) | API・パッケージごとの成熟度と構成の違い |
| [C API](/ja/api/c) | 安定した C11 ABI、レコードのバージョン管理、ポインタの有効期間、独自バインディング |
| [WASM API](/ja/api/wasm) | `@libraz/formulon` モジュール、ネイティブ値、`FormulonError`、`Workbook` と `Sheet` のメソッド |
| [Native Node](/ja/runtimes/node-native) | ソースからビルドする N-API アドオン、ワークブックメソッド、明示的な解放 |
| [Python API](/ja/api/python) | `formulon`、`Workbook`、`Sheet`、ネイティブ値、`FormulonError` |
| [CLI リファレンス](/ja/api/cli) | `eval`、`recalc`、`dump`、`paginate`、`profiles`、各コマンドの動作 |
| [シンボル索引](/ja/api/index-symbols) | WASM・Python・C の全シンボルと、それを説明するページ |

サーフェス共通の規約（ネイティブ値、エラー、A1 文字列、部分更新）は [API の規約](/ja/guides/api-conventions) にあります。概念的な挙動は先に [ワークブックエンジン](/ja/workbook/) と [互換性](/ja/compatibility/) を読んでください。
