---
description: Formulon を使い始める手順です。実行環境の選択、インストール、数式の評価、.xlsx の再計算、Excel との比較の順に進みます。
---

# はじめる

Formulon は、Excel の操作画面を使わずに動くスプレッドシート計算エンジンです。実行する環境を選び、小さな数式でインストールを確認してから、実際に使うワークブックを検証します。

::: tip 表計算エンジンを初めて使う場合
[基本概念](/ja/start/concepts) では、3 製品の役割、セルの座標、数式・計算結果・表示文字列の違いを説明しています。読み進める途中で知らない言葉が出てきたら [用語集](/ja/glossary) を参照してください。
:::

## 推奨順序

<DiagramFlow
  :steps="[
    { label: '実行入口を選ぶ', note: 'WASM、Python、CLI、MCP など' },
    { label: 'インストール', note: '選んだ入口のパッケージ' },
    { label: '数式を 1 つ評価', note: 'パッケージが動くことを確認' },
    { label: 'ワークブックを 1 つ再計算', note: '実際に使うファイルで試す' },
    { label: 'Excel と比べる', note: '違う場合は互換性を確認' },
    { label: '利用例へ進む', note: '目的に近いシナリオを選ぶ' }
  ]"
  label="推奨順序。実行入口を選び、インストールし、数式を 1 つ評価し、ワークブックを 1 つ再計算し、結果を Excel と比べてから利用例へ進む"
  caption="まず数式 1 つで導入を確かめ、次に実際のワークブックで用途に合うかを確かめてから、利用例を組み立てます。"
/>

## 最初のタスク

| タスク | ページ |
| --- | --- |
| ワークブックの仕組みと 3 製品の役割を知る | [基本概念](/ja/start/concepts) |
| WASM / Python / Native Node / CLI / MCP / C ABI を選ぶ | [実行入口を選ぶ](/ja/start/choose-runtime) |
| パッケージを入れる | [インストール](/ja/start/install) |
| 1 つの数式を評価する | [数式を評価する](/ja/start/evaluate) |
| ワークブックを再計算する | [ワークブックを再計算する](/ja/start/recalculate) |
| 組み込み時のよくある失敗を直す | [トラブルシュート](/ja/start/troubleshooting) |

## 次に読むもの {#where-next}

| セクション | 内容 | 最初に読むページ |
| --- | --- | --- |
| [ガイド](/ja/tasks/) | シートの読み取り、日付の書き込み、ピボットとグラフの作成、XLSB の保存の手順と、ワークブックのライフサイクル、数式エンジン、再計算の説明、具体的な流れの例 | [ライフサイクル](/ja/workbook/lifecycle)、[数式エンジン](/ja/workbook/formula-engine)、[再計算](/ja/workbook/recalculation)、[アプリケーション例](/ja/scenarios/) |
| [実行環境と API](/ja/api/) | 実行環境ごとの導入手順と、WASM・Python・Native Node・CLI・C の API リファレンス | [WASM](/ja/runtimes/wasm)、[Python](/ja/runtimes/python)、[Native Node](/ja/runtimes/node-native)、[CLI](/ja/runtimes/cli)、[API 一覧](/ja/api/surfaces)、[WASM API](/ja/api/wasm)、[Python API](/ja/api/python)、[CLI リファレンス](/ja/api/cli) |
| [互換性](/ja/compatibility/) | 結果を Excel と比べる方法。数式の対応状況、ファイル形式、エラーモデル | [数式カバレッジ](/ja/compatibility/formula-coverage)、[ファイル形式サポート](/ja/compatibility/file-format-support)、[エラーモデル](/ja/compatibility/errors) |
| [formulon-cell](/ja/cell/) | Web アプリに埋め込む表計算 UI コンポーネント | [インストール](/ja/cell/install)、[組み込みガイド](/ja/cell/embedding) |
| [MCP サーバー](/ja/mcp/) | AI エージェント向けのワークブック操作ツール | [インストール](/ja/mcp/install) |
