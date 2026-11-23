---
title: 'formulon-cell：Excel 風の表計算コンポーネント'
description: formulon-cell は、数式バー、リボン、ダイアログを備えた Excel 風の表計算を Web ページに組み込むコンポーネントです。React、Vue、素の DOM に対応します。
---

# formulon-cell

`@libraz/formulon-cell` は、Web ページの中に表計算ソフトを組み込むための UI キットです。数式バー、リボン、シート見出し、ダイアログを備えたキャンバス描画のグリッドを表示し、計算は Formulon の WASM エンジンが行います。コアパッケージはフレームワークに依存しない DOM 実装で、React と Vue のパッケージは同じマウント処理を包む薄いアダプターです。

::: warning 互換性の現状
formulon-cell はデスクトップの表計算ソフトと同じ挙動を目指していますが、まだベータ版です。基本的なワークブック操作は使えます。一方、ダイアログ、コントロールの細かな挙動、キーボード操作、アクセシビリティはデスクトップ版と同等であることを保証しておらず、不具合が残っている可能性があります。そのまま置き換えられる製品や完成したエンドユーザー向け製品としてではなく、評価用の組み込み部品として扱ってください。
:::

コアとアダプターは同じバージョンでインストールしてください。パッケージは `@libraz/formulon` に依存し、Node.js 22 以降が必要です。インストールコマンドと最初のマウント例は [インストール](/ja/cell/install) にあります。

## パッケージ

| パッケージ | 用途 |
| --- | --- |
| `@libraz/formulon-cell` | ホストが DOM とライフサイクルを管理する場合に使います。 |
| `@libraz/formulon-cell-react` | React 18 以降のアプリケーションで使います。 |
| `@libraz/formulon-cell-vue` | Vue 3.3 以降のアプリケーションで使います。 |

<DiagramLayers
  label="WASM エンジンの @libraz/formulon の上に formulon-cell のコアパッケージがあり、toolbar と extensions のサブパスも提供します。React と Vue のアダプター、またはプレーンな DOM ホストがコアをマウントします。"
  caption="アダプターがエクスポートするのは自身のコンポーネントだけです。Workbook、ポリシーヘルパー、型はコアから読み込みます。"
  :layers="[
  { title: 'エンジン', nodes: [{ label: '@libraz/formulon', note: 'WASM 計算エンジン' }] },
  { title: 'コア', nodes: [
    { label: '@libraz/formulon-cell', note: 'Workbook、mount、ポリシーヘルパー、型' },
    { label: '/toolbar', note: 'リボンの部品' },
    { label: '/extensions', note: '拡張ファクトリー' }
  ] },
  { title: 'ホスト', nodes: [
    { label: '@libraz/formulon-cell-react', note: 'React 18 以降' },
    { label: '@libraz/formulon-cell-vue', note: 'Vue 3.3 以降' },
    { label: 'プレーンな DOM ホスト', note: 'mount() を直接呼ぶ', tone: 'alt' }
  ] }
]" />

アダプターはコアパッケージを依存関係としてインストールし、自身のコンポーネント、フック、コンポーザブルと、それらの props の型だけをエクスポートします。`Workbook`、ポリシーヘルパー、型は `@libraz/formulon-cell` から、リボンの部品は `/toolbar` から、拡張ファクトリーは `/extensions` から読み込みます。

## 目的に合わせた始め方

次の 3 つのデモは、同じグリッドを異なる設定で表示します。周辺 UI、ユーザーが編集できるセル、表示範囲は、それぞれ独立したオプションです。

### 読み取り専用のワークブックビューアー

ワークブックを表示し、セルの選択とコピーだけを許可する場合は、`embedded` UI プロファイルと `viewerPolicy()` を使います。

```ts
import { mount, viewerPolicy, Workbook } from '@libraz/formulon-cell'
import '@libraz/formulon-cell/styles.css'

const workbook = await Workbook.load(reportBytes)
const instance = await mount(host, {
  workbook,
  ui: {
    profile: 'embedded',
    features: { clipboard: true, shortcuts: true }
  },
  policy: viewerPolicy(),
  contextMenu: { mode: 'disabled' }
})
```

レポートの一部だけを表示する場合は、`{ mode: 'fixed', range: 'A1:I41' }` のような固定の `viewport` を追加します。詳しくは [オプション](/ja/cell/options#viewport) を参照してください。

<CellEmbedDemo scenario="viewer" />

### 入力セルを限定したフォーム

シートを事前入力し、指定したセルだけに値を入力できるようにする場合は `fixedFormPolicy()` を使います。

```ts
const instance = await mount(host, {
  workbook,
  ui: {
    profile: 'embedded',
    features: { clipboard: true, shortcuts: true }
  },
  policy: fixedFormPolicy(['B3:D21']),
  viewport: { mode: 'fixed', range: 'A1:F25', tabNavigation: 'editable' }
})
```

初期値はポリシーの対象外である `Workbook` と `Sheet` のファサードからホストが入力し、ユーザーの編集はポリシーで制御します。ホストの書き込みとポリシーで判定される変更の違いは [埋め込み](/ja/cell/embedding#host-owned-updates-and-user-commands) で説明します。

<CellEmbedDemo scenario="form" />

### アプリケーションがツールバーを所有する場合

周囲のツールバーやメニューをアプリケーション側で用意する場合は、`minimal` または `embedded` プロファイルから始めます。ホスト側のコンテキストメニュー、コマンドの実行、組み込みダイアログの起動を組み合わせられます。詳しくは [埋め込み](/ja/cell/embedding#host-owned-toolbar) を参照してください。

<CellEmbedDemo scenario="profiles" />

## ドキュメントの構成

- [インストール](/ja/cell/install) — パッケージ、スタイル、最初のマウント、サイズ、エラー、破棄。
- [バンドラ設定](/ja/cell/bundler) — Vite の設定と WASM アセットの確認。
- [オプション](/ja/cell/options) — UI プロファイル、機能スイッチ、ポリシー、ビューポート、メニュー、実行時変更。
- [プラットフォームと Mac UI](/ja/cell/platform) — `default`、`mac`、`auto` の選択と Mac 専用 UI。
- [言語を切り替える](/ja/cell/language-switching) — UI 辞書、ワークブックプロファイル、数式文字列、ホスト側コントロールの同期。
- [埋め込み](/ja/cell/embedding) — ビューアー、フォーム、カスタム UI、ホスト更新。
- [モーダルとダイアログ](/ja/cell/modals) — オーバーレイの配置とダイアログ起動メソッド。
- [リボンツールバー](/ja/cell/toolbar) — インラインまたは独立したリボン、タブ構成、ホスト側のフック、コマンド。
- [グラフ](/ja/cell/charts) — グラフの作成、セルと系列の対応、設定できる項目。
- [セルの独自表示と数式ヒント](/ja/cell/custom-cells) — 表示フォーマッターと、入力候補に出す名前。
- [React / Vue アダプター](/ja/cell/frameworks) — React と Vue の利用方法。
- [フックとコンポーザブル](/ja/cell/hooks) — 選択、編集、言語設定に連動するホスト UI の例。
- [API 一覧](/ja/cell/api) — 公開 API とイベント。
- [アップグレード](/ja/cell/upgrading) — 新しいリリースへ移行するときに変更する点。
- [デモ](/ja/cell/demo) — 操作できるサンプル。
- [拡張](/ja/cell/extensions) — 任意 UI の追加、置換、削除。
- [テーマ](/ja/cell/theming) — 組み込みテーマと CSS トークンの上書き。
- [国際化](/ja/cell/i18n) — ロケール辞書とラベルの上書き。
- [ホスト統合](/ja/cell/host-integration) — ファイル、状態、印刷、ホストコールバック。
- 関連: グリッドの計算を担うエンジンは [Formulon](/ja/)、UI を使わずに AI エージェントがワークブックを編集するための MCP サーバーは [formulon-mcp](/ja/mcp/) です。
