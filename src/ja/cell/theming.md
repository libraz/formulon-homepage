---
title: テーマ
description: formulon-cell の組み込みテーマと、グリッドや浮動 UI に使う公開 CSS トークンを設定します。
---

# テーマ

`@libraz/formulon-cell/styles.css` を 1 回読み込み、組み込みテーマまたは CSS 変数の上書きを使います。同じテーマがグリッド、数式バー、メニュー、スプレッドシートのダイアログに適用されます。

## 組み込みテーマ

| テーマ | 用途 |
| --- | --- |
| `paper` | 明るい配色のアプリケーションです。既定のテーマです。 |
| `ink` | 暗い配色のアプリケーションです。 |
| `contrast` | 境界を強くした高コントラストの配色です。 |

```ts
instance.update({ theme: 'paper' })
instance.update({ theme: 'ink' })
instance.update({ theme: 'contrast' })
```

`update()` は `keys: ['theme']` の `update` を発行します。ユーザーが UI からテーマを選ぶと `instance.options.theme` が追従し、`source: 'user'` の `update` が発行されます。ユーザーの選択を次のマウントにも使う場合は、ホスト側で名前を保存し、`theme` オプションに渡します。

<CellEmbedDemo scenario="theme-locale" />

## アプリケーションテーマとワークブックテーマ

`paper`、`ink`、`contrast` はアプリケーションテーマです。`update({ theme })` は、マウントした画面のグリッド、リボン、数式バー、メニュー、ダイアログを変更します。ワークブックのメタデータは変更しません。

ページ レイアウトのリボンには、`office` と `gray` のワークブックテーマプリセットがあります。ワークブックのテーマ色と major / minor フォントを変更し、保存したファイルにも反映します。各プリセットの操作は個別の Undo / Redo 履歴になります。ワークブックテーマを変えても、アプリケーションテーマは `paper`、`ink`、`contrast` のままです。

<DiagramLayers
  label="独立した 2 つのテーマです。アプリケーションテーマは update({ theme }) で設定し、ワークブックには保存されません。ワークブックテーマプリセットはページ レイアウトのリボンから適用し、ワークブックと一緒に保存され、元に戻せます。"
  caption="一方を変えても、もう一方は変わりません。"
  :layers="[
  { title: '2 つのテーマ', nodes: [
    { label: 'アプリケーションテーマ', note: 'paper、ink、contrast。ブックに保存されない' },
    { label: 'ワークブックテーマプリセット', note: 'office、gray。ページ レイアウトのリボン。保存され、1 回で元に戻せる', tone: 'alt' }
  ] }
]" />

## ブランドテーマを作る

テーマ名には任意の文字列を使えます。独自の名前には完全な CSS パレットが必要で、`paper`、`ink`、`contrast` の色は自動で引き継がれません。通常は組み込みの `paper` を使い、ホスト側のラッパー内でブランド用の値だけを上書きします。

```css
.report-editor .fc-host[data-fc-theme="paper"],
.report-editor .fc-overlay-portal[data-fc-theme="paper"] {
  --fc-accent: #7c3aed;
  --fc-accent-strong: #6d28d9;
  --fc-accent-soft: color-mix(in srgb, var(--fc-accent) 12%, transparent);
  --fc-bg-rail: #f5f3ff;
  --fc-rule: #ddd6fe;
}
```

```ts
const instance = await mount(host, {
  workbook,
  theme: 'paper',
  overlays: { root: overlayPortal },
})
```

`overlayPortal` は同じ `.report-editor` ラッパー内に置きます。グリッドの外側にあるメニューやダイアログにも上書きを適用しながら、このスプレッドシートの範囲に限定できます。

## 公開グリッドトークン {#public-grid-tokens}

サポート対象の名前は `styles/tokens.css` に定義されています。よく使うグループは次のとおりです。

| グループ | 例 | 対象 |
| --- | --- | --- |
| 背景 | `--fc-bg`、`--fc-bg-elev`、`--fc-bg-rail`、`--fc-bg-header`、`--fc-bg-hover` | グリッドと周辺 UI の背景です。 |
| 文字 | `--fc-fg`、`--fc-fg-strong`、`--fc-fg-mute`、`--fc-fg-faint` | セルと補助テキストです。 |
| 罫線 | `--fc-rule`、`--fc-rule-strong`、`--fc-rule-soft` | グリッド線と区切り線です。 |
| 見出し | `--fc-header-bg`、`--fc-header-rule`、`--fc-header-fg`、`--fc-header-fg-active`、`--fc-header-fg-filtered`、`--fc-header-fg-active-weight`、`--fc-header-strip-outer`、`--fc-header-strip-inner`、`--fc-header-rule-outer`、`--fc-header-active-bar` | 行見出しと列見出しの塗りつぶし、見出しセル間の罫線、文字の色です。`--fc-header-fg-active` は選択中の見出しの色、`--fc-header-fg-active-weight` はその太さ（既定は 600）、`--fc-header-fg-filtered` はフィルターを通った行の行番号の色です。strip 系のトークンは外側の端からグリッド側へのグラデーションを決め、どちらも既定は `--fc-header-bg` です。`--fc-header-rule-outer` は strip の外側の端の罫線で、既定は `--fc-header-rule` です。`--fc-header-active-bar` は選択中の見出しの下のバーで、既定はアクセント色、`transparent` で消えます。`--fc-header-bg` と `--fc-header-rule` の既定値は `--fc-bg-rail` と `--fc-rule` で、Mac プラットフォームは独自の値を設定します。 |
| 選択 | `--fc-accent`、`--fc-accent-strong`、`--fc-accent-soft`、`--fc-selection-fill` | フォーカスと選択範囲です。 |
| セルの値 | `--fc-cell-auto-fg`、`--fc-cell-error-fg`、`--fc-cell-formula-fg`、`--fc-cell-bool-fg`、`--fc-cell-num-fg` | 値の種類ごとの文字色です。`--fc-cell-auto-fg` は色を指定していないセル文字の自動色で、`paper` と `contrast` では純粋な黒、`ink` では `--fc-fg` に従います。`paper` では、ほかの 4 つの値トークンもこの色を既定値にしています。 |
| 文字組み | `--fc-font-ui`、`--fc-font-mono`、`--fc-text-cell`、`--fc-cell-text-size`、`--fc-text-header` | フォントとセルのサイズです。`--fc-cell-text-size` はグリッドとセル内エディターが実際に使うサイズで、既定値は `--fc-text-cell` です。Mac プラットフォームは 16px（12 pt）を設定するため、Mac ではこちらを上書きしてください。 |
| ダイアログ | `--fc-radius-md`、`--fc-shadow-8`、`--fc-shadow-16` | 浮動 UI とダイアログです。 |

<CellTokenCascade :labels='{
  themeTag: `@layer fc.theme`,
  paperNote: `.fc-host[data-fc-theme="paper"]（既定）`,
  attrNote: `data-fc-theme で選択。update({ theme }) が書き込む`,
  hostTag: `すべての @layer の外`,
  host: `.fc-host またはその祖先に書いたホストの CSS`,
  resolvedTag: `解決結果`,
  resolved: `グリッドが描画に使う値`,
  resolvedNote: `リボンの --fc-tb-accent は --fc-accent にフォールバック`,
  caption: `下のバンドが上のバンドを上書きします。レイヤー外のホスト CSS は、セレクターに関係なく、同梱テーマのどの規則にも優先します。`,
  aria: `formulon-cell のトークンの優先順位です。@layer fc.theme 内の同梱テーマファイルを、レイヤー外のホスト CSS が上書きし、グリッドが描画に使う値が決まります。`
}' />

トークンは `.fc-host` に直接指定します。ホスト要素の外に置かれるメニューやダイアログにも適用する場合は、対応する `.fc-overlay-portal` に同じ値を指定してください。ポータルが引き継ぐのは、テーマ名と、ホスト要素にインラインで設定された `--fc-*` カスタムプロパティ（たとえば `host.style.setProperty('--fc-accent', '#0f766e')`）です。ホストから削除したプロパティはポータルからも削除されます。スタイルシートで宣言した変数は引き継がれないため、下の例のように `.fc-overlay-portal` にも指定してください。祖先セレクターで範囲を限定できますが、祖先要素だけに変数を設定しても、ホストに定義されたパッケージの値は上書きできません。

```css
.report-editor .fc-host,
.report-editor .fc-overlay-portal {
  --fc-font-ui: "Inter", system-ui, sans-serif;
  --fc-text-cell: 14px;
  --fc-bg-rail: #f8fafc;
  --fc-accent: #0f766e;
}
```

ページ表示用の `--fc-page-*`、メニューアイコン、モーションのトークンを含む全一覧は `styles/tokens.css` を参照してください。一覧にない名前は内部実装です。

## 独立したリボンを調整する

リボンは専用の `--fc-tb-*` トークンを使います。グリッドのアクセントカラーに追従するトークンと、独立したツールバーの色の設定方法は [リボンツールバー](/ja/cell/toolbar#styling) を参照してください。

## 要素リセットを持つホストページ {#element-reset}

リボンを含むパッケージのすべてのルールは CSS カスケードレイヤー（`fc.reset` から `fc.chrome` まで）に入っているため、レイヤー外のホスト CSS は `!important` なしで優先されます。ドキュメントテーマ、Tailwind の preflight、normalize 系のスタイルシートにある `button { padding: 0 }` のような要素リセットも、レイヤー外であれば同じように優先されます。リセットと同じ詳細度のルールをリセットの後に読み込み、リセット対象の要素を列挙して元に戻します。

```css
:where(.fc-host, .fc-overlay-portal) :is(button, input, select, textarea) {
  all: revert-layer;
}
```

`:where()` で詳細度をリセットと同じに保つため、ホスト自身のクラス単位の上書きは引き続き優先されます。

## オーバーレイとモーダルの色

ダイアログとメニューには、オーバーレイの配置先を通じて、テーマ名とホスト要素のインラインの `--fc-*` カスタムプロパティが渡されます。スタイルシートで `.fc-host` に宣言した変数はポータルに届かないため、`.fc-overlay-portal` にも指定してください。ネイティブの `<dialog>`、全画面表示要素、アプリケーションのモーダル内にスプレッドシートを置く場合は、浮動 UI を同じ境界に保つために `overlays.root` へ要素を渡します。配置は [モーダルとオーバーレイ](/ja/cell/modals) で扱っています。トークン名は変わりません。

## 次に読むページ

- [API 一覧](/ja/cell/api#theme-controller) — アプリケーションコードでのテーマの切り替え。
- [React / Vue アダプター](/ja/cell/frameworks) — フレームワークコンポーネントのインポートとサイズ指定。
- [拡張](/ja/cell/extensions) — スタイルを決める前に機能面を選ぶ。
