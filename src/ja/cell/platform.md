---
title: formulon-cell のプラットフォーム
description: 既定または Mac のスプレッドシート UI を選び、Mac 専用 UI をホストアプリケーションへ接続します。
---

# プラットフォームと Mac UI

スプレッドシートのプラットフォームは `ui.platform` で選択します。`ui.profile` とは独立しており、プロファイルが機能の範囲を選び、プラットフォームが固有の操作やリボンの配置を選びます。

| 値 | 動作 |
| --- | --- |
| `default` | 既定のスプレッドシート UI を使います。`platform` を省略した場合の既定値です。 |
| `mac` | Mac のリボンと操作方法を明示的に選びます。 |
| `auto` | ブラウザーのプラットフォームから解決します。iPad と iPhone のユーザーエージェント、およびタッチ対応の `MacIntel` は `default` にフォールバックします。 |

マウント前に解決結果が必要な場合は、リゾルバーを使います。

```ts
import {
  mount,
  resolveSpreadsheetPlatform,
  type SpreadsheetPlatform,
} from '@libraz/formulon-cell'

const requested: SpreadsheetPlatform = 'auto'
const resolved = resolveSpreadsheetPlatform(requested)
const instance = await mount(host, {
  ui: { profile: 'full', platform: requested },
})

console.log(resolved) // 'mac' or 'default'
```

`ui.platform` は選択済みの `ui.profile` を変更しません。たとえば `{ profile: 'embedded', platform: 'mac' }` は埋め込み用の表示を保ちながら、Mac のプラットフォーム動作を選びます。マウント後に両方を変更することもできます。

```ts
instance.update({ ui: { profile: 'full', platform: 'mac' } })
```

`update({ ui })` はワークブックを置き換えません。`ui` は全体が置き換わり、省略した項目は既定値に戻るため、維持したい UI 設定もまとめて渡してください。Mac から別のプラットフォームへ変更すると、開いている数式パレットを閉じ、保留中の下書きを破棄します。プロファイルと機能スイッチは [オプション](/ja/cell/options#ui-profile-and-feature-switches) を参照してください。

## シートのジオメトリとレンダリングスケール {#sheet-geometry}

### グリッドのスケール {#grid-scale}

プラットフォームはグリッドのサイズも決めます。グリッドは、シートのズームに掛け合わせる画面スケールで配置されます。`default` は 1、`mac` は 0.75（1 ポイントが画面の 1 ピクセル）です。

- 列幅と行の高さは画面ピクセルの整数に丸められます。
- 行の高さは最大 409.5 pt です。
- 行見出しの列の幅は `default` で 32 px、`mac` で 23 px です。
- セルエディター、グラフ、画像、図形も同じスケールで配置されます。
- `--fc-cell-text-size` はセルの文字サイズを決め、既定値は `--fc-text-cell` です。[テーマ](/ja/cell/theming#public-grid-tokens) を参照してください。

### ワークブックのサイズ {#workbook-sizes}

マウントが作成するワークブックはプラットフォームに従います。Mac のワークブックはエンジンの Mac プロファイル（フォント、既定の行の高さ、基本の列幅）から作られ、`default` のワークブックはロケールのフォントと Windows の既定の行の高さを明示します。同じワークブックはホストからも `Workbook.createDefault({ locale, platform })` で作れます。`platform` は `default` か `mac` です。

渡したワークブックや読み込んだワークブックは、ファイルに保存されたサイズを保ちます（マウントと同じ `locale` と `platform` を `Workbook.load()` に渡すと、ファイルを同じプロファイルで開きます）。マウントはそのワークブックにプラットフォームの列幅モデルを適用します。Mac の列幅は Mac の数字幅の規則に従うため、同じ保存値でも 2 つのプラットフォームでピクセル数が異なることがあります。

`mac` プラットフォームではシートに `History` という名前を付けられます。`default` ではこの名前は予約されています。

### 行の高さ {#row-heights}

行ごとの高さを持たない行は、シートのエンジンの表示上の既定の行の高さでレイアウトされます。既定値を宣言していないシートは、標準フォントの行の高さになります。`default` プラットフォームでは、英語が 15 pt（20 px）、日本語が 18.75 pt（25 px）です。`mac` では、`customHeight` のない既定値が宣言されていても、標準フォントに計測された行の高さがあれば、画面上ではその行の高さが優先されます（[シートの既定値](/ja/workbook/presentation#sheet-defaults)）。既定で行を非表示にするシートは、行を表示した場合の高さで表示します。

高さを明示していない行は、その行で最も大きいフォントサイズに合わせて高くなります。大きいフォントが切れることはなく、小さいフォントで余白が残ることもありません。この高さはワークブック側の変更を含むフォントの変更に追従し、レイアウト、描画、ヒットテストに使われます。ファイルに保存された高さやユーザーが設定した高さはそのまま保たれます。

### プラットフォームの変更 {#platform-changes}

プラットフォームが変わると、`update({ ui })` は行の高さと列幅を読み直し、Undo 履歴を消去します。記録済みのサイズが以前のプラットフォームで計算された値だからです。プラットフォームを変えない変更とテーマの変更では、サイズも履歴も保たれます。

## Mac リボン

### リボンと描画タブ {#mac-draw-tab}

Mac のプラットフォームには、専用のリボンタブ、ショートカット、ダイアログがあります。ホームタブはデスクトップの Mac 版と同じ配置で、切り取り、コピー、書式のコピー/貼り付けはアイコンとテキストの行、挿入、削除、書式は大きなタイルです。セルのコンテキストメニューも Mac のメニューと文言で描画されます。Mac のタブ構成、`mac.` で始まるコマンド ID、独立したツールバー向けの `excel365Mac` のリボンモデルは [リボンツールバー](/ja/cell/toolbar#platform-differences) を参照してください。

組み込みの Mac リボンは `ui.platform: 'mac'` で使えます。描画タブには黒と赤のペン、鉛筆、蛍光ペン、消しゴム、トラックパッドの操作があります。インクはマウント中のセッション用イラスト層に保存され、1 ストロークは最大 2,000 点です。ワークブックのデータには書き込まれず、`.xlsx` に保存されません。ストロークを確定する前に、現在のポリシーで対象セルが認可されます。

### セルにフォーカス {#mac-focus-cell}

Mac のリボンの [表示] > [セルにフォーカス] は、[セルにフォーカス]、[フォーカス セルの色]、[自動強調表示を表示する] のメニューです。

- [セルにフォーカス] はオンの間チェックが付き、アクティブセルの行と列をシート全体にわたって薄い緑の帯で強調します。選択範囲は帯から外れ、行と列の見出しは強調されません。セル自身の塗りつぶしがあるセルは、その塗りつぶしのままです。
- [自動強調表示を表示する] は既定でオンです。検索で Enter を押して一致したセルに移ると、そのセルの行と列を同じように強調します。強調は、検索の一致以外で選択が変わるか、検索ボックスを閉じると消えます。
- どちらもスプレッドシートの表示設定で、ワークブックには保存されません。
- [フォーカス セルの色] は使えません。

### シート ビュー {#mac-sheet-view}

[表示] タブの [シート ビュー] グループは、シートの名前付きビューを保持します。ビューが保持するのは、オートフィルターの範囲と条件、並べ替えキー、ウィンドウ枠の固定、非表示の行と列です。切り替えでは [既定] か保存済みのビューを選びます。

- [新規]（`mac.view.sheetViewNew`）は [一時ビュー] を開きます。
- [保持]（`mac.view.sheetViewKeep`）は名前を付けて保存します。
- [終了]（`mac.view.sheetViewExit`）は [既定] に戻ります。
- [オプション]（`mac.view.sheetViewOptions`）は [シート ビューのオプション] ウィンドウを開きます。ウィンドウには [既定] とそのシートの保存済みビューが並び、一覧の上に [名前の変更]、[複製]、[削除] があり、[切り替え] が既定のボタンです。

名前は空にできず、セミコロンを含められず、同じシートの別のビューと重複できません。[既定] の名前は変更できません。

### 環境設定 {#mac-preferences}

[環境設定] ウィンドウ（`dialogs.open('preferences')`）には、2 つのグループに 4 つのペインがあります。ペインを指定しない場合は [すべて表示] で開きます。

| グループ | ペイン | 内容 |
| --- | --- | --- |
| オーサリング | 表示 | アクティブなシートの [ゼロ表示] の設定。 |
| オーサリング | オートコレクト | オートコレクトのオプション。 |
| 数式とリスト | 計算 | 計算モードと反復計算の設定。 |
| 数式とリスト | エラー チェック | バックグラウンドでのチェックのオン/オフ、無視したエラーのリセット、エラー規則ごとの切り替え。 |

### ショートカットとポインターの対象 {#mac-shortcuts}

ショートカット機能が有効な場合、グリッドでは次の Mac 用キー操作を使えます。

| ショートカット | 操作 |
| --- | --- |
| `Control+U` | アクティブセルの既存の内容を編集します。 |
| `Command+Control+V` | 対応する機能が有効な場合、形式を選択して貼り付けを開きます。 |
| `Option+Left` / `Option+Right` | 前または次のシートへ移動します。 |

Mac の画面では、ステータスバーの縮小・拡大ボタンと数式バーの入力欄は、ポインターで押せる範囲が 24 px 以上あります。アイコン、倍率の表示、描画される入力欄の大きさは変わりません。

## 関数の引数パレット {#function-arguments-palette}

Mac の関数の引数パレットはモーダルではありません。開くとインライン編集または数式バーの下書きを一時停止し、キャンセルで下書きの文字列、フォーカス、キャレットまたは選択範囲を復元します。複合数式の関数呼び出し内にキャレットがある場合も同じです。引数を編集すると、周囲の数式を保ったまま対象の関数呼び出しだけが変更されます。ピッカーは現在のワークブックから関数カタログを読み、カテゴリ別に表示します。「最近使った関数」には、マウント中のスプレッドシートで挿入に成功した関数を記録します。

ホスト UI から開くには `instance.dialogs.open('functionArguments', { name?, category? })` を使います。`name` が関数名の場合は `category` を無視します。利用できるカテゴリは `all`、`recent`、`logical`、`lookup`、`text`、`datetime`、`math`、`financial`、`dynamicArray`、`statistical`、`engineering`、`information`、`database`、`compatibility`、`cube`、`web` です。`instance.dialogs.close('functionArguments')` は、どちらのホストでも関数の引数の UI を閉じます。Mac ではこのパレットを閉じます。

`host.functionArgumentHelp` には関数の正規名、0 始まりの引数インデックス、現在のロケールが渡されます。`label` を省略するとカタログの引数ラベルを使います。説明と参照リンクはホスト側のプロバイダーから取得します。パレットは引数インデックス `0` の戻り値からヘルプリンクを読みます。オブジェクト内のプロパティの順序は関係ありません。参照 URL は許可されたスキーム（`http:`、`https:`、`mailto:`、`tel:`）を使ってください。相対パスはリンクとして表示されません。

```ts
import { mount, type FunctionArgumentHelpProvider } from '@libraz/formulon-cell'

const functionArgumentHelp: FunctionArgumentHelpProvider = (
  functionName,
  argumentIndex,
  locale,
) => {
  if (functionName.toUpperCase() !== 'SUM' || argumentIndex !== 0) return null
  const japanese = locale.toLowerCase().startsWith('ja')
  return {
    url: japanese
      ? 'https://formulon.libraz.net/ja/workbook/formula-engine'
      : 'https://formulon.libraz.net/workbook/formula-engine',
    label: japanese ? '数値' : 'numbers',
    description: japanese ? '加算する値または範囲です。' : 'The values or range to add.',
  }
}

const instance = await mount(host, {
  ui: { profile: 'full', platform: 'mac' },
  host: { functionArgumentHelp },
})
```

React と Vue のコンポーネントは `host` をコアのマウントへ渡します。`FunctionArgumentHelpProvider` 型は `@libraz/formulon-cell` から読み込みます。Vue の例では、プロバイダーをコンポーネントのプロパティとして受け取ります。

::: code-group

```tsx [React]
import { Spreadsheet } from '@libraz/formulon-cell-react'

<Spreadsheet
  ui={{ profile: 'full', platform: 'mac' }}
  host={{ functionArgumentHelp }}
/>
```

```vue [Vue]
<script setup lang="ts">
import type { FunctionArgumentHelpProvider } from '@libraz/formulon-cell'
import { Spreadsheet } from '@libraz/formulon-cell-vue'

defineProps<{ functionArgumentHelp: FunctionArgumentHelpProvider }>()
</script>

<template>
  <Spreadsheet
    :ui="{ profile: 'full', platform: 'mac' }"
    :host="{ functionArgumentHelp }"
  />
</template>
```

:::

## Mac リボンのダイアログ {#mac-ribbon-dialogs}

これらのダイアログは Mac リボンから開きます。ホストから開く場合は、表のコマンド ID をリボンの `execute(id)` に渡します。[リボンツールバー](/ja/cell/toolbar#toolbarinstance) を参照してください。`instance.commands.execute(id)` は、ゴール シークとデータ テーブル（What-If メニューの項目）を除くすべての経路を実行できます。ゴール シーク、統合、小計は、ワークブックを変更する前にインスタンスのポリシーを確認します。

| リボンの経路 | コマンド ID | 対応範囲と上限 |
| --- | --- | --- |
| データ → What-If 分析 → ゴール シーク | `mac.data.goalSeek` | 最大 100 回の反復で解を求めます。 |
| データ → What-If 分析 → データ テーブル | `mac.data.dataTable` | 行と列の入力セルを指定します。エンジンがデータ テーブルに対応している必要があります。結果は読み取り専用の `{=TABLE()}` セルで、結果ブロックへの編集は拒否されます。 |
| データ → 統合 | `mac.data.consolidate` | `sum`、`average`、`count`、`min`、`max` に対応し、統合するソース範囲は合計 100,000 セルまでです。 |
| データ → 小計 | `mac.data.subtotal` | アクティブシートのみです。入力は 100,000 行、出力は 100,000 セル、グループは 1,000 個までです。エンジンの `SUBTOTAL` 対応が必要で、処理できないオブジェクトや空きのない出力領域は拒否されます。 |
| 挿入 → スパークライン | `mac.insert.sparkline` | 矩形のソース範囲、1 セルの出力先、`line`、`column`、`win-loss` に対応します。 |
| 挿入 → スライサー | `mac.insert.slicer` | 既存のワークブックテーブルと、そのテーブルの列が必要です。 |
| 校閲 → ブック統計 | `mac.review.stats` | シート、入力済みセル、数式、数値、文字列、ブール値、エラー、テーブル、コメント、ハイパーリンク、使用行、使用列を数え、開くたびに再集計します。 |

小計などの Mac データ操作もポリシーの対象で、Undo / Redo に記録されます。ホストのポリシー、オーバーレイ、ヘルパーは [オプション](/ja/cell/options)、[API 一覧](/ja/cell/api)、[モーダルとダイアログ](/ja/cell/modals)、[埋め込み](/ja/cell/embedding) を参照してください。

## 関連ページ

- [オプション](/ja/cell/options) — プロファイル、プラットフォーム、機能、ポリシーの解決。
- [リボンツールバー](/ja/cell/toolbar) — リボンのマウント、タブ構成、コマンドの実行。
- [API 一覧](/ja/cell/api) — リゾルバーの型とホストヘルパー。
- [React / Vue アダプター](/ja/cell/frameworks) — アダプターのプロパティとイベント境界。
- [フックとコンポーザブル](/ja/cell/hooks) — ホストパネルでの複数範囲の状態。
- [デモ](/ja/cell/demo) — ヘッダーで既定、Mac、自動を切り替える例。
