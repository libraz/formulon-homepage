---
title: React / Vue アダプター
description: formulon-cell を React / Vue から利用し、コアと同じ UI オプション、ホスト連携、イベントを使います。
---

# React / Vue アダプター

`@libraz/formulon-cell-react` と `@libraz/formulon-cell-vue` は、それぞれ `Spreadsheet` コンポーネント、`SpreadsheetToolbar` コンポーネント、4 つのフックまたはコンポーザブルをエクスポートします。どちらも同じコアのスプレッドシートをマウントするため、[オプション](/ja/cell/options) と [埋め込み](/ja/cell/embedding) で説明する設定がそのまま使えます。アダプターはそれ以外をエクスポートしません。`Workbook`、ポリシーヘルパー、型は `@libraz/formulon-cell` から、リボンの部品は `@libraz/formulon-cell/toolbar` から読み込みます。

## React でのマウント例

コアのスタイルシートはアプリケーションで 1 回だけ読み込みます。コンポーネントの高さは親要素で指定し、グリッドはその領域いっぱいに広がります。

UI 辞書とワークブックの Excel プロファイルをホストアプリケーションの言語に合わせるため、`locale` を明示します。この設定は、操作部品の構成を選ぶ `ui.profile` とは別です。

```tsx
import '@libraz/formulon-cell/styles.css'
import {
  fixedFormPolicy,
  type ContextMenuOptions,
  type SpreadsheetUiOptions,
  type ViewportConfig,
} from '@libraz/formulon-cell'
import { Spreadsheet } from '@libraz/formulon-cell-react'

// モジュール定数でプロパティを安定させます。内容が同じオブジェクトも再適用されません。
const ui: SpreadsheetUiOptions = {
  profile: 'embedded',
  features: { shortcuts: true, clipboard: true },
}
const policy = fixedFormPolicy(['A1:D21'])
const viewport: ViewportConfig = { mode: 'fixed', range: 'A1:D21', tabNavigation: 'editable' }
const contextMenu: ContextMenuOptions = { mode: 'disabled' }

export function OrderForm() {
  return (
    <div className="cell-frame">
      <Spreadsheet
        ui={ui}
        locale="en"
        policy={policy}
        viewport={viewport}
        contextMenu={contextMenu}
        onReady={(spreadsheet) => console.log('spreadsheet ready', spreadsheet)}
        onChange={(event) => console.log('applied batch', event.applied.length)}
        onCell={(event) => console.log('draft changed', event.at, event.value)}
      />
    </div>
  )
}
```

```css
.cell-frame {
  height: 560px;
  min-height: 0;
}

.cell-frame > * {
  height: 100%;
}
```

`onReady` は実行中の `SpreadsheetInstance` を受け取ります。外側のボタン、保存処理、ホストのダイアログから `applyChanges()`、`print()`、`dialogs.open()` などのメソッドを呼ぶ場合は、このインスタンスを保持してください。`policy` はユーザーが編集できる範囲を、`viewport` は表示・移動できる範囲を制御します。大きな画面に埋め込むフォームでは、両方を組み合わせると便利です。

コンポーネントは 1 回だけマウントします。`seed` と `signal` 以外のオプションのプロパティは、変わると `update()` で実行中のインスタンスに反映されます。そのため `workbook`、`ui`、`toolbar`、`theme`、`locale`、`policy`、`viewport`、`host` などのオプションを変えても再マウントは起きません。プロパティは内容で比較されます。配列は要素ごと、プレーンなオブジェクトはキーごとに比較し、関数、`Workbook` のようなクラスのインスタンス、DOM ノード、`AbortSignal` は同一性で比較します。内容が同じインラインのオブジェクトリテラルは再適用されませんが、インラインの関数はレンダリングのたびに新しい値になります。`undefined` に戻したプロパティは、そのオプションを既定値に戻します。

変わったキーはそれぞれ別の `update()` 呼び出しで反映されるため、インスタンスが拒否したキーがほかのキーの反映を妨げることはありません。編集中やダイアログ表示中に拒否された `locale` のような変更は `onError` で通知され、現在の値が保たれます。詳しくは [言語を切り替える](/ja/cell/language-switching#change-language-from-the-host) を参照してください。

## Vue でのマウント例

Vue パッケージも同じオプションをプロパティとして、同じイベントを emit として公開します。

```vue
<script setup lang="ts">
import '@libraz/formulon-cell/styles.css'
import {
  fixedFormPolicy,
  type CellEvent,
  type ContextMenuOptions,
  type SpreadsheetUiOptions,
  type ViewportConfig,
} from '@libraz/formulon-cell'
import { Spreadsheet } from '@libraz/formulon-cell-vue'

// setup 内の定数で、再描画をまたいでプロパティの参照を安定させます。
const ui: SpreadsheetUiOptions = {
  profile: 'embedded',
  features: { shortcuts: true, clipboard: true },
}
const policy = fixedFormPolicy(['A1:D21'])
const viewport: ViewportConfig = { mode: 'fixed', range: 'A1:D21', tabNavigation: 'editable' }
const contextMenu: ContextMenuOptions = { mode: 'disabled' }

function saveDraft(event: CellEvent) {
  console.log('draft changed', event.at, event.value)
}
</script>

<template>
  <div class="cell-frame">
    <Spreadsheet
      :ui="ui"
      locale="en"
      :policy="policy"
      :viewport="viewport"
      :context-menu="contextMenu"
      @cell="saveDraft"
      @change="(event) => console.log(event.status)"
    />
  </div>
</template>

<style>
.cell-frame {
  height: 560px;
  min-height: 0;
}

.cell-frame > * {
  height: 100%;
}
</style>
```

コンポーネントのテンプレート参照は `{ spreadsheet }`（マウント済みのインスタンスまたは `null`）を公開します。親の処理から命令的な API を呼ぶ場合に使います。アプリケーションの状態にインスタンスを保持するには、`ready` イベントが便利です。

## コンポーネントの主なオプション

どちらのコンポーネントも `SpreadsheetOptions` のキーごとにプロパティを持つため、[オプション一覧](/ja/cell/options#option-reference) がそのままプロパティの一覧になります。`seed` と `signal` はコンポーネントのマウント時に読まれ、それ以外は上記の更新の規則に従います。主な用途は次のとおりです。

| プロパティ | 主な用途 |
| --- | --- |
| `workbook` | ホストが読み込み・準備したワークブックをマウントします。 |
| `ui` | `embedded`、`minimal`、`standard`、`full` を選び、機能を切り替え、`platform` に `default`、`mac`、`auto` を指定します。 |
| `theme` | `paper`、`ink`、`contrast`、または独自の名前。 |
| `toolbar` | `@libraz/formulon-cell/toolbar` の `ribbon()` でコンポーネント内にリボンをマウントします。[リボンツールバー](/ja/cell/toolbar) を参照してください。 |
| `policy`、`viewport` | 読み取り専用のビューアーにする、編集をフォームのセルに限定する。表示範囲を制限し、Tab キーの移動を設定する。 |
| `contextMenu`、`overlays` | メニューをそのまま使う、変換する、ホストに渡す。メニューとダイアログをモーダルや全画面のルート内に置く。 |
| `locale`、`strings` | UI の言語を設定し、ラベルを上書きします。組み込みの言語セレクターは `ui.features.localeSwitcher` で有効にします。 |
| `extensions`、`formulaHints` | 拡張を追加します。数式の入力候補に名前を追加します。 |
| `host` | Watch Window のワークブック名、プリンタープロファイル、画面キャプチャ、Mac の引数ヘルプ。 |
| `spelling`、`autoCorrect`、`customLists`、`showAllNotes` | 校正サービス、ユーザー定義リスト、すべてのメモの表示。 |
| `uploadStatus`、`macroRecording` | ステータスバーの任意の表示を制御します。 |
| `seed`、`signal` | コンポーネントが作成したワークブックに最初の描画前に値を入れる。マウントを中止する。 |

React のコンポーネントは、ほかに `className`、`style`、`errorFallback`、`ref`（`spreadsheet` がインスタンスである `SpreadsheetRef`）、`children`（ノード、または実行中のインスタンスを受け取る関数）を受け付けます。Vue は `class`、`style`、`errorFallback` 関数と、マウント後に `{ spreadsheet }` を受け取るデフォルトスロットを受け付けます。

## イベントとフック / コンポーザブル

React のイベントプロパティと Vue の emit は同じイベントを扱います。Vue のテンプレートでは、camelCase の emit をケバブケースで購読します（例: `@selection-change`）。

| React | Vue | 用途 |
| --- | --- | --- |
| `onReady` | `ready` | マウントしたインスタンスを保持します。 |
| `onChange` | `change` | ユーザーの編集や `applyChanges()` の書き込みがまとめて適用されたときに反応します。 |
| `onCell` | `cell` | 変更されたセルを下書きの状態や分析に反映します。 |
| `onSelectionChange` | `selectionChange` | サイドパネルやフィールドのインスペクターを更新します。 |
| `onWorkbook` | `workbook` | ワークブックの差し替え後にホストの状態を更新します。 |
| `onLocaleChange` | `localeChange` | UI のロケールと文字列に追従します。 |
| `onUpdate` | `update` | テーマなど、ユーザーが変更したオプションを保存します（`source: 'user'`）。 |
| `onRecalc` | `recalc` | 保存状態の表示や、計算結果から作るホストの表示を更新します。 |
| `onError` | `error` | マウントの失敗、拒否されたオプションの変更、インスタンスの `error` イベントの `error`。 |

React のフックと Vue のコンポーザブルは、選択範囲、計算した表示値、イベント、言語設定をホストのコントロールに接続します。選択範囲のインスペクター、編集の表示、言語コントロールの共有、拒否された変更の表示は [フックとコンポーザブル](/ja/cell/hooks) にあります。

選択範囲の状態は `ranges` に選択中のすべての範囲（アクティブな範囲が先頭）を持つため、ホストのパネルで離れた範囲をまとめて集計できます。

## ツールバーコンポーネント {#toolbar-component}

`SpreadsheetToolbar` は `Spreadsheet` コンポーネントの外にリボンをマウントします。プロパティ、インラインの `toolbar` オプション、スタイルは [リボンツールバー](/ja/cell/toolbar) で説明します。

## マウントエラーとフォールバック {#mount-errors-and-framework-fallbacks}

インスタンスをマウントできない場合は `onError` / `error` が呼ばれます。React は `errorFallback`（ノードまたは描画関数）をグリッドの代わりに描画し、Vue は `errorFallback` 関数を呼んで返された VNode を描画します。生成された DOM を調べなくても、再試行ボタン付きのエラー表示を出せます。

```tsx
<Spreadsheet
  onError={(error) => reportMountError(error)}
  errorFallback={(error) => <MountError error={error} />}
/>
```

## 次に読むページ

- [フックとコンポーザブル](/ja/cell/hooks) — 選択範囲、編集の通知、言語設定を共有するコントロール。
- [言語を切り替える](/ja/cell/language-switching) — ホスト API、任意のセレクター、数式のプロファイル、拒否時の動作。
- [埋め込み](/ja/cell/embedding) — 素の DOM でのマウント、オプション、モーダル内の配置。
- [プラットフォームと Mac UI](/ja/cell/platform) — プラットフォームの選択、Mac のリボン、引数のヘルプ。
- [リボンツールバー](/ja/cell/toolbar) — `SpreadsheetToolbar`、インラインのリボン、ホスト側のフック。
- [ホスト統合](/ja/cell/host-integration) — 保存、ステータス表示、印刷、ホストのプロバイダー。
- [国際化](/ja/cell/i18n) — 実行時のロケールと文字列の上書き。
