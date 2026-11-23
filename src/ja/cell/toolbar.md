---
title: リボンツールバー
description: formulon-cell のリボンをスプレッドシートのホスト内または別の要素にマウントし、タブ、フック、コマンドをホストアプリケーションへ接続します。
---

# リボンツールバー

`mount()` に `toolbar: ribbon()` を渡すと、同じ呼び出しで数式バーの上にリボンがマウントされます。

```ts
import '@libraz/formulon-cell/styles.css'
import { mount } from '@libraz/formulon-cell'
import { ribbon, type RibbonTab } from '@libraz/formulon-cell/toolbar'

const instance = await mount(host, {
  ui: { profile: 'full' },
  toolbar: ribbon({
    activeTab: (localStorage.getItem('ribbon-tab') as RibbonTab | null) ?? 'home',
  }),
})

instance.toolbar?.on('change', ({ activeTab }) => localStorage.setItem('ribbon-tab', activeTab))
instance.toolbar?.update({ activeTab: 'data' })
```

`@libraz/formulon-cell/toolbar` の `ribbon(options?)` は [リボンのオプション](#ribbon-options) を受け取り、`ribbon()` は既定値を使います。マウントしたリボンは `instance.toolbar`（`InstanceRibbon`）から操作でき、リボンがない場合は `null` です。`toolbar` を指定しないマウントには、`ui` のプロファイルにかかわらずリボンがありません。詳しくは [オプション](/ja/cell/options#ui-profile-and-feature-switches) を参照してください。

formulon-cell のほかの部分と同じく、リボンもベータ版です。タブ構成はデスクトップの表計算ソフトにならっていますが、個々のコマンド、ドロップダウン、キーボード操作が一致する保証はありません。完成したエンドユーザー向けのツールバーではなく、アプリケーションに組み込んで評価するための部品として扱ってください。

## インラインのリボンと独立したリボン

| | インライン: `toolbar` オプション | 独立: `mountToolbar()` |
| --- | --- | --- |
| 配置 | スプレッドシートのホストの最初の子要素として、数式バーの上に置かれます。 | タイトルバーやアプリケーションのヘッダーなど、ホストが管理する任意の要素。 |
| ハンドル | `instance.toolbar`（`InstanceRibbon`）。 | 返された Promise が解決する `Toolbar`。`dispose()` を持つ `InstanceRibbon` です。 |
| 実行時の変更 | アクティブタブ、表示モード、数式バーの切り替え、バックステージは `toolbar.update(patch)` で変えます。別のオプションでマウントし直すには `instance.update({ toolbar: ribbon(next) })`、外すには `{ toolbar: null }` を使います。 | 同じ状態は `toolbar.update(patch)` で変えます。別のオプションにするには破棄してマウントし直します。 |
| テーマ | スプレッドシートのテーマに追従します。 | 操作対象のインスタンスのテーマに追従します。 |
| アクセント色 | グリッドの `--fc-accent` に追従します。 | ツールバーの既定値を使います。ラッパーに `--fc-tb-*` を設定します。 |
| 破棄 | `instance.dispose()` で解放されます。 | インスタンスを破棄する前に `toolbar.dispose()` を呼びます。 |

レイアウトの別の場所にリボンを置く場合は、独立した形式を使います。

```ts
import { mount } from '@libraz/formulon-cell'
import { mountToolbar } from '@libraz/formulon-cell/toolbar'

const instance = await mount(sheetHost, { ui: { profile: 'full' } })
const toolbar = await mountToolbar(toolbarHost, instance, {
  hooks: { review: { spelling: () => openSpellChecker() } },
})

function close() {
  toolbar.dispose()
  instance.dispose()
}
```

`mountToolbar(host, instance, options)` は、マウントした `Toolbar` で解決されます。オプションは [リボンのオプション](#ribbon-options) と `signal` です。中止されたシグナルはその理由でリジェクトし、呼び出し時点ですでに中止されていれば `host` には触れません。`Toolbar` は `Symbol.dispose` も実装し、`disposed` フラグを持ちます。別に置いたリボンは、破棄されるまでスプレッドシートの `F6` の巡回の最初の領域になります。[ビューポートとキーボードナビゲーション](/ja/cell/options#viewport) を参照してください。

リボンの外枠は flex アイテムです。フレームワークのコンポーネントは `display: contents` のラッパーを描画し、リボンが親の flex カラムに参加するようにしています。素の DOM で使う `toolbarHost` も同じように扱うか、それ自体を flex カラムにしてください。

## React と Vue のコンポーネント

`SpreadsheetToolbar` は `@libraz/formulon-cell-react` と `@libraz/formulon-cell-vue` のルートからエクスポートされています。どちらも `mountToolbar()` をラップし、`onReady` または `ready` イベントで受け取ったインスタンスを使います。

::: code-group

```ts [Vanilla]
import { mount } from '@libraz/formulon-cell'
import { mountToolbar } from '@libraz/formulon-cell/toolbar'

const instance = await mount(sheetHost, { ui: { profile: 'full' } })
const toolbar = await mountToolbar(toolbarHost, instance, {
  activeTab: 'home',
  hooks: { review: { spelling: () => openSpellChecker() } },
})
toolbar.on('change', ({ activeTab }) => saveActiveTab(activeTab))
```

```tsx [React]
import { useState } from 'react'
import type { SpreadsheetInstance } from '@libraz/formulon-cell'
import type { RibbonHooks, RibbonTab } from '@libraz/formulon-cell/toolbar'
import { Spreadsheet, SpreadsheetToolbar } from '@libraz/formulon-cell-react'

const ui = { profile: 'full' } as const
const hooks: RibbonHooks = { review: { spelling: () => openSpellChecker() } }

export function Editor() {
  const [spreadsheet, setSpreadsheet] = useState<SpreadsheetInstance | null>(null)
  const [tab, setTab] = useState<RibbonTab>('home')

  return (
    <div className="editor">
      <SpreadsheetToolbar
        spreadsheet={spreadsheet}
        activeTab={tab}
        onTabChange={setTab}
        hooks={hooks}
      />
      <Spreadsheet ui={ui} onReady={setSpreadsheet} />
    </div>
  )
}
```

```vue [Vue]
<script setup lang="ts">
import { ref, shallowRef } from 'vue'
import type { SpreadsheetInstance } from '@libraz/formulon-cell'
import type { RibbonHooks, RibbonTab } from '@libraz/formulon-cell/toolbar'
import { Spreadsheet, SpreadsheetToolbar } from '@libraz/formulon-cell-vue'

const ui = { profile: 'full' } as const
const hooks: RibbonHooks = { review: { spelling: () => openSpellChecker() } }
const spreadsheet = shallowRef<SpreadsheetInstance | null>(null)
const tab = ref<RibbonTab>('home')
</script>

<template>
  <div class="editor">
    <SpreadsheetToolbar :spreadsheet="spreadsheet" v-model:activeTab="tab" :hooks="hooks" />
    <Spreadsheet :ui="ui" @ready="spreadsheet = $event" />
  </div>
</template>
```

:::

`spreadsheet` は必須で、スプレッドシートの準備ができるまでは `null` でかまいません。`null` の間は何もマウントされません。ほかのプロパティは省略できます。

| プロパティ | 用途 |
| --- | --- |
| `activeTab` | 選択中のタブ。React は `onTabChange` に従って制御し、マウント時のタブを決める `defaultActiveTab` も受け付けます。Vue は `v-model:activeTab` で結び付けます。 |
| `hooks` | リボン単独では実行できないコマンドに使う `RibbonHooks`。[ホスト側のフック](#host-callbacks) を参照してください。 |
| `ribbonTabs` | タブ構成。[タブと表示モード](#tabs-and-display) を参照してください。 |
| `onReady` / `ready` | マウントした `Toolbar` を受け取ります。破棄後は `null` を受け取ります。 |
| `onError` / `error` | ツールバーのマウントの失敗を受け取ります。 |

コンポーネントは、`spreadsheet` が変わったとき、`ribbonTabs` の内容が変わったとき、フックが追加・削除されたときにリボンをマウントし直します。既存のフックの関数が別のものに変わった場合はその場で反映されるため、インラインで書いたフック関数で再マウントは起きません。`activeTab` の変更は、再マウントせずに `update()` で反映されます。

## リボンのオプション {#ribbon-options}

すべてのフィールドは省略できるため、`ribbon()` と `mountToolbar(host, instance)` は既定値を使います。リボンのラベルはインスタンスの UI 言語に、プラットフォームはインスタンスの `ui.platform` に従います。

| フィールド | 既定値 | 意味 |
| --- | --- | --- |
| `hooks` | なし | ホストのコードを呼ぶコマンド用の `RibbonHooks`。[ホスト側のフック](#host-callbacks) を参照してください。 |
| `ribbonTabs` | プラットフォームの標準タブ | 表示するタブ構成。[タブと表示モード](#tabs-and-display) を参照してください。 |
| `activeTab` | `'home'` | 最初に選択する `RibbonTab`。タブ構成にないタブを指定すると最初のタブになります。 |
| `displayMode` | `'full'` | `full`、`singleLine`、`tabsOnly`、`autoHide` のいずれか。 |
| `formulaBarVisible` | `true` | 表示タブの数式バーの切り替えの初期状態。 |

## リボンのハンドル {#toolbarinstance}

`instance.toolbar` と `mountToolbar()` が返す `Toolbar` には、共通して次のメンバーがあります。

| メンバー | 用途 |
| --- | --- |
| `activeTab`、`displayMode`、`formulaBarVisible`、`backstageOpen` | リボンの現在の状態。 |
| `update(patch)` | `activeTab`、`displayMode`、`formulaBarVisible`、`backstageOpen` のいずれかを適用します。表示されていないタブは無視されます。 |
| `execute(commandId)` | クリックと同じ経路で、リボンのコマンドやドロップダウンメニューの項目を現在の選択範囲に対して実行します。操作ポリシーが拒否すると `policy-denied` を送出します。 |
| `focusActiveTab()` | `F6` でリボンに移ったときと同じく、アクティブなタブのボタンにフォーカスを移します。フォーカスが移ったかどうかを返します。 |
| `on('change', listener)` | アクティブタブ、表示モード、数式バーの切り替え、バックステージが変わった後の状態を受け取ります。 |

`Toolbar` には、さらに `dispose()`、`disposed`、`Symbol.dispose` があります。リボンをマウントしていなくても、`instance.commands.execute(id)` でリボンのボタンのコマンドを実行できます。受け取るのは `CommandId` で、リボンのモデルから生成されるボタン単位のコマンドの集合です。`mac.data.goalSeek` や `mac.data.dataTable` のようなドロップダウンメニューの項目は `CommandId` ではなく、ツールバーの `execute()` で実行します。

ファイルタブを選ぶとアクティブタブが切り替わり、`on('change')` で `activeTab: 'file'` が通知されます。ホストはそれを受けて、独自のファイルメニューやバックステージを描画します。`backstageOpen` が設定されている間に `Escape` を押すと、バックステージが閉じ、ファイルタブにフォーカスが移ります。

リボンのそのほかのキーボードとマウスの動作です。

- ユーザーは、アクティブなタブのダブルクリックや `Ctrl+F1` でも表示モードを変えられます。
- 方向キー、`Home`、`End` でタブ間を移動します。
- フォーカスのある分割ボタンで `Alt+Down` を押すと、矢印をクリックしたときと同じくメニューが開き、表示されている最初の項目にフォーカスが移ります。無効なボタンでは何も起きません。
- リボンのドロップダウンは、表示形式のボックスも含め、フォーカスを受けるとキーボードのフォーカスリングを表示します。

フォントサイズや表示形式のように現在の値を表示するドロップダウンは、その値を含む名前（たとえば「Font Size: 11」）が付き、アクセシブルネームに表示テキストが含まれます。ラベルがすでにコロンで終わる場合は、スペースを挟んで値が続きます（「Width: Automatic」）。

## タブと表示モード {#tabs-and-display}

`RibbonTab` は `file`、`home`、`insert`、`draw`、`pageLayout`、`formulas`、`data`、`review`、`view`、`help`、`automate`、`acrobat` と、コンテキストタブの `chartDesign`、`chartFormat`、`shapeFormat`、`pictureFormat`、`tableDesign`、`pivotAnalyze`、`pivotDesign`、`sparklineDesign` のいずれかです。`@libraz/formulon-cell/toolbar` は次のタブ構成をエクスポートしています。

| 定数 | タブ |
| --- | --- |
| `EXCEL365_STANDARD_RIBBON_TABS` | ファイル、ホーム、挿入、ページレイアウト、数式、データ、校閲、表示、ヘルプ。 |
| `OPTIONAL_RIBBON_TABS` | 描画、自動化、Acrobat。 |
| `RIBBON_TABS` | 標準のタブに続けて任意のタブ。 |
| `EXCEL365_MAC_RIBBON_TABS` | ホーム、挿入、描画、ページレイアウト、数式、データ、校閲、表示、自動化。 |
| `CHART_CONTEXTUAL_RIBBON_TABS` | グラフのデザイン、書式。 |
| `PICTURE_CONTEXTUAL_RIBBON_TABS` | 図の形式。 |
| `CONTEXTUAL_RIBBON_TABS` | すべてのコンテキストタブ。 |

`ribbonTabs` を省略すると、既定のプラットフォームでは `EXCEL365_STANDARD_RIBBON_TABS`、Mac のプラットフォームでは `EXCEL365_MAC_RIBBON_TABS` を表示します。React と Vue のコンポーネントも同じ既定値です。

- 描画、自動化、Acrobat のタブを出すには `RIBBON_TABS` または `[...EXCEL365_STANDARD_RIBBON_TABS, ...OPTIONAL_RIBBON_TABS]` を明示し、必要な処理をホストで接続した場合にだけ追加してください。
- `ribbonTabs` を明示すると Mac のタブ構成も置き換わります。
- タブは配列の順に表示され、キーボード操作では非表示または無効のタブを飛ばします。

`buildRibbonModel(lang, { tabs, profile, contextualTabs, strings })` は、リボンが描画するのと同じモデルを返します。タブは `id` と `label`、グループは `title`、コマンドは `id`、`label`、`title` と省略可能な `disabledReason` を持ちます。

- `profile` は `RibbonProfile` で、`default` か `excel365Mac` です。
- `contextualTabs` には `CHART_CONTEXTUAL_RIBBON_TABS` などのコンテキストタブの一覧を渡し（[コンテキストタブ](#contextual-tabs) を参照）、モデルの末尾に追加します。
- `strings` は、その言語に同梱された辞書のラベルを、カスタマイズした辞書などに置き換えます。レイアウトとフォントの一覧は、引き続き `lang` で決まります。

ホスト側のコマンドパレットを作る場合や、`execute()` に渡すコマンド ID を調べる場合に使います。

```ts
import { buildRibbonModel, type RibbonProfile } from '@libraz/formulon-cell/toolbar'

const profile: RibbonProfile = 'excel365Mac'
const commands = buildRibbonModel('en', { profile }).flatMap((tab) =>
  tab.groups.flatMap((group) => group.commands.map((command) => command.id)),
)
```

同じエントリーの `buildRibbonSearchIndex()` と `queryRibbonSearchIndex()` はリボンのコマンド検索を作り、`createExcelRibbonSvg()` はリボンのアイコンを描画します。ホストのタイトルバー、クイックアクセスツールバー、バックステージの見た目をリボンにそろえられます。

### コンテキストタブ {#contextual-tabs}

オブジェクトを選択している間、またはアクティブセルがオブジェクトの中にある間、リボンは通常のタブの後ろにタブを追加します。両方のプラットフォームで、`ribbonTabs` の指定にかかわらず表示されます。

| 選択対象 | タブ | コマンド |
| --- | --- | --- |
| グラフ | グラフのデザイン、書式 | グラフのデザイン: グラフ要素を追加、色の変更、行/列の切り替え、データの選択、グラフの種類の変更。書式: 選択対象の書式設定と配置。 |
| 図形 | 図形の書式 | 図形の変更、図形の塗りつぶし、図形の枠線（色、太さ、実線/点線）、回転を含む配置。 |
| 画像 | 図の形式 | 回転を含む配置。 |
| テーブル内のセル | テーブルデザイン | テーブル名、スタイルのオプション（見出し行、集計行、縞模様（行）、最初の列、最後の列、縞模様（列））、テーブルスタイル、ツール（ピボットテーブルで集計、重複の削除、範囲に変換、スライサーの挿入）。 |
| ピボットテーブル内のセル | ピボットテーブル分析、デザイン | スライサーの挿入を含むピボットテーブルのコマンド。[ピボットテーブルのタブ](#pivottable-tabs) を参照してください。ピボットテーブルの使用を許可していない保護されたシートでは表示されません。 |
| スパークラインのあるセル | スパークライン | データの編集、折れ線、縦棒、勝敗、表示のチェックボックス、スタイル、スパークラインの色とマーカーの色、軸、グループ化、グループ解除、クリア。 |

#### ピボットテーブルのタブ {#pivottable-tabs}

- [ピボットテーブル分析] › [表示] には [+/- ボタン] と [フィールドのヘッダー]（`pivotButtons`、`pivotHeaders`）があり、レポートがそれを表示している間は押された状態です。どちらも、ピボットテーブルのオプションのダイアログで編集するのと同じレポートの設定を切り替え、1 回の元に戻す操作になります。
- [+/- ボタン] がオフのときは、行ラベルに折りたたみボタンを描かず、ラベルはボタンの幅だけ左に寄ります。
- [フィールドのヘッダー] がオフのときは、行ラベルの見出しのセルが空白になり、ドロップダウンもありません。
- [ピボットテーブル分析] › [アクティブなフィールド] には [フィールドの展開] と [フィールドの折りたたみ]（`pivotExpandField`、`pivotCollapseField`）があり、行ラベルで実行すると、どちらも 1 回の元に戻す操作になります。[フィールドの展開] はラベルのフィールドの全アイテムを展開し、[フィールドの折りたたみ] はそれらを折りたたみます。ラベルが最も内側のフィールドにあるときは、1 つ外側のフィールドのアイテムを折りたたみます。
- [フィールドの展開] は最も内側の行フィールドで、[フィールドの折りたたみ] はレポートの行フィールドが 1 つだけのときに使用できません。値、見出し、総計のセルでは、どちらも使用できません。
- [ピボットテーブル分析] の [グループの選択]（`pivotGroupSelection`）は、日付または数値のフィールドの行または列のアイテムのラベルで [グループ化] のダイアログを開き、テキストのアイテムでは使用できません。

#### 配置と回転 {#arrange-and-rotate}

配置はグラフ、図形、画像のタブで共通のグループで、前面へ移動、背面へ移動、オブジェクトの選択と表示が選択中のオブジェクトに作用します。

- 図形と画像のタブでは回転もあり、右へ 90 度回転、左へ 90 度回転、上下反転、左右反転がそれぞれ 1 回の元に戻す操作になります。
- 反転は枠の中でオブジェクトを鏡映し、テキストは反転させません。回転角は Excel と同じく (360 − r) mod 360 で保存され、反転は保存、コピー、元に戻す操作でも保たれます。
- オブジェクトを挿入または貼り付けるとそのオブジェクトが選択され、最初のタブが開きます。選択を解除すると、それまでアクティブだったタブに戻ります。
- 色のメニューにはワークブックのテーマの色が表示されます。
- 選択中のグラフの設定は `instance.dialogs.open('chartSettings', { tab })` で開けます。`tab` は `'elements'`（既定）、`'styles'`、`'filters'` のいずれかで、グラフが選択されていなければ何もしません。

#### テーブルスタイル {#table-style}

［テーブルとして書式設定］、［挿入］>［テーブル］、`Ctrl+T` で作るテーブルには、ワークブックの既定のテーブルスタイルが付き、既定がなければ［テーブル スタイル (中間) 2］が付きます。`insert.createTable` フックは引数を取りません。

#### 校閲のメモとコメント {#review-notes}

［校閲］>［メモ］は、［メモを挿入］、［前のメモ］、［次のメモ］、［メモの表示/非表示］、［すべてのメモを表示］、［コメントに変換］のメニューです。

- メモのあるセルでは［メモを挿入］が［メモを編集］に変わり、ポリシーやロックされたセルでそのメモを変更できない場合は非表示になります。
- 2 つの表示項目は、オンの間は押された状態で表示されます。
- ［コメントに変換］（`notesReview`）は確認を求めたうえで、ワークブックのすべてのメモをスレッド形式のコメントに変換し、元に戻す操作は 1 回で済みます。いずれかのシートにメモがあるときに使え、ポリシーやロックされたセルで保護されたメモはメモのまま残ります。
- ［校閲］>［コメント］>［コメントの表示］（`showCommentsReview`）は、アクティブなシートのスレッドをレポートに一覧表示します。`review.showComments` フックで置き換えられます。

## ホスト側のフック {#host-callbacks}

リボンのコマンドの一部は、ホストや機能のコードを呼び出します。校閲のスペルチェック、翻訳、アクセシビリティチェック、描画タブのペンと消しゴム、自動化のスクリプトとアドインの項目などです。`hooks` は、これらのコマンドに使うホストの処理を領域ごとにまとめて渡します。

| グループ | ハンドラー |
| --- | --- |
| `clipboard` | `copy`、`cut`、`paste` |
| `sortFilter` | `sort(dir)`、`customSort`、`openFilter`、`removeDuplicates`、`splitTextToColumns(sep)`、`splitTextToColumnsCustom` |
| `insert` | `createTable`、`createTableDialog`、`createChart`、`createRecommendedChart`、`insertPicture('online')`、`insertShape(shape)`、`insertScreenshot`、`insertSymbol(symbol)`、`refreshPivot` |
| `page` | `pageBreak`、`sheetBackground('set')`、`pdf('create')`、`inspect`、`outline(action)` |
| `drawing` | `setInkMode('pen' \| 'erase')`。既定のプラットフォームの描画タブ用です。 |
| `review` | `spelling`、`translate`、`accessibility`、`deleteComment`、`selectComment(direction, mode?)`、`showComments` |
| `protection` | `runSheet`、`runWorkbook(protect)`、`allowEditRanges` |
| `automation` | `runScript`、`recordActions`、`allScripts`、`addInManager` |
| `formula` | `autoSum(fn)`、`errorChecking` |
| `sheetView` | `save`、`create`、`keep`、`exit`、`options`、`deleteActive`、`zoomDialog` |

指定したハンドラーはそのコマンドの組み込みの動作を置き換え、指定しなかったハンドラーは組み込みの動作のままです。フックがない場合、スペルチェックは組み込みのスペルチェックダイアログを、アクセシビリティチェックはアクセシビリティウィンドウを開き、翻訳は選択したセルのレポートを表示します。同じ `hooks` を `ribbon()`、`mountToolbar()`、`SpreadsheetToolbar` の `hooks` プロパティに渡せます。

マウントしたリボンは有効なポリシーが拒否するコマンドを無効にし、操作の種類に分類されていないコマンドもポリシーの下では無効のままです。詳しくは [オプション](/ja/cell/options#interaction-policy) を参照してください。

## プラットフォームによる違い {#platform-differences}

Mac のプラットフォームでは `EXCEL365_MAC_RIBBON_TABS` を使います。ファイルタブとヘルプタブがなく、描画と自動化のタブがあります。

- ホームタブはデスクトップの Mac 版と同じ配置で、切り取り、コピー、書式のコピー/貼り付けはアイコンとテキストの行、挿入、削除、書式は大きなタイルです。どちらのホームタブも、フォントグループに「ふりがなの設定」があります。
- Mac のコマンド ID は `mac.` で始まります。たとえば `mac.data.whatIf`、`mac.insert.sparkline`、`mac.review.stats`、`mac.formulas.insertFunction` です。その多くは既定のプラットフォームの対応するコマンドを内部で使います。
- `execute()` はリボンのコマンド ID を文字列で受け取り、`instance.commands.execute()` は `CommandId` を受け取ります。`CommandId` には Mac のリボンのボタンに対応する `mac.` の ID が含まれます。

```ts
instance.commands.execute('mac.data.whatIf')
```

Mac の描画タブは、インクをマウント中のセッションに保持します。`drawing` フックが対象とするのは、既定のプラットフォームの描画タブです。ホストが `drawing.setInkMode` を渡さない間、そのペンと消しゴムは淡色表示のままです。Mac のダイアログ、そのコマンド ID と上限は [プラットフォームと Mac UI](/ja/cell/platform#mac-ribbon-dialogs) にまとめています。

## スタイル {#styling}

`@libraz/formulon-cell/styles.css` はグリッドやテーマと一緒にリボンのスタイルシートも読み込むため、ほとんどのアプリケーションでは追加の読み込みは不要です。`@libraz/formulon-cell/styles/toolbar.css` はリボンのスタイルシートだけを含みます。

リボンは専用の `--fc-tb-*` トークンを使います。インラインのリボンを含め、`.fc-host` の中では `--fc-tb-accent` と `--fc-tb-accent-strong` がグリッドの `--fc-accent` と `--fc-accent-strong` に追従します。ブランドカラーを 1 か所で上書きすれば両方に反映されます。アクセント色で塗られた面の文字とアイコンの色 `--fc-tb-on-accent` も、同じように `--fc-accent-fg` に追従します。独立したツールバーはツールバーの既定値を使うため、ラッパーにトークンを設定します。

```css
.app-toolbar {
  --fc-tb-accent: #0f766e;
  --fc-tb-accent-strong: #115e59;
  --fc-tb-ribbon-bg: #ffffff;
  --fc-tb-ribbon-hover: #f0fdfa;
}
```

`ink` と `contrast` のテーマは、`data-fc-theme` を通じて独自の `--fc-tb-*` の値を設定します。グリッドのトークンは [テーマ](/ja/cell/theming) で説明しています。

## 関連ページ

- [オプション](/ja/cell/options) — リボンが表示される条件と、ポリシーによる制限。
- [プラットフォームと Mac UI](/ja/cell/platform) — Mac のリボン、そのダイアログと上限。
- [React / Vue アダプター](/ja/cell/frameworks) — `Spreadsheet` コンポーネントのプロパティ。
- [埋め込み](/ja/cell/embedding) — リボンを使わないホスト側のコントロール。
- [テーマ](/ja/cell/theming) — テーマとグリッドのトークン。
