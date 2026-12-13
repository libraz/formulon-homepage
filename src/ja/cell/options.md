---
outline: [2, 3]
title: formulon-cell のオプション
description: 表示 UI、編集セル、ナビゲーション範囲、メニュー、オーバーレイの配置を設定します。
---

# オプション

`mount(host, options)` は `SpreadsheetOptions` オブジェクトを受け取ります。各キーは互いに独立していて、UI プロファイル、操作権限、表示範囲、コンテキストメニュー、浮動 UI、言語、ホスト側のサービスをそれぞれ個別に設定できます。まずプロファイルを選び、必要な制限やホスト連携だけを追加します。

`seed` と `signal` 以外のキーは、マウント後に `instance.update(patch)` で変更できます。[マウント後に設定を変更する](#runtime-changes)を参照してください。すべてのキーはこのページ末尾の[オプション一覧](#option-reference)にまとめています。

## UI プロファイルと機能スイッチ {#ui-profile-and-feature-switches}

`ui.profile` は UI の初期構成を選びます。

| プロファイル | 初期構成 |
| --- | --- |
| `embedded` | 組み込み機能をすべて無効にし、印刷も無効にします。必要な機能だけを `ui.features` で有効にします。 |
| `minimal` | 数式バー、ステータスバー、クリップボード、キーボードショートカット、ホイールスクロールを使えます。 |
| `standard` | シート見出し、コンテキストメニュー、検索と置換、書式のコピー、クイック分析、グラフ、入力候補を加えます。書式設定などの作成系ダイアログは含みません。 |
| `full` | 下記のオプトイン機能を除くすべての機能です。`ui.profile` を省略した場合もこの構成になります。 |

`ui.platform` は `ui.profile` とは独立して解決されます。既定の UI には `default`、Mac の UI を明示的に選ぶ場合は `mac`、ブラウザーから判定する場合は `auto` を使います。iPad と iPhone のユーザーエージェント、およびタッチ対応の `MacIntel` は `default` に解決されます。

プラットフォームはグリッドの画面スケールと、マウントが作成するワークブックの既定値も決めます。Mac リボン、シートのジオメトリ、制限は [プラットフォームと Mac UI](/ja/cell/platform) を参照してください。

```ts
import { mount } from '@libraz/formulon-cell'

const instance = await mount(host, {
  workbook,
  theme: 'ink',
  ui: {
    profile: 'standard',
    features: {
      sheetTabs: true,
      statusBar: false,
      comments: false,
      charts: false
    }
  }
})
```

`ui.features` は組み込み機能ごとのオン・オフのスイッチで、名前は機能 ID と同じです。指定したスイッチはプロファイルより優先され、省略したスイッチはプロファイルの値のままです。3 つの機能には分かりやすい別名があり、2 つのスイッチは機能ではなく周辺 UI を制御します。

| スイッチ | 効果 |
| --- | --- |
| `formulaBar`、`viewToolbar`、`sheetTabs`、`statusBar`、`localeSwitcher`、`workbookObjects`、`contextMenu`、`findReplace`、`formatDialog`、`formatPainter`、`borderDraw`、`conditional`、`iterative`、`namedRanges`、`hyperlink`、`commentDialog`、`fxDialog`、`pasteSpecial`、`quickAnalysis`、`charts`、`illustrations`、`pivotTableDialog`、`validation`、`autocomplete`、`hoverComment`、`clipboard`、`wheel`、`shortcuts`、`watchWindow`、`errorIndicators`、`gotoSpecial`、`pageSetup`、`slicer` | その ID の機能を有効または無効にします。 |
| `conditionalFormatting` | `conditional` と同じです。 |
| `comments` | `commentDialog` と同じです。 |
| `pivotTable` | `pivotTableDialog` と同じです。 |
| `print` | `instance.print()` を使えるようにします。`embedded` 以外では既定で有効です。`print: false` にすると、`pageSetup` を指定していない限りページ設定も無効になります。 |

指定していない機能は有効です。ただし `watchWindow`、`slicer`、`viewToolbar`、`localeSwitcher` の 4 つはオプトイン機能で、どのプロファイルでも無効から始まります。

`localeSwitcher` は数式バーの下に組み込みの言語セレクターを追加します。多くのホストは独自の言語メニューを持つため、オプトインにしています。詳しくは [言語を切り替える](/ja/cell/language-switching) を参照してください。

`validation` はセルの入力補助とリストのドロップダウンを制御します。データの入力規則ダイアログはセルの書式設定ダイアログの 1 ページなので、`formatDialog` が必要です。

`@libraz/formulon-cell/extensions` の `resolveSpreadsheetUiOptions(ui)` は、`ui` の値がどう解決されるか（プロファイル、プラットフォーム、`theme` オプションがないときに使うテーマ、`print` スイッチ、すべての機能フラグ）を返します。ホストの設定パネルで現在の状態を表示するときに使えます。

同じエントリーの `isFeatureDefaultOff(id)` は、スイッチがないときに無効になる機能かどうかを返します。

テーマは `theme` オプションで指定します（既定は `paper`、組み込みテーマは `paper`、`ink`、`contrast`）。詳しくは [テーマ](/ja/cell/theming) を参照してください。

::: info リボンが表示される条件
`toolbar` に `@libraz/formulon-cell/toolbar` の `ribbon()` を指定したときだけです。`toolbar` を指定しないマウントには、プロファイルにかかわらずリボンがありません。後から追加するには `update({ toolbar: ribbon() })`、外すには `update({ toolbar: null })` を使います。詳しくは [リボンツールバー](/ja/cell/toolbar) を参照してください。
:::

`update({ ui })` は現在のワークブックを保ったまま、プロファイルとプラットフォームを解決し直します。`ui` は全体が置き換わるため、UI 設定はすべて渡してください。省略した項目は既定値に戻ります。プラットフォームを変えると、開いている Mac の数式パレットを閉じて中断中の下書きを破棄し、行の高さと列幅を読み直し、元に戻す履歴を消去します。

<CellEmbedDemo scenario="profiles" />

## 拡張 {#extensions}

`extensions` には拡張オブジェクトを渡します。`@libraz/formulon-cell/extensions` の `findReplace()` などのファクトリーが返すオブジェクトも渡せます。ホストが置き換え用の UI や追加の UI を用意する場合に使います。

```ts
import { mount } from '@libraz/formulon-cell'
import { findReplace } from '@libraz/formulon-cell/extensions'

const instance = await mount(host, {
  workbook,
  ui: { profile: 'minimal', features: { findReplace: false } },
  extensions: [findReplace()]
})
```

`ui.features` は組み込み機能の有効化と無効化、`extensions` は拡張オブジェクトのマウントを担当します。2 つを別の設定として扱います。ファクトリーの一覧と置き換えの手順は [拡張](/ja/cell/extensions) を参照してください。

## 操作ポリシー {#interaction-policy}

`policy` は、グリッド、キーボード、クリップボード、フィルハンドル、コンテキストメニュー、リボン、インスタンス API から利用者が実行できる操作を制御します。表示 UI のプロファイルとは独立しています。元に戻す・やり直しの操作も、その時点のポリシーで再確認されます。`null` を渡すか `policy` を省略すると、制限はありません。

選択とコピーができるビューアーには `viewerPolicy()` を使います。変更を伴う操作はすべて拒否し、印刷とエクスポートはホストが明示的に許可するまで拒否します。次の例ではエクスポートを許可しています。

```ts
import { viewerPolicy } from '@libraz/formulon-cell'

const policy = {
  ...viewerPolicy(),
  operations: {
    export: true
  }
}
```

入力セルを宣言するフォームには `fixedFormPolicy()` を使います。範囲は A1 形式の文字列で、`'B2:B11'` はすべてのシートに、`'Input!B2:B11'` は 1 つのシートに適用されます。範囲オブジェクト `{ sheet, r0, c0, r1, c1 }`（0 始まりで両端を含む）も使えます。

```ts
import { fixedFormPolicy } from '@libraz/formulon-cell'

const policy = fixedFormPolicy(['B4:C13'])
```

ポリシーヘルパーには範囲の配列、判定関数、`{ ranges }` / `{ predicate }` を渡せます。判定関数には `{ addr, operation, origin }` が渡されます。`addr` は 0 始まりの `{ sheet, row, col }` で、`origin` は `InteractionOrigin`（`editor`、`formulaBar`、`keyboard`、`clipboard`、`fillHandle`、`contextMenu`、`ribbon`、`instanceApi`、`undo`、`redo`）です。

```ts
const policy = fixedFormPolicy(({ addr, operation }) =>
  addr.sheet === 0 &&
  addr.col === 2 &&
  addr.row >= 3 &&
  addr.row <= 12 &&
  operation === 'valueEdit'
)
```

`fixedFormPolicy()` は、宣言したセルへの値の入力、クリア、貼り付け、フィルと、選択・コピーを許可します。独自ポリシーは `InteractionPolicy` 型のオブジェクトです。ポリシーを指定すると、許可していない操作はすべて拒否されます。

| フィールド | 意味 |
| --- | --- |
| `operations` | 操作ごとの `true` / `false`。 |
| `defaultOperation` | `operations` に書いていない操作の扱い。`'deny'`（既定）または `'allow'`。 |
| `readOnly` | `operations` の指定にかかわらず、変更を伴う操作をすべて拒否します。 |
| `editable` | 変更できるセル。範囲の配列、判定関数、`{ ranges }` / `{ predicate }` のいずれか。省略するとすべてのセルが対象です。 |
| `selection`、`copy` | セルの選択とコピーを許可するかどうか。 |
| `restrict` | 最後に実行される同期の確認関数。要求を拒否できますが、ポリシーが拒否した操作を許可することはできません。 |

27 の操作名は `valueEdit`、`formulaEdit`、`clear`、`paste`、`fill`、`format`、`insertRows`、`deleteRows`、`insertColumns`、`deleteColumns`、`resizeRows`、`resizeColumns`、`sort`、`merge`、`filter`、`table`、`pivot`、`comment`、`hyperlink`、`validation`、`namedRange`、`sheet`、`object`、`protection`、`pageSetup`、`print`、`export` です。切り取り、ドラッグによる移動、コピーしたセルの挿入は、それぞれが行う貼り付けと挿入として判定されます。

セルのまとめた書き込みは全部か無しかで、最初に拒否されたセルで貼り付け、フィル、`applyChanges()` の呼び出し全体が拒否され、何も書き込まれません。認可するには大きすぎる範囲や結合セルを含む書き込みや操作は、コード `'effectTooLarge'` で拒否されます。

ビューを編集可能から読み取り専用へ切り替える場合は `instance.update({ policy })` を使います。

`instance.commands.can()` は、ある操作がいま許可されるかを返します。次のいずれかを渡せます。

- コマンド ID
- `{ kind: 'select' }`
- `{ kind: 'copy' }`
- `{ kind: 'edit', operation, sheet?, at }`。同じセルに対する `applyChanges()` と同じ基準で判定されます。

拒否には `PermissionCode` が付き、これは `BatchRejection` の `code` でもあります。

| コード | 拒否される理由 |
| --- | --- |
| `readOnly` | ポリシーが `readOnly` で、操作が変更を伴う |
| `operationDenied` | ポリシーが操作、選択、コピーを許可していない |
| `cellIneligible` | セルまたは範囲がポリシーの `editable` なセルの外にある |
| `protected` | シートの保護が書き込みを禁止している |
| `outOfBounds` | アドレスがビューポートの制限、シート、ワークブックのいずれかの外にある |
| `effectTooLarge` | 範囲や結合セルが大きすぎて認可できない |
| `invalid` | 貼り付ける内容がないなど、操作が何も行えない、または実行できない |

保護と結合セルも認可の対象です。結合範囲に触れる書き込みは結合全体を確認し、アンカーセルに適用します。複数範囲の書式設定やクリアを含む複合操作は、実行時に加えて元に戻す・やり直し時にも再認可されます。そのため、ポリシーを変更した後の再実行が拒否されることがあります。

保護されたシートでは、セルの書式設定、ふりがなのコマンド、すべての書式コマンドに、選択範囲にかかわらず、書き込みと同じく［セルの書式設定］の許可が必要です。名前の定義、選択範囲から作成、データの入力規則は使えず、名前の管理と新しいコメントは使えます。ホームの［クリア］は選択したセルで判定し、その［ハイパーリンクのクリア］には［ハイパーリンクの挿入］の許可が必要です。入力規則のリストからの選択は、認可された、元に戻せるセル入力です。

::: warning ポリシーは組み込み UI も制限します
ポリシーが有効な間、操作の種類に分類されていないリボンのコマンドは無効のままです。`dialogs.open()` は、ポリシーがそのコマンドを拒否するダイアログに対して `policy-denied` を送出します。制限付きのシートはリボンなしで表示するか、ホスト側のコントロールを用意するのが適しています。`Workbook` と `Sheet` のファサードから書き込むホストのコードには、ポリシーは適用されません。

ドラッグは、ポリシーがその操作を許可しているときだけ始まります。

- 選択範囲の枠線によるセルの移動と右ボタンのフィルドラッグには、どのセルも制限せず `paste`、`formulaEdit`、`format`、`fill` を許可するポリシーが必要です。
- ページレイアウトのルーラー、ヘッダーとフッターの帯、改ページは `pageSetup` に、テーブルのサイズ変更ハンドルは `table` に従います。

セルとシートの保護は、ドロップの時点で判定します。スライサー拡張の追加と削除は、コマンド ID `slicerInsert` と `slicerDelete` でポリシーに問い合わせます。
:::

<CellEmbedDemo scenario="form" />

## ビューポートとキーボードナビゲーション {#viewport}

`viewport` は表示・選択できる範囲を決めます。既定の `{ mode: 'auto' }` はシート全体を表示します。`{ mode: 'fixed', range }` は表示・選択できる矩形を A1 形式の範囲に制限します（シート名付きも可）。ワークブックのデータ自体は削除しません。

```ts
const viewport = {
  mode: 'fixed',
  range: 'Input!A1:G31',
  tabNavigation: 'editable'
} as const
```

どちらのモードでも 3 つのナビゲーションオプションを指定できます。

| `viewport` のキー | 意味 |
| --- | --- |
| `selectable` | カーソルが移動できるセル。A1 形式の範囲の配列、または `{ addr }`（0 始まりの `{ sheet, row, col }`）を受け取る判定関数で、`policy.editable` の判定関数と同じ形です。シート名のない範囲はすべてのシートに適用され、配列は名前を挙げたシートだけを制限します。Tab は固定範囲、固定範囲がなければ配列を囲む外接矩形をたどります。 |
| `tabNavigation` | `normal`（既定）ならグリッドの順に、`editable` なら有効なポリシーで編集できるセルの間を Tab で移動します。固定範囲では、Tab はその範囲の外に出ません。 |
| `tabBoundary` | 最後の停止位置で Tab を、最初の停止位置で Shift+Tab を押したときの動作。`stop` はフォーカスをグリッドに留め、`leave` はブラウザーがその方向へフォーカスをグリッドの外へ移せるようにします。指定しない場合は、キーを押した時点で決まります。通常は `stop` で、グリッドがスプレッドシートの唯一の領域なら `leave` です。`viewport.options` では未指定のまま報告されます。グリッドがキーを処理している間（`shortcuts` 機能）だけ働きます。 |

`auto` モードでは、`tabNavigation` と `tabBoundary` は `selectable` と一緒に指定したときだけ働きます。`update({ viewport: null })` で制限を解除できます。コメントの一覧と、`mac` プラットフォームのコメントウィンドウには、ユーザーが移動できるセルのコメントだけが表示されます。

```ts
const viewport = {
  mode: 'auto',
  selectable: ['B2:B11', 'Input!D2:D5'],
  tabBoundary: 'leave'
} as const
```

### キーボードでの移動 {#keyboard-movement}

方向キー、Tab、Enter 後の移動、選択範囲内の移動は、非表示の行と列を飛ばし、結合セルを 1 つとして移動します。`mac` [プラットフォーム](/ja/cell/platform)では、Tab で行方向に移動し、Return で Tab を押し始めた列に戻ります。

グリッドの外のコントロールで押したキーは、そのコントロールが受け取ります。対象はシート見出し、ステータスバー、数式バーのボタン、リボン、グリッドの横に表示した作業ウィンドウです。そこで Tab や方向キーを押してもアクティブセルは動かず、Enter はフォーカスのあるボタンに届き、`Delete` や文字の入力でアクティブセルは変わりません。

数式バーでは次のように動作します。

- Tab を押すと、編集中の内容を確定し、グリッドで Tab を押したときと同じく次のセルへ進んで、フォーカスはグリッドに移ります。`Shift+Tab` では前のセルへ戻ります。
- 編集していなければ、Tab でフォーカスがグリッドに移り、アクティブセルから次へ進みます。
- 数式バーが読み取り専用のときは、Tab はブラウザーに任されます。

### F6 で領域を移動する {#f6-region-cycling}

`F6` はスプレッドシートの次の領域へ、`Shift+F6` は前の領域へフォーカスを移し、端まで来ると反対の端へ戻ります。どちらのプラットフォームでも同じです。領域の順は次のとおりです。

1. リボン（アクティブなタブ）
2. 名前ボックス
3. グリッド
4. アクティブなシート見出し
5. ステータスバー
6. 開いているグリッド横のペイン

マウントが隠している領域は飛ばします。`mountToolbar()` でスプレッドシートの外に置いたリボンも同じく最初の領域で、そこで `F6` を押すとスプレッドシートの領域へ進みます。ホストのページのそれ以外の部分（ページ独自のタイトルバーなど）は、巡回の対象になりません。

モーダルダイアログの中で押した `F6` と、`Ctrl`、`Alt`、`Cmd` を押しながらの `F6` は何もしません。グリッドしか表示しないマウントでは、`F6` はページ側に任されます。

ページのほかの部分へ移るには、`F6` でシート見出しかステータスバーへ移ってから `Tab` を押します。ほかの領域が表示されているときの既定である `tabBoundary: 'stop'` では、キーボードの利用者はこの方法でグリッドから出ます。

### 数式編集のキー {#formula-editing-keys}

セルまたは数式バーで数式を編集しているときの動作は次のとおりです。

- オペランドを置ける位置（`=`、演算子、カンマ、開きかっこの直後）で方向キーを押すと、隣のセルへの参照が挿入され、続けて押すと参照が移動または拡張されます。
- セルへの入力はこの参照モードで始まり、F2 で参照モードと文字列の編集を切り替え、Ctrl+方向キーでデータの端へ移動します。
- 編集中の数式の中では Ctrl+Z で元に戻し、Ctrl+Y または Ctrl+Shift+Z でやり直します。これはシートの元に戻す履歴とは別です。Ctrl の代わりに Cmd も使えます。

セルに入力した URL は、確定するとハイパーリンクになります。

### ショートカットと見出しの選択 {#shortcuts-and-header-selection}

- `Ctrl+Y` と `Cmd+Y` は、やり直せる操作があるときはやり直し、ないときは直前の操作を繰り返します。`F4` や `instance.history.repeat()` と同じ動作です。
- `Ctrl+K` でハイパーリンクのダイアログが開くのは、［ハイパーリンクの挿入］コマンドが許可されている場合だけで、リボンのボタンを有効にする判定と同じです。［ハイパーリンクの挿入］の許可がない保護シートや、`hyperlink` を拒否するポリシーの下では何も開きません。
- 行見出しをクリックすると行が選択され、アクティブセルは行の左端の表示されている列に置かれます。列見出しをクリックすると、アクティブセルは列の先頭の表示されている行に置かれます。非表示の行と列は飛ばし、固定したウィンドウ枠も数え、表示位置は動きません。
- Shift を押したクリックと見出しをまたぐドラッグではアクティブセルは変わらず、`Shift+Space` と `Ctrl+Space` は行または列を、アクティブセルを動かさずに選択します。
- 名前ボックスは、行全体、列全体、複数領域の選択ではアクティブセルを表示します。範囲名と完全に一致する選択では、その名前を表示します。

### ポインター操作 {#pointer-gestures}

- 単一で範囲が限られた選択の境界線をドラッグすると、セルが移動します。離れた複数領域、行全体や列全体の選択、選択したオブジェクト、編集中のエディターには、移動できる境界線がありません。ドラッグを開始できるかどうかは[ポリシー](#interaction-policy)が決めます。
- セル、行見出し、列見出しをまたいでドラッグ選択しているとき、ポインターがセル領域の端かその外にあると、ドラッグが選択する軸に沿ってグリッドがスクロールします。ポインターが内側に戻ると止まります。
- 選択の境界線をダブルクリックすると、セルの編集ではなく、その方向のデータの端へ移動します。`Cmd+Arrow` と同じ動作です。この操作は `mac` [プラットフォーム](/ja/cell/platform)でだけ有効です。そこでは境界線を 1 回クリックしても選択は変わらず、角のダブルクリックは何も起こしません。
- 選択範囲の右下にあるフィルハンドルをドラッグすると、フィルの対象範囲がプレビューされ、その横に最後の対象セルに入る値がツールチップで表示されます。`mac` プラットフォームでは対象範囲が緑の帯で描かれます。ハンドルを元の範囲の内側へ戻すと、フィルで削除されるセルに影が付き、ツールチップは出ません。

### 保存された数式の文字列 {#stored-formula-text}

確定した数式は、エンジンが保存した形で読み戻されるため、入力した文字列と違うことがあります。たとえば `1.50` と入力した数値は `1.5` として保存され、名前は Excel の表記になります（[シート名の引用符とシート修飾付きの数式テキスト](/ja/workbook/language#sheet-name-quoting-and-formula-text)）。

- 確定後の数式バーには保存された文字列が表示されます。ホストや API が下書きを確定した場合も同じで、次の編集はその文字列から始まります。
- Mac の Formula Builder は、［完了］ の後は保存された関数呼び出しを編集します。
- 名前の管理は、名前とその数式をエンジンが保存する形で保存します。
- エンジンが入力規則の上限や下限、リストの数式の表記を変えても、その規則はエンジンが判定します。

### ドロップダウン リストから選択 {#pick-from-drop-down-list}

セルのコンテキストメニューの［ドロップダウン リストから選択］と、リストの入力規則がないセルでの `Alt+Down` は、アクティブセルを除いて、アクティブセルの周りの列の連続した範囲にあるテキストを一覧にします。大文字と小文字を区別せずにまとめ、いちばん上の表記を残して並べ替えます。保護されたシートでアクティブセルがロックされているときは、このコマンドは無効です。

### マウント後にビューポートを変更する {#change-the-viewport}

マウント後にレポートの表示範囲やフォームのページを切り替えるには `instance.update({ viewport })` を使います。`instance.viewport` には次のメンバーがあります。

- `scrollTo(ref)` はセルを表示位置までスクロールしてアクティブセルにし、選択中のオブジェクトの選択を解除します。
- `zoomPercent` はアクティブシートのズームを返します。
- `options` は現在の設定を返します。

## コンテキストメニュー {#context-menu}

次の 3 つのモードから選びます。

```ts
import type { ContextMenuOptions } from '@libraz/formulon-cell'

const noMenu: ContextMenuOptions = { mode: 'disabled' }

const builtInMenu: ContextMenuOptions = {
  mode: 'builtIn',
  items: ['copy', 'cut'],
  transform: ({ defaultItems }) => defaultItems
}

const hostMenu: ContextMenuOptions = {
  mode: 'host',
  onOpen: ({ cell, selection, canExecute }) => {
    openApplicationMenu({ cell, selection, canCopy: canExecute('copy').allowed })
  }
}
```

- `builtIn` はパッケージのメニューを使い、項目のスナップショットを絞り込んだり変換したりできます。
- `host` はパッケージとブラウザーのメニューを抑止し、現在のセル、選択範囲、権限の問い合わせ関数（`canExecute`、別名 `permission`）をホストに渡します。
- `disabled` は右クリックメニューを無効にします。

組み込みのメニューは、項目の背後のダイアログが接続されていない間、［セルの書式設定］、［形式を選択して貼り付け］、［ハイパーリンクを挿入］、メモの項目、［名前の定義］を表示しません。たとえば、その機能（`formatDialog`、`pasteSpecial`、`hyperlink`、`commentDialog`、`namedRanges`）をオフにした場合です。この判定はメニューを開くたびに、サブメニューも含めて行います。

`transform` から返す項目は `id` を持ち、必要に応じて `label`、`hint`、`separator`、`children`、`disabled`、`disabledReason`、`checked` を持ちます。ホストのダイアログを開いたりアプリケーションのイベントを発行したりするには `action` コールバックを、有効なポリシーを通してセルへの書き込みを送るには `command` を指定します。`items` オプションには組み込み項目の ID の型が付いているため、エディターで補完されます。独自の ID には接頭辞を付け（例: `host:details`）、組み込みの ID と区別してください。

## オーバーレイの配置 {#overlay-placement}

浮動メニュー、ツールチップ、組み込みダイアログはオーバーレイポータルに配置されます。ホストのモーダルや全画面コンテナが表示範囲の境界を持つ場合は `overlays.root` を指定します。

```ts
const instance = await mount(host, {
  workbook,
  overlays: { root: modalSurface }
})
```

`root` には要素を返す関数も指定できます。

```ts
instance.update({
  overlays: { root: () => document.querySelector<HTMLElement>('.modal-surface')! }
})
```

ルートはマウント先のホストと同じドキュメントにある `HTMLElement` でなければなりません。ネイティブの `<dialog>` と全画面表示の例は [モーダルとダイアログ](/ja/cell/modals) を参照してください。

## マウント後に設定を変更する {#runtime-changes}

`instance.update(patch)` はインスタンスを作り直さずにオプションを変更します。パッチに含めたキーは置き換わり、`null` はキーを既定値に戻し、含めなかったキーは今の値のままです。

```ts
instance.update({ theme: 'ink', locale: 'ja' })
instance.update({ policy: viewerPolicy(), viewport: { mode: 'auto' } })
instance.update({ toolbar: null }) // リボンを外す
```

呼び出すたびに、パッチのキーを並べた `keys` と `source: 'api'` を持つ `update` が発行されます。すでに同じ値のキーでも発行されます。

ユーザーが UI からテーマ、言語、すべてのメモの表示、オートコレクトの設定を変えると、`instance.options` が追従し、`source: 'user'` の `update` が発行されます。ホストはその値を保存して、次回のマウントに渡せます。

`instance.options` は、`mount` と `update` に渡した値に、ユーザーが UI で変えた値を加えたものです。`mount` で省いたキーや `null` でリセットしたキーは含まれず、既定値が使われます。`locale` も同じです。実際に使われている言語は `instance.i18n.locale` で、`locale` がないときは `'en'` を返します。

- `update({ locale })` は変更が拒否されると `FormulonError` を送出し、現在のロケールを保ちます。詳しくは [言語を切り替える](/ja/cell/language-switching#change-language-from-the-host) を参照してください。
- `update({ workbook })` はワークブックを差し替えます。所有権については [インストール](/ja/cell/install#host-sizing) を参照してください。
- React と Vue のアダプターは、プロパティが変わると `update()` を呼びます。

## スペルチェック、オートコレクト、メモ {#proofing-and-notes}

校正サービス、ユーザー定義リスト、表示に関する設定を 1 つ指定するオプションです。いずれもマウント後に `instance.update()` で変更できます。

### `spelling` {#spelling}

`spelling` は［校閲］→［スペルチェック］が使うチェッカーを渡す `SpellingService` です。指定しない場合は、よくある英語の綴り間違いの短いリストだけを検査し、他の言語の単語はすべて正しいものとして通ります。`SpellingService` はエクスポートされています。

```ts no-run
interface SpellingService {
  check(word: string, locale: string): boolean
  suggest(word: string, locale: string): readonly string[]
  addWord?(word: string, locale: string): void
}
```

`check` は単語の綴りが正しければ `true` を返し、`suggest` は修正候補を良い順に返します。`locale` は `'en'` のような UI 言語です。日本語はデスクトップアプリと同じく英語として校正します。`addWord` は省略できます。ユーザーが追加した単語を受け取るので、ホスト側でセッションをまたいで保存できます。

［校閲］→［スペルチェック］は［スペルチェック］ダイアログを開きます（`dialogs.open('spelling')` または `F7`）。1 つのセルを選択しているときはシート全体を、範囲を選択しているときはその範囲だけを調べます。対象はセルのテキストとメモで、修正は 1 件ごとに 1 回の元に戻す単位になり、入力と同じくポリシーが判定します。

### `autoCorrect` {#autocorrect}

`autoCorrect` は関数を持たない、単なる設定データです。ユーザーは［オートコレクトのオプション］（`dialogs.open('autoCorrect')`、またはスペルチェックダイアログの［オートコレクト］ボタン）で編集します。

```ts no-run
interface AutoCorrectOptions {
  entries?: Record<string, readonly { from: string; to: string }[]>
  exceptions?: Record<string, { firstLetter: readonly string[]; initialCaps: readonly string[] }>
  replaceAsYouType?: boolean
  replaceHyperlinks?: boolean
  correctTwoInitialCapitals?: boolean
  capitalizeSentences?: boolean
  capitalizeDays?: boolean
}
```

| フィールド | 内容 |
| --- | --- |
| `entries` | 言語ごとの置換リスト。`from` を入力すると `to` が入力されます。指定していない言語は組み込みのリストのままです。 |
| `exceptions` | 大文字化の規則から除外する語を言語ごとに指定します。`firstLetter` はピリオドの後でも文が始まらない略語（`approx` など）、`initialCaps` は先頭 2 文字の大文字を保つ語（`IDs` など）です。指定していない言語は、規則そのものの例外以外を持ちません。大文字小文字は区別せずに照合します。 |
| `replaceAsYouType` | 入力しながら置換します。既定は `true` です。 |
| `replaceHyperlinks` | インターネットとネットワークのパスをハイパーリンクに置換します。既定は `true` です。 |
| `correctTwoInitialCapitals` | 先頭 2 文字を大文字にしてしまった語（TWo INitial CApitals）を修正します。既定は `true` です。 |
| `capitalizeSentences` | 文の先頭文字を大文字にします。既定は `true` です。 |
| `capitalizeDays` | 曜日名を大文字にします（英語の曜日名が対象で、どの言語でも適用されます）。既定は `true` です。 |

`entries` と `exceptions` のキーは、言語（`'ja'`）か完全なロケール（`'ja-JP'`）です。完全なロケールが言語より優先されます。ユーザーの編集は、`instance.i18n.locale` が返すロケールのキーに書き込まれます。

［オートコレクトのオプション］でユーザーが編集すると、`instance.options.autoCorrect` が更新され、`source: 'user'` の `update` が発行されます。`theme`、`locale`、`showAllNotes` と同じ永続化パターンです。`instance.options` から値を保存しておけば、次回のマウントで復元できます。

::: info デスクトップ版 Excel との違い
オートコレクトに組み込まれているのは、デスクトップ版の一般的な記号の置換（`(c)`、`(e)`、`(r)`、`(tm)`、`...`）と、日本語のあいさつ 2 件の修正だけです。デスクトップ版の完全な単語リストは同梱していません。必要な場合は `autoCorrect.entries` で渡してください。
:::

### `customLists` {#customlists}

`customLists` はユーザー定義リストです。各リストは順序付きの項目を並べた `readonly string[]` で、`[['S', 'M', 'L']]` のように指定します。ユーザー定義リストによる並べ替えとオートフィルは、ロケール組み込みの曜日・月のリストに続いてこの値に従います。

ユーザーが［ユーザー設定リスト］ダイアログでリストを追加または削除すると、`instance.options.customLists` が更新され、`source: 'user'` の `update` が発行されます。組み込みのリストは値に含まれません。`instance.options` から値を保存しておけば、次回のマウントで復元できます。

### `showAllNotes` {#showallnotes}

`showAllNotes` は［校閲］→［すべてのメモを表示］を設定します。各メモ自身の表示/非表示の状態にかかわらず、すべてのメモを描画します。既定は `false` です。これはスプレッドシートの表示設定なので、ワークブックと保存されるファイルは変わりません。1 つのセルに対する［メモの表示/非表示］はワークブックに保存されます。

ユーザーが UI から切り替えると `instance.options.showAllNotes` も追従し、`source: 'user'` の `update` が発行されます。`update()` で変更した場合は `source: 'api'` で通知されます。

## ホストのプロバイダー {#host}

`host` は、スプレッドシートがホストに問い合わせるコールバックとデータをまとめたものです。`update({ host })` は全体を置き換えます。関数のプロバイダーは呼び出すときに読まれるため、置き換えるとすぐに反映されます。

| フィールド | 用途 | 詳細 |
| --- | --- | --- |
| `workbookName` | `() => string \| null`。Watch Window に表示するファイル名やタイトル。 | [ホスト統合](/ja/cell/host-integration#live-workbook-name) |
| `printerProfiles`、`printerProfileId` | 印刷と PDF 出力で使う印刷可能領域と、使用中のプロファイル。 | [ホスト統合](/ja/cell/host-integration#printer-profiles) |
| `refreshPrinterProfiles` | プリンターの一覧を読み直します。`instance.refreshPrinterProfiles()` から呼ばれます。 | [ホスト統合](/ja/cell/host-integration#printer-profiles) |
| `captureScreenClip` | ネイティブアプリでの［挿入］→［スクリーンショット］→［画面の領域］。`instance.captureScreenClip()` から呼ばれます。 | [ホスト統合](/ja/cell/host-integration#native-screen-capture) |
| `functionArgumentHelp` | Mac の数式パレットに表示する引数ごとのヘルプ。 | [プラットフォームと Mac UI](/ja/cell/platform#function-arguments-palette) |

## オプション一覧 {#option-reference}

| オプション | 型と既定値 | 詳細 |
| --- | --- | --- |
| `workbook` | `Workbook`。省略するとインスタンスがワークブックを作成し、インスタンスと一緒に破棄します。渡したワークブックは呼び出し側の所有のままです。 | [インストール](/ja/cell/install#host-sizing) |
| `seed` | `(workbook) => void`。インスタンスが作成したワークブックに対して、最初の描画前に 1 回だけ実行します。マウント時のみで、`workbook` と同時には指定できません。 | [セルの独自表示と数式ヒント](/ja/cell/custom-cells#seed-a-new-workbook) |
| `ui` | `SpreadsheetUiOptions`。`profile`（既定は `full`）、`platform`（既定は `default`）、`features`。 | [UI プロファイルと機能スイッチ](#ui-profile-and-feature-switches) |
| `policy` | `InteractionPolicy` または `null`。既定は制限なしです。 | [操作ポリシー](#interaction-policy) |
| `viewport` | `ViewportConfig`。`{ mode: 'auto' }` または `{ mode: 'fixed', range }` で、どちらも `selectable`、`tabNavigation`、`tabBoundary` を指定できます。既定は `{ mode: 'auto' }`。 | [ビューポートとキーボードナビゲーション](#viewport) |
| `contextMenu` | `ContextMenuOptions`。`disabled`、`builtIn`、`host` のいずれか。既定は組み込みメニューです。 | [コンテキストメニュー](#context-menu) |
| `overlays` | `OverlayOptions`。`root` に要素か要素を返す関数を指定します。既定ではポータルがホストに従います。 | [オーバーレイの配置](#overlay-placement) |
| `toolbar` | `@libraz/formulon-cell/toolbar` の `ribbon()`、または `null`。既定はリボンなしです。 | [リボンツールバー](/ja/cell/toolbar) |
| `theme` | `paper`、`ink`、`contrast`、または独自の名前。既定は `paper`。 | [テーマ](/ja/cell/theming) |
| `locale` | 組み込みのロケール ID または BCP 47 タグ。既定は `en`。UI の言語とワークブックの計算プロファイルを決めます。 | [言語を切り替える](/ja/cell/language-switching) |
| `strings` | `DeepPartial<Strings>`。ロケールの文字列に重ねるラベルの上書き。 | [国際化](/ja/cell/i18n) |
| `extensions` | 拡張オブジェクト。入れ子の配列も渡せます。 | [拡張](/ja/cell/extensions) |
| `formulaHints` | 入力候補と引数ヘルパーに表示する `{ name, args?, description? }` の配列。ヒントはワークシート関数を追加せず、計算エンジンが呼び出すこともありません。 | [セルの独自表示と数式ヒント](/ja/cell/custom-cells#formula-hints) |
| `spelling` | `SpellingService`。既定は、よくある英語の綴り間違いの短いリストです。 | [`spelling`](#spelling) |
| `autoCorrect` | `AutoCorrectOptions`。既定はデスクトップ版の記号の置換です。 | [`autoCorrect`](#autocorrect) |
| `host` | `HostProviders`。ワークブック名、プリンタープロファイル、画面キャプチャ、引数のヘルプ。 | [ホストのプロバイダー](#host) |
| `uploadStatus` | `'saved'`、`'saving'`、`'error'`、`null` のいずれか。既定は表示なしです。 | [ホスト統合](/ja/cell/host-integration#status-bar) |
| `macroRecording` | `true`、`false`、`null` のいずれか。既定は表示なしです。 | [ホスト統合](/ja/cell/host-integration#status-bar) |
| `customLists` | `readonly (readonly string[])[]`。ユーザー定義リスト。既定は無しです。 | [`customLists`](#customlists) |
| `showAllNotes` | `boolean`。既定は `false`。 | [`showAllNotes`](#showallnotes) |
| `signal` | マウントを中止する `AbortSignal`。中止されると、その理由でリジェクトされます。マウント時のみです。 | [インストール](/ja/cell/install#errors-and-cancellation) |

完全な型はパッケージの型宣言にある `SpreadsheetOptions` です。`update()` が受け取る形は `SpreadsheetPatch` です。
