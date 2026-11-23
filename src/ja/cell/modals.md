---
title: モーダルとダイアログ
description: formulon-cell のオーバーレイをネイティブダイアログ、フレームワークのモーダル、全画面表示に配置します。
---

# モーダルとダイアログ

`formulon-cell` の浮動 UI はオーバーレイポータルに配置されます。メニュー、ツールチップ、組み込みダイアログを、ホストが選んだ表示境界の内側に置けます。スプレッドシートをネイティブ `<dialog>`、フレームワークのモーダル、全画面表示要素に入れる場合に使います。

<CellEmbedDemo scenario="overlay" />

## ネイティブ `<dialog>`

ネイティブダイアログを開いた後にスプレッドシートをマウントし、ダイアログをオーバーレイの配置先に指定します。

```html
<dialog id="sheet-dialog">
  <div data-sheet-host style="height: 520px"></div>
</dialog>
<button id="open-sheet">Open workbook</button>
```

```ts
import { mount, type SpreadsheetInstance } from '@libraz/formulon-cell'
import '@libraz/formulon-cell/styles.css'

const dialog = document.querySelector<HTMLDialogElement>('#sheet-dialog')!
const host = dialog.querySelector<HTMLElement>('[data-sheet-host]')!
let opening = false

async function openSheet() {
  if (opening || dialog.open) return
  opening = true
  dialog.showModal()
  const controller = new AbortController()
  let instance: SpreadsheetInstance | undefined
  dialog.addEventListener(
    'close',
    () => {
      controller.abort()
      instance?.dispose()
      instance = undefined
    },
    { once: true }
  )

  try {
    // workbook を省略すると、インスタンスが作成し、インスタンスと一緒に破棄します。
    instance = await mount(host, {
      ui: { profile: 'standard' },
      overlays: { root: dialog },
      signal: controller.signal
    })
  } catch (error) {
    if (!controller.signal.aborted) {
      dialog.close()
      showSpreadsheetError(error)
    }
  } finally {
    opening = false
  }
}

document.querySelector('#open-sheet')!.addEventListener('click', () => {
  void openSheet()
})
```

明示的な配置先により表示境界を固定できます。マウント先がすでに開いているネイティブダイアログの中にある場合、既定の配置先もそのダイアログになります。モーダル管理機能がホスト要素を生成する場合や、ビューの途中でホストが移動する場合は `overlays.root` を指定します。

## フレームワークのモーダル

フレームワークのモーダルコンポーネントは、スプレッドシートと同じドキュメント内に残るモーダル表示要素を提供することが一般的です。要素を直接渡すか、モーダル要素が作り直される場合は、その要素を返す関数を渡します。

```ts
const instance = await mount(sheetHost, {
  workbook,
  overlays: {
    root: () => modalSurfaceElement
  }
})
```

モーダルが変わったときは配置先を更新します。

```ts
instance.update({ overlays: { root: nextModalSurface } })
```

`root` はマウント先の `ownerDocument` に属する `HTMLElement` である必要があります。組み込みダイアログやメニューが開いている間は、オーバーレイの配置先を DOM に残します。

## 全画面表示

シートを全画面表示にするときは、ポータルを全画面表示要素へ向けます。

```ts
await fullscreenSurface.requestFullscreen()
instance.update({ overlays: { root: fullscreenSurface } })
```

配置先を返す関数を使うと、境界の変化にも追従できます。

```ts
instance.update({
  overlays: {
    root: () => {
      const current = document.fullscreenElement
      return current instanceof HTMLElement ? current : fullscreenSurface
    }
  }
})
```

通常のページレイアウトへ戻り、既定のポータル配置を使う場合は `instance.update({ overlays: null })` を呼びます。

## ホスト UI から組み込みダイアログを開く {#open-a-built-in-dialog-from-host-ui}

`instance.dialogs` は、組み込みダイアログを ID で現在の選択範囲に対して開閉します。

```ts
openFormatButton.addEventListener('click', () => {
  instance.dialogs.open('format', { tab: 'number' })
})

findButton.addEventListener('click', () => {
  instance.dialogs.open('findReplace', { tab: 'find' })
})

commentButton.addEventListener('click', () => {
  instance.dialogs.open('comment')
})

namesButton.addEventListener('click', () => {
  if (instance.dialogs.canOpen('namedRange')) instance.dialogs.open('namedRange')
})
```

`open(id, options?)` は、同じダイアログを開くリボンのコマンドと同じ基準で判定し、次のエラーを送出します。

| エラー | 条件 |
| --- | --- |
| `feature-disabled` | ダイアログの機能が無効です。 |
| `unsupported-platform` | プラットフォームのプロファイルにそのダイアログがありません。 |
| `policy-denied` または `protected` | 操作ポリシーやシートの保護が妨げています。 |

`canOpen(id)` で事前に確かめられ、`close(id)` はダイアログを閉じます（開いていなければ何もしません）。

`accessibilityChecker` は、リボンのボタンと同じく、Mac のプラットフォームではアクセシビリティのペインを開き、既定のプラットフォームでは選択範囲のアクセシビリティの問題をまとめたレポートを表示します。

| ダイアログ ID | オプション | 有効にする機能 |
| --- | --- | --- |
| `format`、`dataValidation` | `format`: `{ tab? }`。`number`、`align`、`font`、`border`、`fill`、`protection`、`more` のいずれか | `formatDialog` |
| `findReplace` | `{ tab? }`: `find` または `replace` | `findReplace` |
| `comment` | `{ mode? }`: `note` または `thread` | `commentDialog`（`ui.features.comments`） |
| `namedRange`、`defineName` | なし | `namedRanges` |
| `hyperlink` | なし | `hyperlink` |
| `conditional` | `{ mode?, editIndex?, kind?, cellValueOp?, topBottomMode?, topBottomPercent?, averageMode?, text?, datePeriod? }`。`mode` は `manage`、`new`、`edit` のいずれか | `conditional`（`ui.features.conditionalFormatting`） |
| `pasteSpecial` | `{ snapshot? }`: グリッドが取得したものの代わりに貼り付けに使うクリップボードのスナップショット | `pasteSpecial` |
| `pageSetup` | `{ tab? }`: `page`、`margins`、`headerFooter`、`sheet` のいずれか | `pageSetup` |
| `goTo`、`goToSpecial` | なし | `gotoSpecial` |
| `iterative` | なし | `iterative` |
| `functionArguments` | `{ name?, category? }` | `fxDialog` |
| `quickAnalysis` | なし | `quickAnalysis`。既定のプラットフォームのみ。 |
| `chartSettings` | `{ tab? }`: `elements`、`styles`、`filters`、`selectData` のいずれか。グラフが選択されていなければ何もしません。 | `charts` |
| `workbookObjects`、`pivotFieldList`、`activePivotFieldList`、`pivotFieldSettings`、`pivotOptions` | `pivotFieldList` と `pivotOptions`: `{ sheet?, pivotIndex? }` | `workbookObjects` |
| `pivotTable` | `{ placement? }`: `new` または `existing` | `pivotTableDialog`（`ui.features.pivotTable`） |
| `spelling`、`autoCorrect`、`insertCopiedCells`、`evaluateFormula`、`externalLinks`、`cfRules`、`cellStylesGallery`、`filterDropdown`、`watchWindow`、`accessibilityChecker` | `filterDropdown`: `{ range?, col? }` | なし |
| `preferences` | `{ pane? }`: `view`、`autoCorrect`、`calculation`、`errorChecking` のいずれか。省略するとすべてを表示 | なし。Mac プラットフォームのみ。 |

`sheet` と `pivotIndex` を指定した `pivotFieldList` はそのピボットテーブルのフィールド一覧を開きます。指定しない場合と `activePivotFieldList` は、アクティブセルの位置にあるピボットテーブルを探します。Mac リボンからは、ゴール シーク、統合、小計、スパークライン、スライサー、ブック統計も開けます。`instance.commands.execute()` に渡すコマンド ID は [プラットフォームと Mac UI](/ja/cell/platform#mac-ribbon-dialogs) にあります。

対応する機能が無効な場合は、プロファイルまたは `ui.features` のスイッチで有効にします。

```ts
const instance = await mount(host, {
  workbook,
  ui: {
    profile: 'embedded',
    features: {
      formatDialog: true,
      comments: true
    }
  }
})
```

ホスト側で作るダイアログにも同じオーバーレイの配置先を使えます。コンテキストメニューのアクション、リボンのフック、アプリケーションのコマンドから開き、周囲のビューが閉じるときにスプレッドシートのインスタンスを破棄します。

`extensions` でダイアログを置き換えても、ほとんどの ID で `dialogs.open()` は組み込みのダイアログを対象にします。例外と、置き換えたダイアログの開き方は [拡張](/ja/cell/extensions#replace-a-built-in-surface) を参照してください。

## ダイアログの動作 {#dialog-behavior}

### フォーカス {#dialog-focus}

ダイアログを閉じると、フォーカスはダイアログを開いたコントロール（`dialogs.open()` を呼んだホストのボタンなど）に戻ります。そのコントロールがページに残っていなければ、フォーカスはシートに移ります。

- リボンから開いたダイアログも、閉じるとフォーカスをシートに渡します。
- ユーザーがダイアログの外へ移したフォーカスはそのままです。
- Mac の Formula Builder ペインは、閉じるとフォーカスをシートに渡します。ただし、中断していたセルや数式バーの編集があれば、その編集にフォーカスが戻ります。
- `Shift+F3` は、操作ポリシーが許す場合に、リボンの「関数の挿入」ボタンと同じく関数の挿入を開きます（Mac のプラットフォームでは Formula Builder ペイン）。

### パネルとドッキングしたペイン {#dialog-panels}

グリッドの上に浮かぶパネルは `Escape` で閉じ、フォーカスはダイアログと同じように戻ります。対象は検索、フィルターのドロップダウン、グラフの設定、メモとコメントの編集、クイック分析、ブックのオブジェクトの一覧です。

Watch Window、ピボットテーブルのフィールドリスト、Mac のプラットフォームのアクセシビリティアシスタント、ブックのリンク、Formula Builder のペインは、グリッドの横か下に表示されます。これらのペインで `Escape` を押すとフォーカスはシートに移り、ペインは開いたままです。ペインは閉じるボタンで閉じます。

### ダイアログと一覧でのキー {#dialog-keys}

モーダルダイアログの中で押したキーは、そのダイアログが受け取ります。リボンのショートカット `Ctrl+F1` と `Alt`、領域を移る `F6` と `Shift+F6`、タイトルバーの検索のショートカット `Alt+Q` と `Ctrl+Cmd+U` は、ダイアログの中では何もしません。

キーはダイアログの外へバブリングしないため、ホストのページ、`document`、`window` の `keydown` リスナーがこれらのキーを受け取るのはキャプチャフェーズ（`addEventListener('keydown', fn, true)`）だけです。キーの既定の動作は妨げられません。

グリッドの外にある一覧は、それぞれ 1 つのタブストップです。一覧の中は方向キー、`Home`、`End` で移動します。対象は Mac の Formula Builder の関数一覧、Watch Window、すべて検索の結果、ジャンプの一覧、名前ボックスのドロップダウンです。

- 名前ボックスのドロップダウンで `Tab` か `Shift+Tab` を押すと、ドロップダウンが閉じ、フォーカスは名前ボックスから次へ移ります。
- Watch Window の行で `Delete` を押すと、そのウォッチが削除され、フォーカスは次の行に移ります。

## ワークブックのデータに影響する組み込みダイアログ {#dialog-data-behavior}

### 名前の管理 {#dialog-name-manager}

`dialogs.open('namedRange')`。

- 名前には日本語などの ASCII 以外の文字を使えます。セル参照、`TRUE` / `FALSE`、句読点の判定の前に、全角 ASCII は半角へ揃えられます。
- 新規作成では、同じスコープに既にある名前を拒否し、無効な名前と重複した名前で別のメッセージを出します。
- 新規作成には、選択範囲が絶対参照のシート参照として入力されます。`dialogs.open('defineName')` は新規作成だけを開きます。
- 編集での名前の変更は 1 回の Undo で戻り、編集中はスコープを変更できません。
- 名前ボックスはシート名付きの参照と複数領域の参照を受け付け、数式のオートコンプリートは関数と並べて定義名とテーブル名を候補にします。

### ジャンプ {#dialog-go-to}

`dialogs.open('goTo')` は範囲名と直近 4 回のジャンプ先を一覧にし、名前、シート名付きの参照、複数領域の参照を受け付けます。「セル選択」ボタンから選択オプションを開けます。

### 選択オプション {#dialog-go-to-special}

`dialogs.open('goToSpecial')` は、アクティブセル領域、アクティブな配列、行内容の相違セル、列内容の相違セル、参照元、参照先、最後のセル、可視セル、条件付き書式と入力規則の「すべて」/「同じ」の選択など、デスクトップ版と同じ項目を備えます。

- 単一セルを選択している場合は使用範囲を、複数セルを選択している場合はその内側だけを検索します。
- 一致したセルは長方形にまとめられます。
- 一致がない場合や 100,000 セルを超える場合は警告を表示し、選択は変わりません。
- リボンのクイック操作も同じ検索を使います。

### 選択範囲から作成 {#dialog-create-from-selection}

［名前の作成］ダイアログを開きます。上端行、左端列、下端行、右端列のチェックボックスを自由に組み合わせられ、上端行と左端列はテキストを含むときにチェックされた状態で始まります。

- すべての名前は 1 回の元に戻す単位で作成され、シート名付きの範囲を参照します。
- そのままでは名前にできないラベルはデスクトップアプリと同じ規則で調整します。
- 既存の名前を置き換えるときは先に確認します。

### ふりがなの設定 {#dialog-phonetic-settings}

両方のリボンのホームタブにあるフォントグループから開きます。ふりがなの文字種（ひらがな、全角カタカナ、半角カタカナ）と配置（左揃え、中央揃え、均等割り付け）はセルごとにワークブックへ保存され、指定のないセルは全角カタカナの左揃えです。ふりがなの表示と、そのための行の高さの確保は、「ふりがなの表示」がオンのセルだけで行われます。

### ピボットテーブル {#dialog-pivot-table}

既存のレポートを保存された定義（フィールド、順序、データフィールド、表示形式、アイテムの表示、総計）から編集でき、レポート全体の削除は 1 回の Undo で戻ります。新しいワークシートへのレポート作成は 1 回の Undo です。

- 「行ラベル」や「総計」などの見出しは UI の言語に従います。
- レポート上への入力、貼り付け、クリア、削除は拒否されます。
- レポートのセルを右クリックすると、ピボットテーブル用のメニューが開きます。
- 行ラベルの展開／折りたたみボタンをクリックすると、そのアイテムを展開または折りたたみます。この操作は 1 回の Undo です。折りたたんだアイテムのボタンにはプラスが表示されます。

リボンの [グループの選択] と、アイテムのラベルのメニューにある [グループ化...] は、日付または数値のフィールドで [グループ化] のダイアログを開き、どちらもテキストのアイテムでは使用できません。

| フィールド | 設定項目 |
| --- | --- |
| 日付 | [先頭の値] と [末尾の値]（それぞれチェックするとデータに追従し、最初の日付と最後の日付の翌日の 0 時になります）。[単位] のリスト（秒から年まで、既定では月が選択済み）。[日数]（単位が日だけのときに有効）。 |
| 数値 | [先頭の値] と [末尾の値]（最小値と最大値）。[単位]（範囲の 3 分の 1 以下で最大の 10 のべき乗が提示されます）。 |

値を入力すると、そのチェックは外れます。[OK] を押すと 1 回の Undo としてフィールドをグループ化し、開き直すとフィールドの現在のグループ化が表示されます。[グループ解除...] は数値のグループ化も解除します。

### セルの挿入とセルの削除 {#dialog-insert-delete-cells}

下、右、上、左へのシフトに対応します。エンジンで実行し、数式、結合、条件付き書式、入力規則、メモ、コメント、テーブルをセルと一緒に移動し、データがシートの外に押し出されるシフトは拒否します。スタブエンジンでは使えません。

### 条件付き書式とデータの入力規則 {#dialog-conditional-validation}

新しい条件付き書式のルールや編集したルールは、シートや元に戻す履歴に入る前にエンジンが確認します。エンジンがルール、入力規則、またはルールの管理での並べ替え、条件を満たす場合は停止の変更、保留中の編集を拒否すると、ダイアログは開いたまま理由を表示します。

### 範囲の編集を許可 {#dialog-allow-edit-ranges}

校閲 → 保護にあります。保護したシートでも編集できる範囲を管理します。マネージャーはシートが保護されている間は使えません。

- パスワードを設定した範囲は、貼り付け、フィル、クリア、並べ替え、検索と置換、書式コマンド、セルの結合、コメント、数式バーなど、その範囲に書き込めるすべての編集経路で、セッションごとに 1 回パスワードを確認します。
- 許可範囲の外にあるロック済みセルにも触れる編集は、確認の前に拒否されます。

### 計算方法の設定 {#dialog-calculation-options}

`dialogs.open('iterative')`、機能 `iterative`。計算モード、反復計算、R1C1 参照形式、表示桁数で計算、1904 年から計算、保存前の再計算を設定します。これらの設定はワークブックに保存されます。
