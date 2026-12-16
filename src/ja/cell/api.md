---
title: formulon-cell API 一覧
description: パッケージの入口、スプレッドシートのマウント、アプリケーションとの接続に使うインスタンスを説明します。
---

# API 一覧

多くのアプリケーションは `@libraz/formulon-cell` の 3 つの要素を使います。ファイルとワークブックのデータを扱う `Workbook`、UI をマウントする `mount()`、そして `mount()` が返すホスト操作用の `SpreadsheetInstance` です。React と Vue は、同じインスタンスの上にフレームワーク用のコンポーネントとフックを追加します。

## インポート先の選び方

| 用途 | インポート先 |
| --- | --- |
| DOM コンポーネントをマウントする | `@libraz/formulon-cell` → `mount` |
| ワークブックを読み込む・編集する・保存する | `@libraz/formulon-cell` → `Workbook`、`Sheet`、`SAVE_FORMATS` |
| プラットフォームを解決する | `@libraz/formulon-cell` → `resolveSpreadsheetPlatform` |
| UI プロファイルで有効になる機能を調べる | `@libraz/formulon-cell/extensions` → `resolveSpreadsheetUiOptions`、`isFeatureDefaultOff` |
| リボンをマウントする、またはモデルを読む | `@libraz/formulon-cell/toolbar` → `ribbon`、`mountToolbar`、`buildRibbonModel`。`InstanceRibbon` 型はルートからもエクスポートされます。[リボンツールバー](/ja/cell/toolbar) を参照 |
| ビューアーやフォームとして制限する | `@libraz/formulon-cell` → `viewerPolicy`、`fixedFormPolicy` |
| 任意の UI を追加・置換する | `@libraz/formulon-cell/extensions` → 拡張ファクトリーと `Extension` 型 |
| formulon-cell による拒否を他のエラーと区別する | `@libraz/formulon-cell` → `spreadsheetFailureOf` |
| ロケール辞書を 1 つ読み込む | `@libraz/formulon-cell/i18n/en`（`ja`、`de`、`fr`、`zh`、`ko`、`th` も同様） |
| スプレッドシートなしでグラフの描画要素を配置する | `@libraz/formulon-cell/charts` → `layoutChart`。[グラフ](#charts) を参照 |
| ほかのフレームワークのコンポーネントにスプレッドシートを結び付ける | `@libraz/formulon-cell/adapter` → `SPREADSHEET_OPTION_KEYS`、`optionsFromProps`、`patchFromOptions`、`propsPatch`、`reconcileProps`、`sameProp`、`ribbonHooksKey`、`forwardRibbonHooks`、`isLiveSpreadsheet`、`subscribeToSpreadsheet`、`subscribeToSelection`、`subscribeToLocale`、`SpreadsheetSubscriber` 型。React と Vue のパッケージが土台にしているヘルパーです |
| React のコンポーネントとフック | `@libraz/formulon-cell-react` |
| Vue のコンポーネントとコンポーザブル | `@libraz/formulon-cell-vue` |
| スタイル | `@libraz/formulon-cell/styles.css`（グリッド、ダイアログ、リボン、全テーマ） |

ルートのエントリーポイントは、`mount`、`Workbook` ファサード、ポリシーヘルパーと、それらのシグネチャが使う型をエクスポートします。内部モジュールやエンジンの型は再エクスポートしません。エンジンの型は、cell のリリースが使うバージョンで直接の依存関係になっている `@libraz/formulon` から読み込みます。

公開されている型宣言には、エクスポートされた各シンボルのドキュメントコメントが含まれ、エディターのホバーに表示されます。シンボルの完全な一覧も型宣言です。宣言マップは同梱されないため、定義へ移動すると `.d.ts` ファイルが開きます。

このページでは主な要素の関係を説明します。

## Workbook {#workbook}

`Workbook` は、ファイル処理とスプレッドシート UI が共有するオブジェクトです。

```ts
import { mount, Workbook } from '@libraz/formulon-cell'

const workbook = await Workbook.createDefault()
const instance = await mount(host, { workbook })

const { bytes } = instance.workbook.save()
const loaded = await Workbook.load(new Uint8Array(fileBytes))
instance.update({ workbook: loaded })
workbook.dispose()

function closeView() {
  instance.dispose()
  loaded.dispose()
}
```

新しいワークブックには `Workbook.createDefault()` を、ファイルや API から得た `.xlsx` または `.xlsb` のバイト列には `Workbook.load()` を使います。ホストで先にデータを準備・読み込みする場合は、そのワークブックを `mount()` に渡します。

`save()` は `{ bytes, format, losses }` を返し、`format` を指定しない限り読み込んだときの形式で書き出します。ファイルに残る内容、読み込みと保存の損失の読み方、`.xlsb` の書き出しは [ホスト統合](/ja/cell/host-integration#saved-state) を参照してください。

`createDefault({ locale, platform })` は `default` または `mac` プラットフォームの既定値でワークブックを作成し、`load(bytes, { locale, platform })` はそのホストプロファイルでファイルを開きます。詳しくは [プラットフォームと Mac UI](/ja/cell/platform#sheet-geometry) を参照してください。

`workbook.sheet(ref)` は位置、名前、ファサードのいずれかで `Sheet` を返します。セル操作のメンバーは `sheet.setValue('B4', 100)`、`sheet.getValue('B4')` のように A1 形式の文字列を受け取り、エンジンの `Sheet` の同名メンバーと同じです。ワークブックには[ホスト関数](/ja/cell/custom-cells#host-functions)も登録できます。

複数セルへの書き込みを `workbook.batch(() => { … })` で囲むと、セルごとではなく、計算 1 回、元に戻す単位 1 つになります。貼り付けやフィルなどのユーザー操作と `applyChanges()` の呼び出しも、同じく 1 回の計算です。循環参照を含むワークブックでは、反復計算はセルごとではなくまとまりごとに 1 回進みます。何も書き込まないまとまりは計算しません。

`workbook.on('change', listener)` は、操作ごとに変わったセルとその他の部分を、書き込みの `origin` とともに通知します。1 つのイベントが持つ `origin` は 1 つです。

- `Workbook` や `Sheet` のセッターと `batch()` は、戻る前に同期的に通知します。
- それ以外の書き込み、つまり `instance.applyChanges()` やグリッドでの編集は、1 マイクロタスク後に通知されます。そのときには書き込んだ値が読め、インスタンスの同期的な `cell` イベントと `change` イベントはすでに届いています。

1 つのまとまりやユーザー操作で書き込んだセルの `cell` イベントは、計算の後に書き込み順で届き、計算済みの値を持ちます。手動計算のワークブックでは、書き込みのたびに届きます。

`Workbook` や `Sheet` のセッターで書き込み後の計算が失敗した場合、書き込みは残り、元に戻す単位として記録され、通知されます。そのうえで、`context` に `edit=applied` を含むエンジンのエラーが投げられます。ユーザーの書き込み経路（`applyChanges()`、グリッドでの編集）では、エンジンが拒否した書き込みがあると、まとまり全体が何も書き込まれずに拒否されます。すべての書き込みが終わった後の計算が失敗した場合、まとまりは 1 つの元に戻す単位として適用されたままになり、その失敗は後から `source: 'engine'` の `error` イベントで通知されます。

`workbook.engineVersion` はワークブックが動いている計算エンジンのバージョンです。`workbook.engine` は通常 `'wasm'` で、オプトインのスタブエンジンでは `'stub'` になり、そのとき `engineVersion` も `'stub'` です。インスタンスが破棄するワークブックは [インストール](/ja/cell/install#host-sizing) で説明しています。

シート名とテーブル名は、エンジンの名前規則で解決します。`sheet.copy({ insertBefore, newName })` は、セル、書式、オブジェクトを含めてシートをコピーします。

`sheet.findAll({ query, matchCase, matchEntireCell, matchByte, lookIn, searchBy, range })` は、値、数式、メモ、スレッド形式のコメントからクエリに一致するセルを、［検索］ダイアログと同じ比較で一覧にします。`sheet.replaceAll({ ..., replacement })` は定数または数式を 1 回の元に戻す単位で置換します。ほかの `Sheet` の書き込みと同じく、インタラクションポリシーの対象にはなりません。

`workbook.getCalcMode()` / `setCalcMode()` と `getIterative()` / `updateIterative()` は計算の設定を読み書きします。手動計算を抜けると、手動の間の編集で再計算待ちになったセルを計算し、マウントしたリボンは新しいモードを表示し、`workbook.on('change')` は `'calc'` の部分を通知します。

エンジンでの失敗は `FormulonError` として送出されます。省略可能な一覧（結合、ハイパーリンク、条件付き書式、テーブル、外部リンク、パススルーパーツ）の読み取りは、エンジンが一覧を返せないとき空の一覧を返します。

シートの保護には 3 つのメンバーがあります。ほかの `Sheet` の書き込みと同じく、これらは操作ポリシーでは制限されません。

| メンバー | 動作 |
| --- | --- |
| `sheet.protect(options?)` | Promise を返し、`ProtectOptions` の `allow*` フラグでシートを保護します。`password` は Web Crypto（SHA-512、ソルト付き、10 万回のスピン。Excel が書き込む形式）でハッシュ化され、ワークブックに渡るのはハッシュだけです。Web Crypto がない環境で `password` を渡すと、ステータス `NotImplemented` の `FormulonError` で reject されます |
| `sheet.unprotect(password?)` | こちらも Promise を返します。保護を解除し、保護されていないシートはそのままにし、シートにパスワードがあって渡した値が一致しないときは、種別 `protected` の失敗で reject されます |
| `sheet.getSheetProtection()` | 現在の保護レコードを返し、保護されていなければ `null` を返します |

## マウントと実行中のインスタンス

```ts
import { mount } from '@libraz/formulon-cell'

const instance = await mount(host, {
  ui: {
    profile: 'standard',
    features: { comments: true },
  },
  locale: 'en',
})

instance.update({ theme: 'ink' })
instance.dialogs.open('findReplace', { tab: 'find' })
instance.dispose()
```

マウントするとホスト要素の子要素は置き換わります。周囲のレイアウトでホストに高さを与え、`@libraz/formulon-cell/styles.css` を読み込んでください。オプションでは、UI プロファイルと機能スイッチ、ポリシー、ビューポート、コンテキストメニュー、オーバーレイのルート、ロケール、拡張、リボン、ホストのプロバイダーを指定します。一覧は [オプション](/ja/cell/options)、アプリケーションに即した例は [埋め込みガイド](/ja/cell/embedding) にあります。

`SpreadsheetInstance` がホスト向けの主な API です。

| メンバー | 用途 |
| --- | --- |
| `host`、`workbook`、`options` | マウント先の要素、表示中のワークブック、現在有効なオプション。 |
| `update(patch)` | `seed` と `signal` 以外のオプションを変更します。[オプション](/ja/cell/options#runtime-changes) を参照してください。 |
| `applyChanges(changes, { history })` | ユーザーの編集と同じようにセルへ書き込みます。ポリシーとシートの保護が判定し、全部か無しかで適用します。 |
| `importCsv(text, { at })` | ユーザーのインポートと同じように CSV を読み込みます。ポリシーが判定し、元に戻す単位は 1 つです。 |
| `selection` | `get()` で現在の選択範囲を読み、A1 形式の文字列で `set(ref)`・`extend(ref)` し、`on('change')` で購読します。`set` と `extend` は、セルをクリックしたときと同じく、選択中のグラフ、図形、画像の選択を解除します。 |
| `viewport` | `scrollTo(ref)`（`ref` をアクティブセルにし、選択中のオブジェクトの選択を解除します）、アクティブシートの `zoomPercent`、現在の `options`。 |
| `history` | `undo()`、`redo()`、`repeat()`（F4）、`clear()`、`canUndo` / `canRedo` / `canRepeat`、`on('change')`。ワークブックへのファサードからの書き込みもここに入ります。 |
| `commands` | リボンやセルのコマンドを `execute(id)` で実行し、`can(id)` または `can(intent)` で、そのコマンド、選択、コピー、編集が許可されるかを確かめます。 |
| `dialogs` | 組み込みダイアログの `open(id, options?)`、`close(id)`、`canOpen(id)`。[モーダルとダイアログ](/ja/cell/modals#open-a-built-in-dialog-from-host-ui) を参照してください。 |
| `audit` | 数式のトレース矢印の `tracePrecedents(at)`、`traceDependents(at)`、`clear()`、`list()`。 |
| `watches` | Watch Window のセル。`add`、`remove`、`has`、`list`、`clear`、`on('change')`。ウォッチはスプレッドシートの表示状態で、保存されません。 |
| `extensions` | `add(extension)`、`remove(id)`、`get(id)`、`list()`。[拡張](/ja/cell/extensions) を参照してください。 |
| `i18n` | UI の `locale` と `strings`、`override(locale, strings)`、`on('change')`。[国際化](/ja/cell/i18n) を参照してください。 |
| `cells`、`formulaHints` | 表示フォーマッターと、組み込み関数、LAMBDA、ホスト関数に加えて入力候補に出す名前。[セルの独自表示と数式ヒント](/ja/cell/custom-cells) を参照してください。 |
| `clipboard`、`formatPainter`、`borderDraw` | コピーと貼り付け、書式のコピー、罫線の作成のハンドル。対応する機能が無効なときは `null` です。`clipboard.pasteSpecial(options)` は `ChangeBatchResult` を返します。 |
| `toolbar` | `update({ toolbar: ribbon() })` でグリッドの上に置いたリボン。ない場合は `null` です。[リボンツールバー](/ja/cell/toolbar#toolbarinstance) を参照してください。 |
| `measureColumnWidths(range)`、`measureRowHeights(range)` | A1 形式の範囲の列や行に合わせたサイズ（ピクセル）。シートのサイズは変えません。 |
| `focus()` | キーボードフォーカスをシートのグリッドに移します。グリッドはシートの唯一の Tab ストップです。 |
| `print(mode?)`、`printDocument()`、`refreshPrinterProfiles()`、`captureScreenClip()` | ホスト向けの印刷とキャプチャの操作。[ホスト統合](/ja/cell/host-integration) を参照してください。 |
| `on(event, listener)` | インスタンスのイベントを購読します。戻り値の関数で購読を解除します。 |
| `disposed`、`dispose()` | マウントした UI を解放します。`dispose()` の後は他のメンバーがすべて `disposed` を送出します。インスタンスは `Symbol.dispose` も実装しています。 |

拒否された呼び出しは `FormulonError` を送出します。`spreadsheetFailureOf(error)` はその種類を返します。呼び出しに必要な機能が無効なら `feature-disabled`、ポリシーや保護が妨げたなら `policy-denied` または `protected`、プラットフォームのプロファイルにそのダイアログがなければ `unsupported-platform`、ほかに `limit-exceeded`、`workbook-in-use`、`disposed` があります。

同じページにマウントしたスプレッドシートは、貼り付け時の区切り文字の記憶を共有します。どれか 1 つで区切り文字を指定して［区切り位置］を実行すると、それ以降はどのスプレッドシートにプレーンテキストを貼り付けても、その区切り文字で列に分割されます。デスクトップ版で開いている複数のブックと同じ動作です。

## 拡張 {#extensions}

`ui.profile` は組み込み機能の初期構成を選び、`ui.features` は個々の機能を切り替えます。各プロファイルで有効になる機能は [オプション](/ja/cell/options#ui-profile-and-feature-switches) にあります。ファクトリー、独自の拡張、組み込み機能の置き換えは [拡張](/ja/cell/extensions) で説明します。

## イベント

`instance.on(name, listener)` は購読を解除する関数を返します。イベントのペイロードには TypeScript の型が付いています。

| イベント | ペイロード | 用途 |
| --- | --- | --- |
| `change` | `ChangeBatchResult`（`status`、`applied`、`rejections`、`range`）と `origin` | ユーザーの編集や `applyChanges()` の書き込みがまとめて適用されたときに反応します。拒否された `applyChanges()` の呼び出しは、戻り値で拒否を通知します。ファサードからの書き込みは `workbook.on('change')` で通知されます。 |
| `cell` | `{ sheet, at, value, origin }` | 変わった値を 1 つずつ反映します。 |
| `workbook` | `{ workbook }` | ワークブックの差し替えに反応します。 |
| `recalc` | `{ cells }`。再計算が応答した書き込み | 計算結果に依存するホスト側の表示を更新します。再計算された依存先は含まれません。 |
| `update` | `{ keys, source }` | API またはユーザーが変更したオプションを保存します。`source` は `'api'` か `'user'` です。`update()` からの通知では、`keys` はパッチで渡したすべてのキーで、現在と同じ値を設定したキーも含みます。`'user'` の通知では、値が変わったキーだけが入ります。 |
| `error` | `{ error, source }` | どの呼び出しからも送出できなかった失敗を通知します。`'extension'`、`'host'`、`'engine'`、`'workbook'` のいずれかです。 |

選択範囲と言語の変更には、それぞれ専用の購読があります。

```ts
const offSelection = instance.selection.on('change', ({ sheet, active, ranges }) => {
  inspector.show({ sheet, active, ranges })
})
const offLocale = instance.i18n.on('change', ({ locale }) => savePreference(locale))

offSelection()
offLocale()
```

選択範囲の状態には、アクティブシートの番号、`active` セル、それを含む `range`、選択中のすべての範囲を並べた `ranges`（アクティブな範囲が先頭）が入ります。範囲は `CellRect` オブジェクト（`firstRow`、`firstCol`、`lastRow`、`lastCol`）です。

保存の流れと信頼済みの更新は [ホスト統合](/ja/cell/host-integration) を参照してください。

## コマンドとダイアログ {#commands}

`instance.commands.execute(id)` は、リボンのコマンドや `openHyperlink` などのセルのコマンドを現在の選択範囲に対して実行します。コマンドは、リボンと同じく選択中のグラフ、図形、画像の選択を保つため、オブジェクトに作用するコマンドはそのオブジェクトに対して実行されます。実行できない場合は `policy-denied` または `protected` を送出し、`commands.can(id)` で事前に確かめられます。

`commands.can()` は `{ kind: 'select' }`、`{ kind: 'copy' }`、`{ kind: 'edit', operation, sheet?, at }` のような意図も受け取り、`edit` は同じセルに対する `applyChanges()` と同じ基準で判定されます。答えはポリシー、保護、選択範囲によって変わるため、`update`、`change`、選択範囲の変更の後には確かめ直してください。

コマンド ID の一覧は `@libraz/formulon-cell/toolbar` の `buildRibbonModel()` で得られます。[リボンツールバー](/ja/cell/toolbar#tabs-and-display) を参照してください。

組み込みダイアログを開く操作には `instance.dialogs.open(id, options?)` を使います（例: `'format'`、`'pageSetup'`）。Mac では `dialogs.open('functionArguments', { name?, category? })` でモードレスの関数ピッカーを開きます。`name` が関数を指定している場合、`category` は無視されます。

```ts
instance.dialogs.open('functionArguments')
instance.dialogs.open('functionArguments', { category: 'math' })
instance.dialogs.open('functionArguments', { name: 'SUM', category: 'text' }) // category は無視されます
```

書式コマンドは選択中のすべての範囲を対象にします。名前付きスタイルは、その `includedGroups` をすべての選択範囲に適用します。セルの書式設定ダイアログには下線の種類を選ぶ項目があります。書式を適用する前に、ポリシーの認可がすべての範囲を確認し、1 つでも拒否されると操作全体を中止します。セルの保護によって、書式が適用されるセルがさらに制限されることもあります。

リボンの自動調整コマンドは、選択中のすべての範囲を使います。各範囲はそれぞれの交差方向の範囲を保ちます。同じ行や列が複数の範囲に含まれる場合は、計測した最大のサイズを採用し、コマンド全体を 1 回の元に戻す単位にします。

`formatA1Cell(row, col, absolute?)` は、0 始まりの行と列をホストのラベル用に整形します。

```ts
import { formatA1Cell } from '@libraz/formulon-cell'

const label = formatA1Cell(3, 1) // B4
const pinned = formatA1Cell(3, 1, true) // $B$4
```

## セルとシートのレイアウト単位

`instance.measureColumnWidths()`、`measureRowHeights()`、自動調整の結果は CSS ピクセルです。列の計測では、フィルターとテーブル見出しのコントロールの幅も確保します。

リボンとワークブックのフォントサイズは活字のポイントで、変換式は `px = pt * 96 / 72` です。Formulon は行の高さをポイント、列幅を文字数で保持し、cell 層はエンジンとの境界で、ワークブックのプラットフォーム（`default` または `mac`）の列幅モデルを使って値を変換します。

ここでのピクセルはシート上の基準ピクセルです。画面上ではシートのズーム（10%〜400%）とプラットフォームの画面スケールが掛かります。詳しくは [プラットフォームと Mac UI](/ja/cell/platform#sheet-geometry) を参照してください。リボンの［行の高さ］と［列の幅］はポイントと文字数で指定します。

## CSV のインポートとエクスポート

`Sheet.exportCsv()` と `Sheet.importCsv()` は、1 つのシートで CSV テキストを書き出し、読み込みます。

```ts
const sheet = instance.workbook.sheet(0)
const csv = sheet.exportCsv({ locale: 'de-DE', delimiter: ';' })
sheet.importCsv(csv, { at: 'A1', locale: 'de-DE', delimiter: ';' })
```

`delimiter` には `,` または `;` を指定でき、既定は `,` です。

- エクスポートは `range` で別の範囲を指定しない限りシートの使用範囲を書き出し、ロケールの既定はワークブックのロケールです。地域向けの CSV ファイルにする場合はロケールを渡すと、数値と真偽値をそのロケールの形式で書き出します。
- インポートは `at` から、各フィールドを入力した場合と同じように、`locale` またはワークブックのロケールで読み込みます。
- `Sheet.importCsv()` はホストのコードなので、保護されたシートでもすべてのフィールドを書き込み、100,000 セルを超えると `limit-exceeded` を送出します。
- ユーザーのポリシーと保護で判定するインポートは `instance.importCsv(text, { at })` で、`ChangeBatchResult` を返し、拒否や 100,000 セルの超過は送出せずに `rejections` で通知します。

ユーザーが選択している範囲を書き出すには、`instance.selection.get().range` を `range` に渡します。

## 言語と文字列 {#i18n-controller}

```ts
try {
  instance.update({ locale: 'ja' })
} catch {
  showLanguageError()
}
instance.i18n.override('ja', {
  contextMenu: { copy: 'コピー' },
})
```

`instance.i18n.locale` は確定したロケール、`instance.i18n.strings` は解決済みのラベルです。

- `update({ locale })` が実行時に言語を変える方法で、ワークブックのプロファイルも同期し、変更が拒否されると `FormulonError` を送出して現在のロケールを保ちます。
- `i18n.override(locale, strings)` はロケールの辞書にラベルの上書きを重ねます。
- `i18n.on('change')` はロケールやラベルの変更をすべて通知します。

切り替え UI、数式の表記、編集中の内容の確定、拒否時の動作は [言語を切り替える](/ja/cell/language-switching) を、上書きと購読は [国際化](/ja/cell/i18n) を参照してください。

## テーマ {#theme-controller}

```ts
instance.update({ theme: 'paper' })
instance.update({ theme: 'ink' })
instance.update({ theme: 'contrast' })
instance.update({ theme: 'brand' }) // 独自のパレットをすべて定義する必要があります
```

組み込みテーマは `paper`、`ink`、`contrast` です。独自の名前を指定すると、`data-fc-theme` で絞り込んだホストの CSS ルールが使われます。独自テーマはパレットをすべて定義する必要があり、組み込みテーマを継承しません。トークンの上書きは [テーマ](/ja/cell/theming) を参照してください。

## グラフ {#charts}

formulon-cell はワークブックのセルからグラフの系列を読み取り、対応する種類のグラフを描画します。グラフの設定とデータ参照はワークブックに保存され、formulon-cell はブラウザー上の UI を提供します。実際に試すには、[スプレッドシートのデモ](/ja/cell/demo) を開き、`A1:C9` を選択して［挿入］リボンからグラフを選びます。データの配置、グラフの設定、実装上の制限は [グラフ](/ja/cell/charts) で説明します。

## 図形などの描画オブジェクト {#drawings}

`sheet.listDrawings()` は、シートの描画に含まれるすべてのオブジェクトを重なり順に返します。図形は `sheet.listShapes()`、`sheet.shape(ref)`、`sheet.addShape(spec)` で、画像とスライサーは `listPictures()`、`picture(ref)`、`addPicture()`、`listSlicers()`、`slicer(ref)`、`addSlicer()` で扱います。`Shape` は、エンジンの `Shape` と同名のメンバーを持ちます。`getProperties()` は図形固有のプロパティを返し、テキストフレームのキー `textAnchor`、`textAlign`、`textInsetLeftPt`、`textInsetTopPt`、`textInsetRightPt`、`textInsetBottomPt`、`fontSizePt`、`fontColor` も含みます。`getEffectiveStyle()` は、図形のスタイルをテーマで解決したうえで、実際に描かれる塗り、枠線、フォントスキーム、フォントの色、フォントサイズを返します。2 つのレコードは[図形](/ja/workbook/shapes)で説明します。

リボンから挿入した図形、テキストボックス、画像、グラフには、エンジンが付ける名前が使われます。名前は、ワークブックのプロファイルの言語での種類の呼び名と、オブジェクト ID から 1 を引いた番号です。長方形、テキストボックス、画像をこの順に挿入すると、`Rectangle 1`、`TextBox 2`、`Picture 3` になります。呼び名は UI の言語ではなくワークブックのプロファイルに従い、インクのオブジェクトにはエンジンの画像の名前が付きます。名前で描画オブジェクトを探すコードは、名前を決め打ちせず、オブジェクトから名前を読んでください（[既定の名前](/ja/workbook/shapes#既定の名前)）。

リボンから挿入した図形は、エンジンが付けるテーマのスタイル（アクセントの塗り、それより暗い枠線、明るい文字）で描かれ、そのまま保存されます。テキストボックスには、エンジンの白い塗りと灰色の枠線が使われます。ユーザーが設定した塗りや枠線は図形自身のものとして書き込まれ、その部分だけを置き換えます。解除すると、図形はスタイルの塗りや枠線に戻ります。

図形の文字は、図形の文字の垂直方向の位置、配置、余白に従って描かれ、フォントの色、サイズ、テーマのフォント（見出しまたは本文）は図形が使うものに従います。図形内で文字を編集するときも同じボックス、余白、垂直方向の位置、行の高さを使うため、編集の開始時と終了時で文字の位置は変わりません。

### 既知の制限 {#drawing-limitations}

- 図形の文字の垂直方向の位置が両端揃え（`just`）の場合は、上揃えで描かれます。
- 図形の文字の垂直方向の位置が均等割り付け（`dist`）の場合は、上揃えで描かれます。
- 図形の文字の配置が均等割り付け（`dist`）の場合は、左揃えで描かれます。
- 図形の文字の配置がタイ語の均等割り付け（`thaiDist`）の場合は、左揃えで描かれます。
- 図形の文字の配置が両端揃え（`just`）の場合は、左揃えで描かれます。
- 図形の文字の配置が下位の両端揃え（`justLow`）の場合は、左揃えで描かれます。
- 図形の行間は、1.2 em の固定の行の高さで描かれます。
- 図形の 2 段落目以降は、1 段落目の配置、サイズ、色で描かれます。

## 次に読むページ

- [フックとコンポーザブル](/ja/cell/hooks) — 選択範囲、編集の通知、言語設定を共有するコントロール。
- [言語を切り替える](/ja/cell/language-switching) — 切り替え UI、実行時のホスト API、ワークブックのプロファイル、数式、拒否される場合。
- [埋め込み](/ja/cell/embedding) — フル、最小、埋め込み向けの構成の選び方。
- [プラットフォームと Mac UI](/ja/cell/platform) — プラットフォームの解決、Mac のダイアログ、引数のヘルプ。
- [リボンツールバー](/ja/cell/toolbar) — インラインと独立したリボン、タブ構成、コマンドの実行。
- [セルの独自表示と数式ヒント](/ja/cell/custom-cells) — 表示フォーマッターと入力候補の名前。
- [React / Vue アダプター](/ja/cell/frameworks) — コンポーネントのプロパティ、イベント、フック、コンポーザブル。
- [ホスト統合](/ja/cell/host-integration) — ファイル、保存状態、印刷、ネイティブ連携。
- [拡張](/ja/cell/extensions) — 任意 UI の追加、置換、削除。
- [テーマ](/ja/cell/theming) — 組み込みテーマと CSS トークンの上書き。
- [国際化](/ja/cell/i18n) — ロケール辞書とラベルの上書き。
- [モーダルとダイアログ](/ja/cell/modals) — オーバーレイの配置とダイアログの開き方。
