---
title: formulon-cell のアップグレード
description: formulon-cell 0.16、0.15、0.14 からの移行に必要な変更です。描画オブジェクトの名前とスタイル、行の高さ、計算、型、エクスポート、ロケールの文字列、コマンド ID、アダプターを扱います。
---

# アップグレード

formulon-cell は 1.0 より前のため、マイナーリリースで API が互換性なく変わることがあります。破壊的変更は [CHANGELOG](https://github.com/libraz/formulon-cell/blob/main/packages/formulon-cell/CHANGELOG.md) に印が付いています。このページでは、ホスト側で何を書き換えるかの単位で整理します。

## 0.16 からの移行 {#from-0-16}

このリリースには `@libraz/formulon` 0.21 が必要です。挿入される図形、図形の名前、既定の行の高さについてのエンジン側の変更は[アップグレード](/ja/api/upgrading#moving-to-0-21)を参照してください。`@libraz/formulon-cell-react` と `@libraz/formulon-cell-vue` も同じバージョンでリリースされています。

1. `@libraz/formulon-cell` 0.17、使っているアダプター、`@libraz/formulon` 0.21 を指定します。
2. 既定の名前で描画オブジェクトを探しているコードを検索し、代わりにオブジェクトから名前を読むようにします。
3. テストを実行します。

### 描画オブジェクトの名前とスタイル {#drawings-0-17}

- リボンから挿入した図形、テキストボックス、画像、グラフには、エンジンの名前が付きます。名前は、ワークブックのプロファイルの言語での種類の呼び名と、オブジェクト ID から 1 を引いた番号です。そのため、長方形、テキストボックス、画像をこの順に挿入すると `Rectangle 1`、`TextBox 2`、`Picture 3` になります。以前は、種類ごとに UI の言語で別々に番号が振られていました。インクのオブジェクトにはエンジンの画像の名前が付きます。
- リボンから挿入した図形は、コンポーネントが書き込んだ色ではなく、エンジンが付けるテーマのスタイルで描かれ、そのまま保存されます。テキストボックスには、エンジンの白い塗りと灰色の枠線が使われます。ユーザーが設定した塗りや枠線は図形自身のものとして書き込まれ、その部分だけを置き換えます。解除すると、図形はスタイルの塗りや枠線に戻ります。
- 図形の文字は、図形の文字の垂直方向の位置、配置、余白に従って描かれ、フォントの色、サイズ、テーマのフォントも図形が使うものに従います。以前は、本文フォントの 11 pt で左上に描かれていました。まだ描かれないものは[図形などの描画オブジェクト](/ja/cell/api#drawings)にあります。

### 行の高さ {#row-heights-0-17}

行ごとの高さを持たない行には、エンジンの表示上の既定の行の高さが使われます。既定で行を非表示にするシートだけのワークブックは、プラットフォームの既定の 20 px ではなく、標準フォントの高さ（日本語の Windows プロファイルでは 25 px）で行を表示します。

### 追加 {#added-0-17}

- ワークブックのファサードの `Shape.getEffectiveStyle()` は、図形のスタイルをテーマで解決したうえで、実際に描かれる塗り、枠線、フォントスキーム、フォントの色、フォントサイズを返します。
- `Shape.getProperties()` は、エンジンのテキストフレームのキー `textAnchor`、`textAlign`、`textInsetLeftPt`、`textInsetTopPt`、`textInsetRightPt`、`textInsetBottomPt`、`fontSizePt`、`fontColor` を返します。

## 0.15 からの移行 {#from-0-15}

このリリースには `@libraz/formulon` 0.20 が必要です。循環参照、編集エラー、再計算についてのエンジン側の変更は[アップグレード](/ja/api/upgrading#moving-to-0-20)を参照してください。`@libraz/formulon-cell-react` と `@libraz/formulon-cell-vue` も同じバージョンでリリースされています。

1. `@libraz/formulon-cell` 0.16、使っているアダプター、`@libraz/formulon` 0.20 を指定します。
2. TypeScript コンパイラを実行し、[型の変更](#changed-types-0-16)に挙げた値を `undefined` と比較している箇所を検索します。
3. 書き込みの後にセルを読み直したり `recalc()` を呼んだりしている `cell` リスナーと、反復計算が有効なワークブックで `recalc()` を繰り返し呼んでいる箇所を確認します。
4. テストを実行します。

### 計算とイベント {#calc-events-0-16}

- ユーザー操作、`applyChanges()` の呼び出し、`workbook.batch()` は、それぞれ最後の書き込みの後に 1 回だけ計算します。何も書き込まないまとまりは計算しません。
- まとまりの中の書き込みに対する `cell` イベントは、その計算の後に、計算済みの値を持って、同じ数と順序で届きます。数式の結果を見るためにセルを読み直したり `recalc()` を呼んだりしていたリスナーは、その処理を省けます。
- 反復計算が無効の場合、循環参照のセルとそれを読む数式は、`#REF!` ではなく前の値（なければ 0）を保ちます。有効な場合は、`workbook.recalc()` を呼ぶたびに各循環が 1 ステップ進みます。表示の更新のためではなく、1 ステップごとに 1 回呼んでください。
- 書き込み後の計算が失敗しても、書き込みは残ります。`Workbook` や `Sheet` のセッターは、context に `edit=applied` を含む `FormulonError` を投げます。`applyChanges()` とグリッドでの編集は `status: 'applied'` を返します。編集が残ったかどうかは書き込みそのものの結果で判断します。`source: 'engine'` の `error` イベントは計算の失敗を通知するもので、ロールバック中の修復計算が失敗した場合は、拒否されたまとまりと一緒に届くこともあります。書き込みの約束事は [API 一覧](/ja/cell/api)にあります。

### 行の高さ {#row-heights-0-16}

既定の行の高さを宣言していない読み込み済みシートは、プロファイルの標準フォントの高さで描画されます。英語の Windows プロファイルでは 20 px、日本語では 25 px です。これまではどの言語でも約 19.4 px でした。新規ワークブックは高さを宣言しているため変わりません。Mac プロファイルでは、組み込みの高さの表にある標準フォントは高さを保ち、それ以外の標準フォントは 102/7 pt ではなくエンジンの既定の行の高さになります。レイアウトを固定するには、`sheet.updateFormatDefaults({ defaultRowHeightPt })` で高さを宣言してください。

### 型の変更 {#changed-types-0-16}

| 0.15 | 0.16 |
| --- | --- |
| `ExtensionContext.resolve(id)` は、読み込まれていない拡張に `undefined` を返す | `null` を返す |
| `printerProfilesFromHostDevices(devices)` は、一覧が `undefined` なら `undefined` を返す | 一覧は必須で、結果は常に一覧。呼ぶ前に一覧がないケースを確認する |

### 追加 {#added-0-16}

- `Workbook` にホスト関数を登録できます。`addHostFunction()`、`removeHostFunction()`、`clearHostFunctions()`、`getHostFunction()`、`listHostFunctions()`、`hasPendingHostCalls()` です。[ホスト関数](/ja/cell/custom-cells#host-functions)を参照してください。数式エディターは、入力候補と引数のヘルプにホスト関数を表示します。
- ルートのエントリーポイントは、エンジンのホスト関数の型を再エクスポートします。型のみのため、`HostFunctionMode` の実行時の値は `@libraz/formulon` から取得してください。
- `selection.set()`、`selection.extend()`、`viewport.scrollTo()` は、選択中のグラフ、図形、画像の選択を解除します。
- ホストが渡したワークブックを破棄した後でも、インスタンスを破棄したり、次のワークブックを渡したりできます。[インストール](/ja/cell/install#host-sizing)を参照してください。

## 0.14 からの移行

このリリースには `@libraz/formulon` 0.19 が必要です。エンジン側の変更は[アップグレード](/ja/api/upgrading)を参照してください。ルートのエントリーポイントがエクスポートするのは、`mount()`、`Workbook` と `Sheet` のファサード、ポリシーのヘルパーと、それらのシグネチャが使う型です。それ以外はサブパスへ移るか、内部実装になりました。

エンジンのレコードを読むコードは、エンジンのモデルに合わせます。

- フォントの `size` は `sizePt` です。塗りつぶしの `fg`、`bg`、`fgArgb`、`bgArgb` は `foreground` と `background` になりました。色は塗りつぶしでも罫線の各辺でも、`ColorSpec` と `colorArgb` に代わって `Color`（`kind: ColorKind`、`argb`、`theme`、`tint`、`indexed`）です。
- 以前 `-1` や `''` で表していた「値なし」は `null` です。タイトルのないグラフは `null` を返し、`ChartTitleKind` に `None` はありません。
- 次の列挙型は数値が変わったので、`@libraz/formulon` の名前付きのメンバーと比べます。`PivotSortOrder`（`Manual` が 2 から 0、`Descending` が 0 から 2）、`Default`（0）が加わった `AnchorKind` と `AnchorEditAs`、`Absent` がなくなった `ChartAxisCrosses`、`None` がなくなった `ChartLegendPosition`、`Unknown` がなくなった `WorkbookFormat` です。
- 置き換えられた列挙型: 条件付き書式の `cellIs` ルール、入力規則、カスタムフィルターでは `FilterOperator` に代わって `ComparisonOperator` を使います。`ChartBlanksAs` と `SparklineEmptyCells` は `BlanksAs`、`PivotDateGrouping` はビットフラグの `PivotDatePeriod`、`PivotFilterType` は `PivotFilterKind` になりました。
- 名前が変わったメンバー: `PivotAxis.Col` は `Column`、`PivotCellKind.ColLabel` と `ColSubtotal` は `ColumnLabel` と `ColumnSubtotal` です。`PivotShowValuesAs.PercentOfCol`、`RunningTotalInCol`、`PercentOfParentCol` は末尾が `Column` になり、`ChartPlotType.Chartex` は `Extended` です。
- 条件付き書式を読むとエンジンのルールのレコードが返り、数式のオペランドは `=` で始まります。以前の形と比べている箇所では `=` を取り除きます。

1. `@libraz/formulon-cell`、使っているアダプター、`@libraz/formulon` を新しいバージョンに固定します。`zustand` は peer ではなく formulon-cell の依存になったので、ホスト自身が使っていなければ依存から外します。
2. TypeScript のコンパイラーを実行します。削除されたエクスポート、削除された `Strings` のキー、名前の変わったオプションはコンパイルエラーになります。
3. [コマンド ID](#command-ids) に挙げた ID を検索します。文字列の ID はコンパイラーでは検査されません。
4. テストを実行します。

### マウントとインスタンス {#mount}

| 0.14 | 現在 |
| --- | --- |
| `Spreadsheet.mount(host, { workbook: handle, features, toolbar: true })` | `mount(host, { workbook, ui: { profile, features }, toolbar: ribbon() })` |
| `presets.standard()` | `ui: { profile: 'standard' }`。プロファイルの機能スイッチを読むには `/extensions` の `resolveSpreadsheetUiOptions({ profile: 'standard' }).features` を使います |
| `await WorkbookHandle.createDefault({ preferStub: true })` / `await WorkbookHandle.loadBytes(bytes)` | `await Workbook.createDefault({ engine: 'stub' })` / `await Workbook.load(bytes)`。どちらも以前と同じく `Promise` を返します。セルとシートのメソッドは `workbook.sheet(ref)` にあります。エンジンが代替に切り替わることはないので、`onFallback` はなくなりました。`isUsingStub()` は `workbook.engine === 'stub'` です。エンジンがすべての機能を備えるため、`handle.capabilities` と `EngineCapabilities` はなくなりました。スタブエンジンにないメンバーは、`StatusCode.NotImplemented` の `FormulonError` を投げます |
| `handle.setCalcMode(mode)` / `setIterative(...)` | `workbook.setCalcMode(mode)` / `updateIterative({ enabled, maxIterations, maxChange })` |
| `handle.version` | `workbook.engineVersion`。ワークブックが動いている計算エンジンのバージョンです。スタブエンジンは `'stub'` を返します |
| `{ kind: 'number', value }` を返していた `handle.getValue({ sheet, row, col })` | `workbook.sheet(ref).getValue('A1')`。値をそのまま返します。空白のセルは `null`、数値、真偽値、文字列はその値、エラー値は `ExcelError` です。種類付きの `{ kind: ValueKind.Number, number }` の形は `getTypedValue('A1')` で受け取ります |
| `handle.evaluateFormulaArray(...)` とその `EvalArrayResult` | 種類付きの `Value` の行は `sheet.evaluateTypedFormulaArray(at, formula)`、値そのものの行は `sheet.evaluateFormulaArray(at, formula)` で受け取ります。後者では範囲内の空白セルは `0` になります。結果が単一の値なら 1 行 1 値です。解析できない数式は `FormulonError` を投げます |
| `handle.spreadsheetProfileId()`（`'windows-en_US'`、`'mac-ja_JP'`） | `workbook.getProfileId()`。エンジンの ID（`'win-365-en_US'`、`'mac-365-ja_JP'`）を返します。`id.startsWith('windows-')` のような判定は `id.startsWith('win-')` にします。`startsWith('mac-')` はそのまま使えます |
| 取得できないと `null` を返し、`dateOrder` が `'mdy'`、`'ymd'`、`'dmy'` だった `handle.localeFacts()` | `workbook.getLocaleFacts()`。失敗すると例外を投げます。`dateOrder` はエンジンの数値で、`0` が月日年、`1` が年月日、`2` が日月年です |
| `localizeFormulaText(formula, profile)` | `workbook.localizeFormula(formula)`。ワークブック自身のプロファイルを使い、別のプロファイルは指定できません。エンジンが数式をローカライズできないときは例外を投げます |
| `handle.getFormulaForDisplay(formula)` | `workbook.localizeFormula(formula)`。`localizeFormulaText` と同じです |
| `handle.spillInfo(sheet, row, col)`（`{ anchorRow, anchorCol, rows, cols }`） | `sheet.getSpill(row, col)`。`range` がスピルの範囲、`anchor` が数式のあるセルです。`#SPILL!` になったアンカーでは `blocked: true` になり、範囲は埋めようとした矩形、`cause` はその原因です |
| `handle.cells(sheet)`。値のあるセルごとに `{ addr, value, formula }` を返しました | `sheet.listCells(range?)`。`range` 内の値のあるセルごとに `{ row, col, formula, value, kind }` を返します。`range` を省略すると使用範囲が対象です。`value` はネイティブの値、`kind` はその `ValueKind` です |
| `handle.precedents(addr, depth)` / `handle.dependents(addr, depth)`。使えないときは `null` | `sheet.getPrecedents(at, depth)` / `sheet.getDependents(at, depth)`。A1 形式のアドレスか `(row, col, depth)` を渡します。どちらも他のシートのセルを含む `{ sheet, row, col }` の配列を返し、無効なセルでは例外を投げます。`depth` の既定値は 1、上限は 32 です |
| `handle.save()`（バイト列）/ `handle.saveWithDiagnostics('xlsb')`（`{ bytes, diagnostics }`） | `workbook.save({ format: 'xlsb' })`。`{ bytes, format, losses }` を返します。`format` の既定は読み込んだときの形式で、`diagnostics` は `losses` になりました |
| `insertRows(store, wb, history, atRow, count)`。`insertColumns` も同様 | `sheet.insertRows(first, last)`。0 始まりの閉区間で指定し、A1 形式なら `sheet.insertRows('3:5')` です。行 3 に 3 行を挿入していた `insertRows(…, 2, 3)` は `sheet.insertRows(2, 4)` になります |
| ピクセル単位で真偽値を返していた `handle.setColumnWidth(sheet, first, last, px)` / `setRowHeight(sheet, row, px)` | `sheet.setColumnWidth(first, last, chars)` または `setColumnWidth('B:D', chars)` は、保存される文字数単位の幅（0〜255）を受け取ります。`sheet.setRowHeight(first, last, pt)` はポイント単位（0〜409）です。どちらも失敗すると例外を投げます。`instance.measureColumnWidths` のピクセル幅は `sheet.convertColumnPtToChars(px * 0.75)` で変換します |
| `defaultRowHeight` と `defaultColWidth` がピクセル単位だった `handle.getSheetDefaultLayoutPx(sheet)` | `workbook.sheet(ref).getFormatDefaults()`。`effectiveDefaultRowHeightPt` はポイント単位、`effectiveDefaultColumnWidthChars` は文字数単位です。1 行の高さは `getRowHeightPt(row)` で読みます |
| セルに表示形式を付けるための `handle.getCellXfIndex` / `getCellXf` / `addNumFmtCode` / `addXfRecord` / `setCellXfIndex` | `workbook.sheet(ref).updateCellFormat('B12', { numberFormat: '0.0%' })`。A1 形式のセルか範囲を受け取ります |
| `instance.setTheme('ink')` などの `set*` メソッド | `instance.update({ theme: 'ink' })`。キーは `policy`、`viewport`、`contextMenu`、`overlays`、`ui`、`extensions`、`locale`、`theme`、`toolbar`、`workbook`、`uploadStatus`、`macroRecording` です。`setFeatures` は `ui.features`、`setPrinterProfiles` / `setPrinterProfileId` は `host.printerProfiles` / `host.printerProfileId` です。`setPolicy()`、`setUi()`、`setExtensions(undefined)` のように `undefined` で元に戻していた呼び出しは `update({ policy: null })` にします。どのキーも同様で、`null` は既定（`theme` は `'paper'`、`locale` は `'en'`、`toolbar` はなし、`viewport` は制限なし）に戻し、`undefined` はそのキーを変えません。`update({ workbook: null })` は例外を投げます |
| `instance.openFormatDialog()` などの `open*` メソッド、`closeFindReplace`、`closeWatchWindow`、`toggleWatchWindow` | `instance.dialogs.open(id)` / `dialogs.close(id)`。ID はメソッド名から `open` と `Dialog` を除いたもので、`'format'`、`'dataValidation'`、`'pivotTable'` のようになります。メソッドの引数はオプションになり、`openFormatDialog('font')` は `dialogs.open('format', { tab: 'font' })`、`openPivotFieldList(sheet, index)` は `dialogs.open('pivotFieldList', { sheet, pivotIndex: index })` です。ほかの位置引数も同じ名前のオプションのキーになります。`openFindReplace('replace')` は `{ tab: 'replace' }` で、`pageSetup` と `chartSettings` も同様です。`openFilterDropdown(range, col)` は `{ range, col }`、`openFunctionArguments(name, { category })` は `{ name, category }`、`openPivotTableDialog({ placement })` は `{ placement }` です。`openChartSettings`、`openPivotFieldList`、`openActivePivotFieldList` は開いたかどうかを返していましたが、`dialogs.open` は何も返しません。`'unsupported-platform'`、`'feature-disabled'`、`'policy-denied'`、`'protected'` のときは例外を投げ、開く対象のグラフやピボットテーブルがないときは何もしません。事前に確かめるには `dialogs.canOpen(id)` を使います |
| `instance.followActiveHyperlink()` | `instance.commands.execute('openHyperlink')` |
| `instance.pasteSpecial`、`undo`、`redo`、`recalc`、`locale`、`use`、`remove`、`off` | `clipboard.pasteSpecial(options)`、`history.undo()`、`history.redo()`、`workbook.recalc()`、`i18n.locale`、`extensions.add`、`extensions.remove`、`on` が返す解除関数。`pasteSpecial` は `ChangeBatchResult` を返すので、`if (clipboard.pasteSpecial(options))` は `clipboard.pasteSpecial(options).status === 'applied'` にします |
| `toggleSheetProtection`、`setSheetProtected`、`isSheetProtected` | `Sheet.protect`、`Sheet.unprotect`、`Sheet.getSheetProtection` |
| `addSlicer`、`removeSlicer` | `Sheet.addSlicer`、`Sheet.removeDrawing` |
| `tracePrecedents`、`traceDependents`、`clearTraces` | `instance.audit.tracePrecedents(at)`、`audit.traceDependents(at)`、`audit.clear()`。トレースのメソッドは、トレースの起点にする A1 形式のアドレスを受け取ります |
| `instance.commands.canSelect()` / `canCopy()` / `canExecute(intent)` | `commands.can({ kind: 'select' })`、`{ kind: 'copy' }`、`{ kind: 'edit', operation, at }` |
| `setLocale(tag)` と、`default` プラットフォームでマウント時に渡した `locale: tag`。`de-Latn-DE`、`de-brand`、`zh-Hant` のようにスクリプト付きのタグや独自のタグでは、その言語の数式プロファイルが選ばれませんでした | `update({ locale: tag })` と `locale: tag` は、タグの言語のプロファイルを選びます。`de-Latn-DE` と `de-brand` はドイツ語、`zh-Hant` は繁体字中国語です。数式のプロファイルを動かさずに UI の文言を変える場合は、`locale` はそのままにして、`strings` か `i18n.override` で文言を渡します |
| `on('themeChange' \| 'localeChange')` | `on('update')`。UI での変更なら `source` が `'user'` になります |
| `on('changeBatch')`、`on('cellChange', ({ addr, value, formula }) => …)`、`on('workbookChange')` | `on('change')`、`on('cell', ({ sheet, at, value }) => …)`、`on('workbook')`。セルのイベントは数式を持たなくなったので、`instance.workbook.sheet(e.sheet).getFormula(e.at.row, e.at.col)` で読みます（定数なら `null`） |
| `on('selectionChange', ({ active, range }) => …)` | `selection.on('change', ({ sheet, active, range }) => …)`。`active` は `{ row, col }`、`range` は `{ firstRow, firstCol, lastRow, lastCol }` です |
| `ui: { profile: 'excel365' }` | `ui: { profile: 'full' }`。`'full'` が既定なので、`profile` を省いてもかまいません |
| マウント要素への `host.focus()`、または `document.activeElement === host` | `instance.focus()`。シートにフォーカスがあるかは `document.activeElement` を `host.querySelector('.fc-host__grid')` と比べて調べます。スプレッドシート内のどこかにあるかは `host.contains(document.activeElement)` で調べます |
| リボンのための `ui: { profile: 'full' }` や `ui: { features: { ribbon: true } }`、`ui: { features: { ribbon: false } }`、`resolveSpreadsheetUiOptions()` の戻り値の `ribbon` | リボンは `@libraz/formulon-cell/toolbar` の `toolbar: ribbon()` でマウントします。リボンが不要なら `toolbar` を省きます。`ui` のプロファイルやスイッチではリボンはマウントされません |
| オプションの `getWorkbookName`、`printerProfiles`、`printerProfileId`、`refreshPrinterProfiles`、`captureScreenClip`、`getFunctionArgumentHelp` | `host: { workbookName, printerProfiles, printerProfileId, refreshPrinterProfiles, captureScreenClip, functionArgumentHelp }`。`workbookName` と `refreshPrinterProfiles` は、返すものがないとき `undefined` ではなく `null` を返します |
| `instance.toolbar.setActiveTab(tab)`、`setDisplayMode`、`setFormulaBarVisible`、`setBackstageOpen`、対応する `get*()` メソッド、`applyCommand(id)` | `instance.toolbar.update({ activeTab, displayMode, formulaBarVisible, backstageOpen })`、同じ名前のプロパティ、`execute(id)` |
| `Spreadsheet.mountToolbar(el, instanceRef, options)` | `@libraz/formulon-cell/toolbar` の `await mountToolbar(el, spreadsheet, options)` |
| `importCSV(store, wb, text, anchor)` | `instance.importCsv(text, { at })` |
| `exportCSV(state)` | `sheet.exportCsv({ range: instance.selection.get().range })` |
| `findAll(state, opts)` / `replaceAll(...)` | `sheet.findAll({ query, ... })` / `sheet.replaceAll({ query, replacement })`。ウォッチのヘルパーは `instance.watches` です |
| マウントオプションの `functions` と `formula.evaluate` | ワークブックの LAMBDA 定義名。セルエディター向けの呼び出しの説明は `formulaHints` で渡します |

`SpreadsheetInstance` は `mount()` が返すクラスです。

- `instance.store`、`instance.formula`、`instance.features` に代わるものはインスタンスにはありません。プロファイルの機能スイッチは `/extensions` の `resolveSpreadsheetUiOptions` で解決します。
- `instance.toolbar` は `InstanceRibbon`（`activeTab`、`update`、`execute`、`focusActiveTab`、`on('change')`）を返します。
- `refreshPrinterProfiles()` は、プロファイルの一覧が一度も渡されていないとき `undefined` ではなく `null` で解決します。
- `formatPainter` と `borderDraw` は、機能が無効なとき `undefined` ではなく `null` です。

`CellRegistry` は `instance.cells` に置き換わりました。`registerFormatter`、`unregisterFormatter`、`resolveDisplay`、`formatterIds`、`subscribe` はそれぞれ `add`、`remove`、`get`、`list`、`on('change')` になり、フォーマッターは `CellFormatter` です。

`instance.history` は `clear` を残します。`canUndo`、`canRedo`、`canRepeat` は読み取り専用のプロパティで、`undo()` と `redo()` は戻り値なしです。`repeatLast()` は `repeat()`、`subscribe` は `on('change')` になりました。ほかのメンバーは削除されています。

`ExtensionContext` は `workbook`、`spreadsheet`（`ExtensionSpreadsheet`）、`I18n` ビューの `i18n` を持ちます。`store`、`history`、`getWb`、`onWorkbookChange`、`ExtensionHandle.rebindWorkbook` は削除されました。

`SpreadsheetUiOptions` には `theme`（`theme` オプションを使います）と `advancedFeatures` がありません。そのスイッチは `features` に入りました。

### ビューポート {#viewport}

`viewport` オプションと `update({ viewport })` は、`ViewportOptions` に代わって `ViewportConfig` を受け取ります。形は `{ mode: 'auto' }` か `{ mode: 'fixed', range }` で、`range` は A1 形式の範囲です。`ViewportOptions` はルートのエントリーポイントから削除されました。

どちらのモードも `selectable`、`tabNavigation`、`tabBoundary` を受け付けます。`'auto'` モードでは、Tab のオプションは `selectable` と組み合わせたときだけ働きます。

`tabBoundary` を指定しない場合、グリッドがスプレッドシートの唯一の領域なら `'leave'` になります。グリッドだけのスプレッドシートで、ビューポートの端で Tab がグリッドにとどまることを前提にしていたなら、`tabBoundary: 'stop'` を指定します。

| 0.14 | 現在 |
| --- | --- |
| `viewport: { range: { sheet: 0, r0: 0, c0: 0, r1: 19, c1: 7 }, tabNavigation: 'editable' }` | `viewport: { mode: 'fixed', range: 'A1:H20', tabNavigation: 'editable' }` |
| `range` のない `viewport: { selectable }` | `viewport: { mode: 'auto', selectable }` |
| `selectable: [{ sheet: 0, r0: 1, c0: 1, r1: 10, c1: 1 }]` | `selectable: ['B2:B11']` |
| `selectable: (addr) => …` | `selectable: ({ addr }) => …`。`policy.editable` の判定関数と同じコンテキストを受け取ります |
| `autoExpand` | 削除します。ナビゲーションには影響せず、`range` と組み合わせるとマウントが例外を投げるだけでした |
| `instance.setViewportOptions(options)` | `instance.update({ viewport })`。`update({ viewport: null })` で制限を外します |

### キーボード {#keyboard}

キーボードフォーカスを受けるのは、`mount` に渡した要素ではなくシートのグリッドで、グリッドがシートの唯一の Tab ストップです。マウント要素はフォーカスを受けなくなり、グリッドのキー操作はグリッドの中で押したキーにだけ働きます。グリッドにフォーカスを移すには `instance.focus()` を呼びます。

Watch Window とピボットテーブルのフィールドリストで `Escape` を押すと、どちらのプラットフォームでもフォーカスはシートに移り、ペインは開いたままです。ペインは閉じるボタンで閉じます。ホストのコードからは `dialogs.close('watchWindow')` か `dialogs.close('pivotFieldList')` で閉じます。

モーダルダイアログの中で押したキーは、ダイアログの外へバブリングしなくなりました。`document` や `window` のバブリングフェーズの `keydown` リスナーでこれらのキーを扱っていたホストのショートカットは、キャプチャフェーズ（`addEventListener('keydown', fn, true)`）で登録すれば、引き続きキーを受け取れます。[ダイアログの動作](/ja/cell/modals#dialog-behavior) を参照してください。

### セル書き込みの結果 {#change-batch-result}

セルを書き込むバッチは、どれも 1 つの `ChangeBatchResult` を返します。バッチはすべて適用されるか、何も適用されないかのどちらかです。

| フィールド | 内容 |
| --- | --- |
| `status` | `'applied'` か `'refused'` |
| `applied` | 内容が変わったセルの `{ sheet, at }` の一覧 |
| `range` | バッチが書き込んだ矩形 |
| `rejections` | バッチを拒否した 1 件の `BatchRejection { sheet, at, code, reason }` |

`applyChanges(changes, options)` について:

- `{ addr, ... }` に代わって `CellChange` の項目を受け取ります。形は `{ sheet?, at, input }` か `{ sheet?, at, value, formula? }` です。
- `at` は A1 形式のアドレスか `{ row, col }` のセルアドレスです。`sheet` はシートの番号、名前、`Sheet` のどれかで、省略するとアクティブなシートになります。
- `value` はエンジンの `Value` です。`{ kind: 'number', value: 42 }` は、`@libraz/formulon` の `ValueKind` を使って `{ kind: ValueKind.Number, number: 42 }` と書きます。
- オプションの引数は必須になり、省略したときと同じ動作は `{ history: 'reset' }` です。
- ホストが渡す `origin` は `'host:my-import'` のように `host:` で始めます。
- 1 件でも拒否された変更があれば何も書き込みません。履歴モードが `'reset'` の場合も含め、操作ポリシーとシートの保護で判定します。
- 判定を通さない書き込みには、`Sheet` のセッターと `Sheet.importCsv` を使います。

結果とポリシーのそのほかの変更:

- `importCSV`、`applyPasteSpecial`、`SpreadsheetInstance.pasteSpecial`、`clipboard.pasteSpecial` は `ChangeBatchResult` を返します。`ImportResult` と `PasteSpecialResult` は削除されました。
- `'noop'` のステータスはなくなりました。何も変えないバッチは、空の `applied` を持つ `'applied'` です。
- `'rejected'` は `'refused'`、`rejected` は `rejections` になり、`revision` は結果ではなくインスタンスから読みます。
- 権限のコード `'unsupported'` は `'effectTooLarge'` になりました。範囲や結合セルが大きすぎて判定できないバッチや操作は、このコードで拒否されます。
- `InteractionPolicy.batchDenied`、`BatchDeniedMode`、`moveCells` の操作は削除されました。
- バッチは最初に拒否されたセルで拒否されます。切り取り、ドラッグでの移動、コピーしたセルの挿入は、それぞれが行う貼り付けと挿入として判定します。
- `batchDenied: 'reject'` は削除します。`'skipIneligible'` に代わるものはないので、適用できるセルだけを別の `applyChanges` のバッチで適用します。
- `moveCells` に付けていた制限は、`paste` と挿入の操作に付けます。
- `RecalcEvent.dirty` は `ChangedCell` の一覧である `RecalcEvent.cells` になりました。`BatchRejection.addr` は `sheet` と `at` に分かれ、`reason` は常に設定されます。

### 削除されたエクスポート {#removed-exports}

ルートのエントリーポイントから削除されたもの:

| 削除されたもの | 代わりに使うもの |
| --- | --- |
| レガシーのマウント | `mount()` と `SpreadsheetInstance`。イベントは `on('change' \| 'cell' \| 'workbook' \| 'recalc' \| 'update' \| 'error')`、`selection.on('change')`、`i18n.on('change')` |
| `WorkbookHandle` とエンジン層のヘルパー、レコード | `Workbook` と `Sheet` のファサード。エンジンの型は `@libraz/formulon` から読み込みます |
| UI ストアとその変更関数 | ありません。インスタンスの API で同じ状態を読み書きします |
| CSV ヘルパー | `Sheet.importCsv` / `Sheet.exportCsv`。権限の判定を通す取り込みは `instance.importCsv` |
| ユーザー定義関数のレジストリの型 | ワークブックの LAMBDA 定義名。セルエディターのヒントは `formulaHints` |
| セッション内だけのシートビュー、エラーインジケーターのヘルパー、互換性レポートの生成関数、セッション内のスライサー・グラフ・テーブル | エンジンが持つ `Sheet.addSlicer`、`Sheet.addChart`、`Sheet.addTable` |
| 操作と履歴の内部実装 | `applyChanges`、`commands.can` / `commands.execute`、`instance.history` |
| ストアと `WorkbookHandle` を受け取っていたコマンドのヘルパー | `commands.execute`、`dialogs.open`、`Workbook` / `Sheet` のファサード、`audit`、`watches`、`Sheet.findAll` / `replaceAll` |
| リボン、ダイアログ、エディターの内部実装 | `ribbon()` と `mountToolbar`。公開されているリボンの部品は `@libraz/formulon-cell/toolbar`、ロケールの辞書（`de`、`en`、`fr`、`ja`、`ko`、`th`、`zh`）は `@libraz/formulon-cell/i18n/<locale>` にあります |

これらのグループに含まれる個々のエクスポートは、次のように置き換えます。

| 削除されたもの | 代わりに使うもの |
| --- | --- |
| `suggestFunctions(text, caret, max)` | `workbook.suggestFunctions(text, caret, { max })?.names` |
| `findActiveSignature(text, caret, { listSeparator })` | `workbook.functionCallAt(text, caret)`。`argIndex` が以前の `activeArgIndex` にあたり、区切り文字はワークブックから読み取ります |
| `FUNCTION_SIGNATURES[name]`、`FUNCTION_DESCRIPTIONS[name]` | `workbook.describeFunction(name)?.args`、`workbook.describeFunction(name)?.description` |
| これらのヘルパーの `names` と `getCustomFunctionArgs` 引数 | なし。ワークブック自身の LAMBDA の名前が候補になり、`{ sheet }` でシートの名前が加わります。[ワークブックの関数ヘルプ](/ja/cell/custom-cells#function-help) を参照 |
| `formatCell(value)` | `sheet.getDisplayText('A1').text` または `getDisplayText(row, col)`。グリッドに表示される文字列で、標準の書式も含みます |
| `mutators.setActive`、`mutators.setRange` | `instance.selection.set(ref)` |
| `mutators.extendRangeTo(store, addr)` | `instance.selection.extend(ref)`。選択範囲をアンカーから `ref` まで広げます。範囲を一度に選ぶ場合は `selection.set('B2:D8')` を使います |
| `getPageSetup(state, sheet)` | `workbook.sheet(ref).getPageSetup()` |
| `createSpreadsheetStore` | なし。インスタンスの API で同じ状態を読み書きします |
| `Addr` | なし。`{ row, col }`（必要なら `sheet` も）をそのまま使います。インスタンスの API は A1 形式の文字列を受け取ります |

<details>
<summary>レガシーのマウント: 14 件</summary>

`CellChangeEvent`, `DefaultDynamicDropdownsOptions`, `LocaleChangeEvent`, `MountOptions`, `SelectionChangeEvent`, `Spreadsheet`, `SpreadsheetEventHandler`, `SpreadsheetEventName`, `SpreadsheetEvents`, `ThemeChangeEvent`, `ToolbarInstance`, `ToolbarInstanceRef`, `WorkbookChangeEvent`, `createDefaultDynamicDropdownsCtx`

</details>

<details>
<summary>`WorkbookHandle` とエンジン層のヘルパー、レコード: 65 件</summary>

`Addr`, `CellPatch`, `CellPatchAtomicResult`, `CellSnapshot`, `CellValue`, `ChangeListener`, `EngineCapabilities`, `FileLossEntry`, `FileLossId`, `FileLossPhase`, `FunctionMetadataResult`, `LOCALE_TAGS`, `LoadDiagnostics`, `LoadOptions`, `PIVOT_SHOW_AS_BASE_NEXT`, `PIVOT_SHOW_AS_BASE_PREVIOUS`, `PhoneticProperties`, `PhoneticRun`, `PivotAggregation`, `PivotAxis`, `PivotCalendar`, `PivotCell`, `PivotDataFieldSpec`, `PivotDateGrouping`, `PivotFieldSpec`, `PivotFilterSpec`, `PivotFilterType`, `PivotFilterValueKind`, `PivotLayoutResult`, `PivotShowValuesAs`, `PivotSortOrder`, `PivotTableSummary`, `Range`, `SaveDiagnostics`, `SheetVisibility`, `SpreadsheetCompatibilityId`, `SpreadsheetCompatibilityItem`, `SpreadsheetCompatibilityStatus`, `SpreadsheetCompatibilitySummary`, `SpreadsheetProfileId`, `WORKBOOK_OBJECT_KINDS`, `WorkbookHandle`, `WorkbookHandlePivotMethods`, `WorkbookObjectKind`, `WorkbookObjectRecord`, `WorkbookSaveOptions`, `classifyWorkbookObjectPath`, `fileLossEntries`, `formatCell`, `hasLoadLosses`, `hydrateTableOverlaysFromEngine`, `isSpreadsheetFeatureAvailable`, `isSpreadsheetFeatureWritable`, `isUsingStub`, `listWorkbookObjects`, `spreadsheetCompatibilityItem`, `spreadsheetCompatibilityStatus`, `summarizePivotTables`, `summarizeSpreadsheetCompatibility`, `tableOverlaysFromEngine`, `workbookObjectExtension`, `workbookObjectKindCounts`, `workbookObjectKindLabel`, `workbookObjectName`, `workbookObjectsByKind`

</details>

<details>
<summary>UI ストアとその変更関数: 51 件</summary>

`CellAlign`, `CellBorderSide`, `CellBorderStyle`, `CellBorders`, `CellFormat`, `CellGradientFill`, `CellGradientStop`, `CellVAlign`, `CellValidation`, `ChartsSlice`, `ConditionalIconRef`, `ConditionalIconSet`, `ConditionalRule`, `ConditionalScalePoint`, `ConditionalSlice`, `CustomCellStyle`, `ErrorIndicatorSlice`, `FormatSlice`, `MergesSlice`, `NegativeStyle`, `NumFmt`, `PageMargins`, `PageOrientation`, `PageSetup`, `PageSetupSlice`, `PaperSize`, `ProtectionSlice`, `SessionChart`, `SessionChartKind`, `SessionChartUnsupportedReason`, `SlicerNativeSettings`, `SlicerSpec`, `SlicersSlice`, `Sparkline`, `SparklineGroupSettings`, `SparklineKind`, `SparklineSlice`, `SpreadsheetStore`, `State`, `StatusAggKey`, `ThreadedCommentsSlice`, `TracesSlice`, `ValidationErrorStyle`, `ValidationListSource`, `ValidationMeta`, `ValidationOp`, `WatchSlice`, `WorkbookViewMode`, `createSpreadsheetStore`, `getPageSetup`, `mutators`

</details>

<details>
<summary>CSV ヘルパー: 4 件</summary>

`ExportOptions`, `ImportCSVOptions`, `exportCSV`, `importCSV`

</details>

<details>
<summary>ユーザー定義関数のレジストリの型: 4 件</summary>

`CustomFunction`, `CustomFunctionMeta`, `CustomFunctionReturn`, `FormulaRegistry`

</details>

<details>
<summary>セッション内だけのシートビュー、エラーインジケーターのヘルパー、互換性レポートの生成関数、セッション内のスライサー・グラフ・テーブル: 68 件</summary>

`ChartMutationAuthorization`, `CreateSessionChartOptions`, `CreateSlicerOptions`, `CreateSlicerResult`, `CustomTableStyle`, `FormatAsTableOptions`, `SessionChartLabels`, `SessionChartPatch`, `SessionChartSeriesInput`, `SessionChartsHandle`, `SheetView`, `SheetViewPatch`, `SheetViewSnapshotInput`, `SheetViewSort`, `SheetViewStoreResult`, `TableColumnTotals`, `TableNameError`, `TableOverlay`, `TableOverlayPatch`, `TableStyle`, `TableTotalsFunction`, `activateSheetView`, `addSessionChartSeries`, `applySheetView`, `captureSheetView`, `clearIgnoredCellErrors`, `clearSessionChart`, `clearSessionChartsInRange`, `clearSlicerSelection`, `clearTable`, `clearTablesInRange`, `createSessionChart`, `createSlicer`, `defaultTableOverlay`, `deleteSheetView`, `engineTableOverlays`, `findSheetView`, `findSlicerTable`, `formatAsTable`, `ignoreCellError`, `isBandedRow`, `isCellErrorIgnored`, `isHeaderRow`, `isTotalRow`, `listSessionCharts`, `listSlicerValues`, `listSlicers`, `listTableOverlays`, `recomputeSlicerFilters`, `removeSessionChartSeries`, `removeSlicer`, `removeTable`, `resolveSlicerSpec`, `restoreCellErrorIndicator`, `saveSheetView`, `sessionChartById`, `sessionChartsForRange`, `sessionTableOverlays`, `setSlicerSelected`, `tableForCell`, `tableOverlayAt`, `tableOverlayById`, `toggleCellErrorIgnored`, `updateSessionChart`, `updateSlicer`, `updateTableOverlay`, `upsertSheetView`, `upsertTable`

</details>

<details>
<summary>操作と履歴の内部実装: 14 件</summary>

`CellBatchCommand`, `CellBatchOperation`, `CellChangeInput`, `HistoryEntry`, `HistoryTransaction`, `InteractionController`, `InteractionControllerOptions`, `OperationEffect`, `OperationIntent`, `Origin`, `canRedo`, `canUndo`, `redo`, `undo`

</details>

<details>
<summary>ストアと `WorkbookHandle` を受け取っていたコマンドのヘルパー: 133 件</summary>

`ActiveSignature`, `AllowedEditRangeOptions`, `AutoSumFunction`, `AutofitOptions`, `BorderPreset`, `BuildPrintDocumentOptions`, `CSVDelimiter`, `CSVEncodeOptions`, `CSVParseOptions`, `ClipboardCell`, `ClipboardSnapshot`, `CommentEntry`, `CopyResult`, `CreatePivotTableOptions`, `CreatePivotTableResult`, `DefinedNameAttrs`, `DefinedNameDeleteResult`, `DefinedNameEntry`, `DefinedNameMutationResult`, `ExternalLinkKind`, `ExternalLinkRecord`, `ExternalLinksSummary`, `FUNCTION_SIGNATURES`, `FindMatch`, `FindOptions`, `FormulaScanOptions`, `HyperlinkEntry`, `MarginPreset`, `PageSetupEntry`, `PageSetupPatch`, `PasteOperation`, `PasteSpecialOptions`, `PasteWhat`, `PivotFieldItemVisibility`, `PivotSourceField`, `PrintDocument`, `QuickAnalysisAction`, `QuickAnalysisActionId`, `QuickAnalysisGroup`, `QuickAnalysisInput`, `RibbonFillAction`, `STATUS_AGGREGATE_KEYS`, `SelectionStats`, `SheetProtectionOptions`, `SparklineEntry`, `StatusAggregateEntry`, `TableOption`, `TableRenameResult`, `WORKBOOK_SAVE_FORMATS`, `WorkbookSaveFormat`, `WorkbookSaveLoss`, `WorkbookSaveOutcome`, `XlsbContentLossId`, `addAllowedEditRange`, `addConditionalRule`, `addSheet`, `addTraceArrow`, `applyPasteSpecial`, `applyTextScriptToRange`, `autoSum`, `autofitColWidth`, `autofitColsWidth`, `autofitRowHeight`, `autofitRowsHeight`, `buildPrintDocument`, `clearConditionalRules`, `clearConditionalRulesInRange`, `clearFormat`, `clearHyperlink`, `clearSparkline`, `clearSparklinesInRange`, `clearTraceArrows`, `clearWatchedCells`, `conditionalRulesForRange`, `copy`, `countUniqueRangeCells`, `createPivotTableFromRange`, `cut`, `deleteCols`, `deleteDefinedName`, `deleteRows`, `enabledQuickAnalysisActions`, `findActiveSignature`, `findAll`, `formatNumber`, `hyperlinkAt`, `insertCols`, `insertRows`, `isQuickAnalysisActionEnabled`, `isSheetProtected`, `isWatched`, `listComments`, `listConditionalRules`, `listDefinedNames`, `listEngineHyperlinks`, `listExternalLinks`, `listHyperlinks`, `listPageSetups`, `listSparklines`, `pageSetupForSheet`, `protectedSheetPassword`, `quickAnalysisActionById`, `removeConditionalRuleAt`, `removeDuplicates`, `renameActiveTable`, `replaceAll`, `resetPageSetup`, `resolvePrinterProfileBounds`, `setHyperlink`, `setPageSetup`, `setPrintTitleCols`, `setPrintTitleRows`, `setProtectedSheet`, `setRowsHeight`, `setSparkline`, `setTableColumnFunction`, `setWatchWindowOpen`, `sparklineAt`, `statusAggregateValue`, `suggestFunctions`, `summarizeExternalLinks`, `textToColumns`, `toggleProtectedSheet`, `toggleTableOption`, `toggleWatchCell`, `traceDependents`, `tracePrecedents`, `unwatchCell`, `upsertDefinedName`, `visibleStatusAggregates`, `watchCell`, `whenSheetPasswordsHashed`, `writeWorkbook`

</details>

<details>
<summary>リボン、ダイアログ、エディターの内部実装: 117 件</summary>

`ActiveState`, `ApplyRibbonCommandDeps`, `ArgHelperLabels`, `AutoSumFormulaName`, `AutocompleteLabels`, `BORDER_PRESETS`, `BORDER_STYLES`, `ConditionalApplyFormatControls`, `ConditionalApplyFormatLabels`, `ConditionalApplyFormatOptions`, `ConditionalDialogOpenOptions`, `ConditionalFormatDialogStyle`, `ConditionalFormatStyleOption`, `ConditionalFormatStyleStrings`, `ContextMenuDeps`, `DYNAMIC_RIBBON_DROPDOWN_HANDLER_ATTRS`, `DYNAMIC_RIBBON_DROPDOWN_HANDLER_DATASET_KEYS`, `DYNAMIC_RIBBON_DROPDOWN_MENU_REFRESHERS`, `DynamicDropdownMenuRefresherKey`, `DynamicDropdownsApi`, `DynamicDropdownsCtx`, `DynamicDropdownsUiTheme`, `EMPTY_ACTIVE_STATE`, `ErrorTriangleHit`, `ErrorTriangleKind`, `FONT_FAMILIES`, `FONT_SIZES`, `FUNCTION_DESCRIPTIONS`, `FunctionCategory`, `FxDialogOpenOptions`, `GridHitState`, `RIBBON_KEYSHORTCUTS`, `RIBBON_TAB_LABELS`, `RangePickerControlOptions`, `ReportDialogLabels`, `ReportItem`, `ReportOptions`, `ResolvedTheme`, `ReviewCell`, `ReviewCellValue`, `RibbonActivationEntry`, `RibbonActivationKind`, `RibbonActivationSpec`, `RibbonCommandTableMutator`, `RibbonDropdownSpec`, `RibbonFillSeriesMode`, `RibbonMenuFactory`, `RibbonMenus`, `RibbonRenderHelpers`, `RibbonReportItem`, `RibbonReportLang`, `RibbonRuntime`, `RibbonUiState`, `SHAPE_CONTEXTUAL_RIBBON_TABS`, `ScriptCommand`, `SpreadsheetCompatibilityReportItem`, `TABLE_CONTEXTUAL_RIBBON_TABS`, `TableVariantId`, `ToolbarLang`, `ToolbarMenuText`, `ToolbarText`, `TotalsChevron`, `ValidationChevron`, `analyzeAccessibilityCells`, `analyzeSpellingCells`, `appendConditionalApplyFormatControls`, `applyConditionalStylePreview`, `applyPatchToConditionalApplyControls`, `applyPresetPatchToConditionalApplyControls`, `applyRibbonCommand`, `attachContextMenu`, `attachRangePickerButton`, `buildFileLossReport`, `buildSpreadsheetCompatibilityReport`, `collectConditionalApplyPatch`, `conditionalStyleFromValue`, `conditionalStyleOptions`, `createDynamicDropdowns`, `de`, `dictionaries`, `dictionaryLocaleFor`, `en`, `fr`, `full`, `gridHitState`, `isRibbonActivatableCommand`, `ja`, `ko`, `localizeBorderPresets`, `localizeBorderStyles`, `minimal`, `openDataTableDialog`, `parseScriptCommand`, `presets`, `projectActiveState`, `projectDisabledState`, `reportDialogLabels`, `resolveFlags`, `resolveTheme`, `ribbonActivatableCommandIds`, `ribbonActivatableCommands`, `ribbonActivatableSurfaceCommandIds`, `ribbonActivatableSurfaceCommands`, `ribbonActivationCategories`, `ribbonActivationCommandIds`, `ribbonActivationEntries`, `ribbonActivationEntriesForCommands`, `ribbonActivationForCommand`, `ribbonSurfaceCommandIds`, `ribbonSurfaceCommands`, `ribbonTabLabel`, `showConditionalFormatCustomStyleDialog`, `showReport`, `standard`, `th`, `updateRangePickerLabel`, `zh`

</details>

- `inferPivotFieldItems` と `inferPivotSourceFields` も削除されました。既存のキャッシュのフィールドと項目は `PivotCache.listFields` と `listFieldSharedItems` で読み取ります。
- `openHostMenuFirstDropdown`、`chooseWorkbookSaveFormat`、`workbookSaveFormats` も削除され、`SAVE_FORMATS` と `SaveFormat` がルートからエクスポートされます。
- `saveWorkbookWithPrompts` と `SaveWorkbookWithPromptsOptions` は、`@libraz/formulon-cell/toolbar` の `saveWithPrompts(spreadsheet, { format, host })` と `SaveWithPromptsOptions` になりました。

### 移動したエクスポート {#moved-exports}

次の名前は意味を変えずに、サブパスから読み込むようになりました。

<details>
<summary>`@libraz/formulon-cell/toolbar` へ移動: 26 件</summary>

`BuildRibbonModelOptions`, `BuildRibbonSearchIndexOptions`, `CHART_CONTEXTUAL_RIBBON_TABS`, `CONTEXTUAL_RIBBON_TABS`, `DisabledReasonProjectionOptions`, `EXCEL365_MAC_RIBBON_TABS`, `EXCEL365_STANDARD_RIBBON_TABS`, `MountToolbarOptions`, `OPTIONAL_RIBBON_TABS`, `PICTURE_CONTEXTUAL_RIBBON_TABS`, `RIBBON_TABS`, `RibbonCommand`, `RibbonDisplayMode`, `RibbonGroupModel`, `RibbonHooks`, `RibbonOption`, `RibbonProfile`, `RibbonSearchItem`, `RibbonSearchItemKind`, `RibbonSearchUsagePrior`, `RibbonTab`, `RibbonTabModel`, `buildRibbonModel`, `buildRibbonSearchIndex`, `projectDisabledReason`, `queryRibbonSearchIndex`

</details>

<details>
<summary>`@libraz/formulon-cell/extensions` へ移動: 34 件</summary>

`ALL_FEATURE_IDS`, `Extension`, `ExtensionContext`, `ExtensionHandle`, `ExtensionInput`, `FeatureFlags`, `FeatureId`, `ResolvedSpreadsheetUiOptions`, `allBuiltIns`, `charts`, `clipboard`, `conditionalDialog`, `contextMenu`, `findReplace`, `formatDialog`, `formatPainter`, `goToSpecialDialog`, `hoverComment`, `hyperlinkDialog`, `isFeatureDefaultOff`, `iterativeDialog`, `namedRangeDialog`, `pageSetupDialog`, `pasteSpecial`, `pivotTableDialog`, `quickAnalysis`, `resolveSpreadsheetUiOptions`, `slicer`, `statusBar`, `validationList`, `viewToolbar`, `watchWindow`, `wheel`, `workbookObjects`

</details>

<details>
<summary>`@libraz/formulon-cell/charts` へ移動: 34 件</summary>

`CategoryChartData`, `CategoryChartSeries`, `ChartAxisSpec`, `ChartData`, `ChartDataLabelSpec`, `ChartDataLabelsSpec`, `ChartEmptyCellMode`, `ChartFillSpec`, `ChartFilterSpec`, `ChartGrouping`, `ChartKind`, `ChartLabelPosition`, `ChartLegendSpec`, `ChartLineSpec`, `ChartMarkerSpec`, `ChartPlotBounds`, `ChartPointState`, `ChartPointStyleSpec`, `ChartPrimitive`, `ChartPrimitiveRole`, `ChartPrimitiveTag`, `ChartScatterStyle`, `ChartScene`, `ChartSeriesDirection`, `ChartSeriesStyleSpec`, `ChartSpec`, `ChartValueFormatter`, `XYChartData`, `XYChartPoint`, `XYChartSeries`, `formatChartNumber`, `formatChartValue`, `layoutChart`, `layoutUnsupportedChart`

</details>

`@libraz/formulon-cell/extensions` は、次をエクスポートしなくなりました。

- `presets`、`full`、`minimal`、`standard`: `ui.profile` か `resolveSpreadsheetUiOptions({ profile }).features` を使います。
- `DEFAULT_OFF_FEATURE_IDS`: `isFeatureDefaultOff` を使います。
- `resolveFlags`、`dedupeById`、`flattenExtensions`、`sortByPriority`。

`resolveSpreadsheetPlatform` と UI オプションの型（`SpreadsheetUiOptions`、`SpreadsheetUiProfile`、`SpreadsheetPlatform`、`ResolvedSpreadsheetPlatform`、`SpreadsheetFeatureSwitches`）は、ルートのエントリーポイントだけからエクスポートされます。

`MountToolbarOptions` は `hooks`、`ribbonTabs`、`activeTab`、`formulaBarVisible` を残し、`displayMode` と `signal` が加わりました。ほかのオプションは削除されています。

- コールバックの `onTabChange`、`onCollapsedChange`、`onDisplayModeChange`、`onBackstageOpenChange`、`onFormulaBarChange` は `Toolbar.on('change')` になり、その状態は `activeTab`、`displayMode`、`formulaBarVisible`、`backstageOpen` を持ちます。
- マウント後に同じフィールドを設定するには `Toolbar.update(patch)` を使います。
- `onThemeChange` はインスタンスの `on('update')` です。

`@libraz/formulon-cell/charts` では次のとおりです。

- `CategoryChartData.categories` が `ChartCategory`（`{ id?, label }`）の一覧になったため `categoryIds` はなくなり、`categoryFormatCode` は `categoryNumberFormat` になりました。
- `CategoryChartSeries.values` と `states` は、`CategoryChartPoint`（`{ value, state? }`）の一覧である `points` になりました。
- `CategoryChartSeries` と `XYChartSeries` の `formatCode` は `numberFormat`、`xFormatCode` は `xNumberFormat` です。
- `DataLabelSpec` の別名は削除されたので、`ChartDataLabelSpec` を使います。
- `formatTick(value, true)` は `formatTick(value, { percent: true })` になりました。
- `linearScale(v, 0, 10, 200, 0)` は `linearScale(v, { domain: { min: 0, max: 10 }, range: { from: 200, to: 0 } })` になりました。

### ロケールファイルと `Strings` {#strings}

`@libraz/formulon-cell/i18n/*` が解決するのはロケールファイルだけです。`de`、`en`、`fr`、`ja`、`ko`、`th`、`zh` のそれぞれが、自分の `Strings` を既定のエクスポートと、ロケール名のエクスポートの両方で公開します。

| 以前のパス | 現在 |
| --- | --- |
| `i18n/controller`（`createI18nController`、`I18nController`、`I18nControllerInit`） | 代わりはありません。`instance.i18n` が `I18n` ビュー（`locale`、`strings`、`override`、`on('change')`）です |
| `i18n/locales` | `BUILT_IN_LOCALES` と `Locale` はルートから読み込みます。`BuiltInLocale`、`isBuiltInLocale`、`builtInLocaleFor` は削除されました |
| `i18n/strings` | `Strings` と `DeepPartial` の型はルートから、辞書はロケールファイルから読み込みます。`dictionaries`、`defaultStrings`、`dictionaryLocaleFor`、`mergeStrings` は削除されました |
| `i18n/locale-for-strings`（`bundledLocaleForStrings`） | 代わりはありません |

`Strings` には必須の `mac` セクションができ、Mac 用の 7 つのセクションがキーの名前を変えずにその下へ移りました。

| 旧キー | 現在 |
| --- | --- |
| `macData` | `mac.data` |
| `macSparkline` | `mac.sparkline` |
| `macSlicer` | `mac.slicer` |
| `macWorkbookStats` | `mac.workbookStats` |
| `macInk` | `mac.ink` |
| `macContextMenu` | `mac.contextMenu` |
| `macHomeRibbon` | `mac.homeRibbon` |

独自のロケールパックのように完全な `Strings` オブジェクトを渡すホストは、`mac` とほかの新しいキーを加えてください。全体の形は組み込みのロケールファイルで確認できます。

6 つのキーは、それぞれのダイアログのセクションへ移りました。

| 以前のキー | 現在 |
| --- | --- |
| `ribbonMenu.insertShiftDown` | `cellShiftDialog.shiftDown` |
| `ribbonMenu.insertShiftRight` | `cellShiftDialog.shiftRight` |
| `ribbonMenu.deleteShiftUp` | `cellShiftDialog.shiftUp` |
| `ribbonMenu.deleteShiftLeft` | `cellShiftDialog.shiftLeft` |
| `ribbonMenu.rowHeightLabel` | `dimensionDialog.rowHeightLabel` |
| `ribbonMenu.colWidthLabel` | `dimensionDialog.colWidthLabel` |

UI のどこからも読まれないキーは削除されました。そのキーを設定したままのロケールパックや `strings` の上書きは `Strings` の型検査に失敗するので、キーを削除してください。

| セクション | 削除されたキー |
| --- | --- |
| `ribbonMenu` | 59 件。状態表示と確認のメッセージ（並べ替え、印刷範囲、改ページ、シートの背景、印刷タイトル、定義名、区切り位置、重複の削除、ブックの保護）、`cellStyle*` の名前、`tableStyle*` のオプションのラベル、4 つの `createFromSelection` の端の名前、`pivotTableStyleCustom`、`scriptCommandPrompt`、`scriptCommandInvalid` |
| `pivotTableDialog` | 35 件。`filterDialog` と `filterCondition*` の文字列、`showValuesAsRunningTotalInRow`、`showValuesAsRunningTotalInColumn`、`engineFailed` |
| `conditionalMenu` | `dataBarSolidGray` と 6 つの `colorScale*` のプリセット名 |
| `toolbar` | `formatPainterStickyHint`、`freezePanesMenu`、`freezeFirstRow`、`freezeFirstCol`、`freezeAtSelection` |
| `ribbon` | `manageRules`、`editComment`、`borderPattern`、`previousCommentOrNoteTitle`、`nextCommentOrNoteTitle` |
| `reviewReports` | `repeatedWord`、`repeatedSpaces`、`spaceBeforePunctuation`、`lowercaseSentence`、`typo` |
| `contextMenu` | `insertComment`、`deleteComment`、`pivotShowFieldList` |
| `cfRulesDialog` | `headerPriority`、`headerType`、`headerRange` |
| `namedRangeDialog` | `scopeWorkbookOnly`、`errorEngineFailed`、`confirmDeleteTitle` |
| `conditionalDialog` | `rangeAuto`、`formatPlain` |
| `workbookObjects` | `backToWorkbookObjects`、`pivotAvailableFields` |
| `findReplace` | `replaceLabel`、`lookInRequiresFindTab` |
| `formatDialog`、`backstage`、`goToDialog` | `formatDialog.validationListSource`、`backstage.statusValue`、`goToDialog.selectionTooLarge` |
| `mac` | `mac.data.consolidate.sourcesHint`、`mac.data.subtotal.unsupportedOption`、`mac.sparkline.outOfBounds`、`mac.slicer.table`、`mac.slicer.chooseTableAndColumn`、`mac.contextMenu.editPhonetic` |

`buildRibbonModel` と `buildRibbonSearchIndex` は、最初の引数に言語を受け取り、`Strings` オブジェクトは受け取りません。言語を渡し、辞書はオプションで渡します（`buildRibbonModel('ja', { strings })`）。

### コマンド ID {#command-ids}

`CommandId` は、`commands.execute` と `commands.can` が受け取る ID の型です。次の ID は削除されました。

| 削除された ID | 代わりに使うもの |
| --- | --- |
| `mac.view.zeros` | ゼロ値の表示は Mac の環境設定ウィンドウに移りました。`dialogs.open('preferences', { pane: 'view' })` で表示のペインが開きます。既定のプロファイルには `viewZeros` が残り、そこでは `dialogs.open('preferences')` が `unsupported-platform` を投げます |
| `mac.view.sheetViewSave`、`mac.view.sheetViewDelete` | 保存は `mac.view.sheetViewKeep`、削除はシートビューのオプションのウィンドウ（`mac.view.sheetViewOptions`）の削除です。シートビューのほかのコマンドは `mac.view.sheetViewNew` と `mac.view.sheetViewExit` です |
| `mac.view.show` | コントロールごとのコマンド。`mac.view.navigation`、`mac.view.ruler`、`mac.view.gridlines`、`mac.view.formulaBar`、`mac.view.headings`、`mac.view.dataTypeIcons`、`mac.view.cellFocus` |
| `mac.automate.gallery` | 「スクリプトの表示」メニュー。その「サンプル」で同じスクリプトの一覧が開きます |
| `showHideNoteReview`、`showAllNotesReview` | 既定のプロファイルの校閲タブにあるメモのメニュー `notesReview`。コメントの表示は `showCommentsReview` です |

- メニューファクトリーのキー `reviewComments` と `reviewNewComment` は `reviewNotes` に置き換わりました。
- ウィンドウ枠の固定メニューの最初の項目は、メニュー項目 ID `mac.view.freeze.panes` を持ちます。
- インスタンスの API でスライサーやスパークラインを追加したときに、Mac のリボンのボタンの ID を確認していた操作ポリシーは、代わりに `slicerInsert` と `sparklineInsert` を確認します。

### React と Vue のアダプター {#adapters}

#### インポート

アダプターは `@libraz/formulon-cell` から何も再エクスポートしなくなりました。

- `SpreadsheetInstance`、`ThemeName`、`InteractionPolicy`、`viewerPolicy` などのコアの名前は `@libraz/formulon-cell` から読み込みます。
- `RibbonTab`、`RIBBON_TABS`、`EXCEL365_STANDARD_RIBBON_TABS` は `@libraz/formulon-cell/toolbar` から読み込みます。
- React のルートがエクスポートするのは `Spreadsheet`、`SpreadsheetToolbar`、`useSpreadsheet`、`useSelection`、`useI18n`、`useSpreadsheetEvent` と、型の `SpreadsheetProps`、`SpreadsheetRef`、`SpreadsheetToolbarProps` です。
- Vue のルートは同じコンポーネントとコンポーザブル、型の `SpreadsheetProps`、`SpreadsheetEmits`、`SpreadsheetExposed`、`SpreadsheetToolbarProps`、`SpreadsheetToolbarEmits` をエクスポートします。
- Vue は `SpreadsheetToolbar` をパッケージのルートからエクスポートし、`./toolbar.vue` のサブパスは削除されました。React の `SpreadsheetToolbar` の別名 `Toolbar` も削除されました。
- どちらのアダプターも `./toolbar.css` を公開しなくなったので、リボンの CSS は `@libraz/formulon-cell/styles/toolbar.css` か、それを含む `@libraz/formulon-cell/styles.css` から読み込みます。

#### Props

`Spreadsheet` の props は、`SpreadsheetOptions` のキーとアダプター独自の props です。

- React は `className`、`style`、`children`、`errorFallback` を追加します。
- Vue は `class`、`style`、`errorFallback` と、`{ spreadsheet }` を受け取る既定のスロットを追加します。

`seed` と `signal` 以外のキーは、変わったときに `update` で動作中のインスタンスへ反映するので、インラインのオブジェクトリテラルでも再マウントしません。`update` が拒否したオプションは `onError`（React）または `@error`（Vue）に通知されます。

オプションと一緒に移った props は次のとおりです。

- `features` は `ui.features` です。
- `getWorkbookName`、`printerProfiles`、`printerProfileId`、`refreshPrinterProfiles`、`captureScreenClip`、`getFunctionArgumentHelp` は、`host.workbookName`、`host.printerProfiles`、`host.printerProfileId`、`host.refreshPrinterProfiles`、`host.captureScreenClip`、`host.functionArgumentHelp` です。
- `toolbar` は `true` や `MountToolbarOptions` ではなく `ribbon()` か `null` を受け取ります。
- `workbook` は `Workbook` を受け取ります。
- `functions` の prop は削除されました。

#### イベント

React のイベントは `onReady`、`onChange`、`onCell`、`onWorkbook`、`onRecalc`、`onUpdate`、`onSelectionChange`、`onLocaleChange`、`onError` です。

- `onChangeBatch` は `onChange`、`onCellChange` は `onCell`、`onWorkbookChange` は `onWorkbook`、`onThemeChange` は `onUpdate` になりました。
- `onSelectionChange` は、`{ active, anchor, range }` に代わって `SelectionState`（`{ sheet, active, range, ranges }`）を受け取ります。

Vue の emit は `ready`、`change`、`cell`、`workbook`、`recalc`、`update`、`selectionChange`、`localeChange`、`error` です。

- `change-batch` は `change`、`cellChange` は `cell`、`workbookChange` は `workbook`、`themeChange` は `update` になりました。

#### ref とフック

React の ref と Vue のテンプレート ref は `{ spreadsheet }` を持ち、値はマウント済みの `SpreadsheetInstance` か `null` です。`instance` フィールドは名前が変わりました。

`useSpreadsheet(spreadsheet, selector)`、`useSelection`、`useI18n`、`useSpreadsheetEvent` について:

- インスタンスか `null` を受け取り、マウントされるまでと破棄された後は `null` を返します。
- 代わりの値を渡す引数と、仮の `'ja'` ロケールは削除され、セレクターは `SpreadsheetInstance` を受け取ります。
- Vue のコンポーザブルは ref、getter、値のどれでも受け取り、ref を返します。`useI18n` は `{ locale, strings }` の ref を 1 つ返します。

#### SpreadsheetToolbar

- `instance` の代わりに `spreadsheet` を受け取ります。
- `onSpellingReview`、`onAccessibilityCheck`、`onRunScript`、`onDrawPen`、`onDrawEraser`、`onTranslate`、`onAddIn`、`dropdownActions` の代わりに、1 つの `hooks: RibbonHooks` オブジェクトを受け取ります。
- リボンはインスタンスに従うため、`locale` の prop は削除されました。
- フックを追加または削除するとリボンを再マウントします。関数の同一性が変わっただけなら、その場で反映します。
- React ではタブは `activeTab` と `onTabChange`（または `defaultActiveTab`）です。`onToolbarReady` は `Toolbar` か `null` を受け取る `onReady` で、`onError` は prop のままです。
- Vue ではタブは `v-model:activeTab` で、`ready` と `error` は emit です。

#### インポートと ref の変更

| 0.14 | 現在 |
| --- | --- |
| `import { SpreadsheetInstance } from '@libraz/formulon-cell-react'`（または `-vue`） | `import { SpreadsheetInstance } from '@libraz/formulon-cell'` |
| `<Spreadsheet ref>` の `.instance` | `.spreadsheet` |
| `<SpreadsheetToolbar instance={...} />` | `<SpreadsheetToolbar spreadsheet={...} />` |
| `import '@libraz/formulon-cell-react/toolbar.css'` | `import '@libraz/formulon-cell/styles/toolbar.css'` |
| `import '@libraz/formulon-cell-vue/toolbar.css'` | `import '@libraz/formulon-cell/styles/toolbar.css'` |
| `import SpreadsheetToolbar from '@libraz/formulon-cell-vue/toolbar.vue'` | `import { SpreadsheetToolbar } from '@libraz/formulon-cell-vue'` |

## 次に読むもの

- [API 一覧](/ja/cell/api) — エントリーポイントと動作中のインスタンス。
- [React と Vue のアダプター](/ja/cell/frameworks) — コンポーネント、props、フック。
- [国際化](/ja/cell/i18n) — ロケールファイルと `Strings` の上書き。
- [エンジンのアップグレード](/ja/api/upgrading) — このリリースが必要とする `@libraz/formulon` の変更。
