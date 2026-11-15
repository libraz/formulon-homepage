---
title: formulon-cell のアップグレード
description: formulon-cell 0.14 で書いたコードを次のリリースに合わせるために変更が必要な点を、マウント、削除・移動されたエクスポート、ロケールの文字列、コマンド ID、React と Vue のアダプターの順にまとめます。
---

# アップグレード

formulon-cell は 1.0 より前のため、マイナーリリースで API が互換性なく変わることがあります。破壊的変更は [CHANGELOG](https://github.com/libraz/formulon-cell/blob/main/packages/formulon-cell/CHANGELOG.md) に印が付いています。このページでは、ホスト側で何を書き換えるかの単位で整理します。

## 0.14 からの移行

このリリースには `@libraz/formulon` 0.19 が必要です。エンジン側の変更は[アップグレード](/ja/guides/upgrading)を参照してください。ルートのエントリーポイントがエクスポートするのは、`mount()`、`Workbook` と `Sheet` のファサード、ポリシーのヘルパーと、それらのシグネチャが使う型です。それ以外はサブパスへ移るか、内部実装になりました。

1. `@libraz/formulon-cell`、使っているアダプター、`@libraz/formulon` を新しいバージョンに固定します。`zustand` は peer ではなく formulon-cell の依存になったので、ホスト自身が使っていなければ依存から外します。
2. TypeScript のコンパイラーを実行します。削除されたエクスポート、削除された `Strings` のキー、名前の変わったオプションはコンパイルエラーになります。
3. [コマンド ID](#command-ids) に挙げた ID を検索します。文字列の ID はコンパイラーでは検査されません。
4. テストを実行します。

### マウントとインスタンス {#mount}

| 0.14 | 現在 |
| --- | --- |
| `Spreadsheet.mount(host, { workbook: handle, features, toolbar: true })` | `mount(host, { workbook, ui: { profile, features }, toolbar: ribbon() })` |
| `presets.standard()` | `ui: { profile: 'standard' }`。プロファイルの機能スイッチを読むには `/extensions` の `resolveSpreadsheetUiOptions({ profile: 'standard' }).features` を使います |
| `await WorkbookHandle.createDefault({ preferStub: true })` / `await WorkbookHandle.loadBytes(bytes)` | `await Workbook.createDefault({ engine: 'stub' })` / `await Workbook.load(bytes)`。どちらも以前と同じく `Promise` を返します。セルとシートのメソッドは `workbook.sheet(ref)` にあります。エンジンが代替に切り替わることはないので、`onFallback` はなくなりました |
| `handle.setCalcMode(mode)` / `setIterative(...)` | `workbook.setCalcMode(mode)` / `updateIterative({ enabled, maxIterations, maxChange })` |
| セルに表示形式を付けるための `handle.getCellXfIndex` / `getCellXf` / `addNumFmtCode` / `addXfRecord` / `setCellXfIndex` | `workbook.sheet(ref).updateCellFormat('B12', { numberFormat: '0.0%' })`。A1 形式のセルか範囲を受け取ります |
| `instance.setTheme('ink')` などの `set*` メソッド | `instance.update({ theme: 'ink' })`。キーは `policy`、`viewport`、`contextMenu`、`overlays`、`ui`、`extensions`、`locale`、`theme`、`toolbar`、`workbook`、`uploadStatus`、`macroRecording` です。`setFeatures` は `ui.features`、`setPrinterProfiles` / `setPrinterProfileId` は `host.printerProfiles` / `host.printerProfileId` です |
| `instance.openFormatDialog()` などの `open*` メソッド、`closeFindReplace`、`closeWatchWindow`、`toggleWatchWindow` | `instance.dialogs.open(id)` / `dialogs.close(id)`。ID はメソッド名から `open` と `Dialog` を除いたもので、`'format'`、`'dataValidation'`、`'pivotTable'` のようになります。メソッドの引数はオプションになり、`openFormatDialog('font')` は `dialogs.open('format', { tab: 'font' })`、`openPivotFieldList(sheet, index)` は `dialogs.open('pivotFieldList', { sheet, pivotIndex: index })` です |
| `instance.followActiveHyperlink()` | `instance.commands.execute('openHyperlink')` |
| `instance.pasteSpecial`、`undo`、`redo`、`recalc`、`locale`、`use`、`remove`、`off` | `clipboard.pasteSpecial(options)`、`history.undo()`、`history.redo()`、`workbook.recalc()`、`i18n.locale`、`extensions.add`、`extensions.remove`、`on` が返す解除関数 |
| `toggleSheetProtection`、`setSheetProtected`、`isSheetProtected` | `Sheet.protect`、`Sheet.unprotect`、`Sheet.getSheetProtection` |
| `addSlicer`、`removeSlicer` | `Sheet.addSlicer`、`Sheet.removeDrawing` |
| `tracePrecedents`、`traceDependents`、`clearTraces` | `instance.audit.tracePrecedents(at)`、`audit.traceDependents(at)`、`audit.clear()`。トレースのメソッドは、トレースの起点にする A1 形式のアドレスを受け取ります |
| `instance.commands.canSelect()` / `canCopy()` / `canExecute(intent)` | `commands.can({ kind: 'select' })`、`{ kind: 'copy' }`、`{ kind: 'edit', operation, at }` |
| `setLocale(tag)` と、default プラットフォームでの mount 時の `locale: tag`。`de-Latn-DE`、`de-brand`、`zh-Hant` のような script 付きのタグや独自のタグでは、その言語の数式プロファイルが選ばれませんでした | `update({ locale: tag })` と `locale: tag` は、タグの言語のプロファイルを選びます。`de-Latn-DE` と `de-brand` はドイツ語、`zh-Hant` は繁体字中国語です。数式のプロファイルを動かさずに UI の文言を変える場合は、`locale` はそのままにして、`strings` か `i18n.override` で文言を渡します |
| `on('themeChange' \| 'localeChange')` | `on('update')`。UI での変更なら `source` が `'user'` になります |
| `on('changeBatch')`、`on('cellChange', ({ addr, value, formula }) => …)`、`on('workbookChange')` | `on('change')`、`on('cell', ({ sheet, at, value }) => …)`、`on('workbook')`。セルのイベントは数式を持たなくなったので、`instance.workbook.sheet(e.sheet).getFormula(e.at.row, e.at.col)` で読みます（定数なら `null`） |
| `on('selectionChange', ({ active, range }) => …)` | `selection.on('change', ({ sheet, active, range }) => …)`。`active` は `{ row, col }`、`range` は `{ firstRow, firstCol, lastRow, lastCol }` です |
| `ui: { profile: 'excel365' }` | `ui: { profile: 'full' }`。`'full'` が既定なので、`profile` を省いてもかまいません |
| オプションの `getWorkbookName`、`printerProfiles`、`printerProfileId`、`refreshPrinterProfiles`、`captureScreenClip`、`getFunctionArgumentHelp` | `host: { workbookName, printerProfiles, printerProfileId, refreshPrinterProfiles, captureScreenClip, functionArgumentHelp }`。`workbookName` と `refreshPrinterProfiles` は、返すものがないとき `undefined` ではなく `null` を返します |
| `instance.toolbar.setActiveTab(tab)`、`setDisplayMode`、`setFormulaBarVisible`、`setBackstageOpen`、対応する `get*()` メソッド、`applyCommand(id)` | `instance.toolbar.update({ activeTab, displayMode, formulaBarVisible, backstageOpen })`、同じ名前のプロパティ、`execute(id)` |
| `Spreadsheet.mountToolbar(el, instanceRef, options)` | `@libraz/formulon-cell/toolbar` の `await mountToolbar(el, spreadsheet, options)` |
| `importCSV(store, wb, text, anchor)` | `instance.importCsv(text, { at })` |
| `exportCSV(state)` | `sheet.exportCsv({ range: instance.selection.get().range })` |
| `findAll(state, opts)` / `replaceAll(...)` | `sheet.findAll({ query, ... })` / `sheet.replaceAll({ query, replacement })`。ウォッチのヘルパーは `instance.watches` です |
| マウントオプションの `functions` と `formula.evaluate` | ワークブックの LAMBDA 定義名。セルエディター向けの呼び出しの説明は `formulaHints` で渡します |

`SpreadsheetInstance` は `mount()` が返すクラスです。`instance.store`、`instance.formula`、`instance.features` に代わるものはインスタンスにはありません。プロファイルの機能スイッチは `/extensions` の `resolveSpreadsheetUiOptions` で解決します。`instance.toolbar` は `InstanceRibbon`（`activeTab`、`update`、`execute`、`focusActiveTab`、`on('change')`）を返します。

`CellRegistry` は `instance.cells` に置き換わりました。`registerFormatter`、`unregisterFormatter`、`resolveDisplay`、`formatterIds`、`subscribe` はそれぞれ `add`、`remove`、`get`、`list`、`on('change')` になり、フォーマッターは `CellFormatter` です。`instance.history` は `clear` を残し、`canUndo`、`canRedo`、`canRepeat` は読み取り専用のプロパティ、`undo()` と `redo()` は戻り値なし、`repeatLast()` は `repeat()`、`subscribe` は `on('change')` になりました。ほかのメンバーは削除されています。

`ExtensionContext` は `workbook`、`spreadsheet`（`ExtensionSpreadsheet`）、`I18n` ビューの `i18n` を持ちます。`store`、`history`、`getWb`、`onWorkbookChange`、`ExtensionHandle.rebindWorkbook` は削除されました。`SpreadsheetUiOptions` には `theme`（`theme` オプションを使います）と `advancedFeatures` がなく、そのスイッチは `features` に入りました。

### ビューポート {#viewport}

`viewport` オプションと `update({ viewport })` は、`ViewportOptions` に代わって `ViewportConfig` を受け取ります。形は `{ mode: 'auto' }` か `{ mode: 'fixed', range }` で、`range` は A1 形式の範囲です。`ViewportOptions` はルートのエントリーポイントから削除されました。どちらのモードも `selectable`、`tabNavigation`、`tabBoundary` を受け付けます。`'auto'` モードでは、Tab のオプションは `selectable` と組み合わせたときだけ働きます。

| 0.14 | 現在 |
| --- | --- |
| `viewport: { range: { sheet: 0, r0: 0, c0: 0, r1: 19, c1: 7 }, tabNavigation: 'editable' }` | `viewport: { mode: 'fixed', range: 'A1:H20', tabNavigation: 'editable' }` |
| `range` のない `viewport: { selectable }` | `viewport: { mode: 'auto', selectable }` |
| `selectable: [{ sheet: 0, r0: 1, c0: 1, r1: 10, c1: 1 }]` | `selectable: ['B2:B11']` |
| `selectable: (addr) => …` | `selectable: ({ addr }) => …`。`policy.editable` の判定関数と同じコンテキストを受け取ります |
| `autoExpand` | 削除します。ナビゲーションには影響せず、`range` と組み合わせるとマウントが例外を投げるだけでした |
| `instance.setViewportOptions(options)` | `instance.update({ viewport })`。`update({ viewport: null })` で制限を外します |

### セル書き込みの結果 {#change-batch-result}

セルを書き込むバッチは、どれも 1 つの `ChangeBatchResult` を返します。`status` は `'applied'` か `'refused'` で、`applied` は内容が変わったセルの `{ sheet, at }` の一覧、`range` はバッチが書き込んだ矩形、`rejections` はバッチを拒否した 1 件の `BatchRejection { sheet, at, code, reason }` です。バッチはすべて適用されるか、何も適用されないかのどちらかです。

- `applyChanges(changes, options)` は、`{ addr, ... }` に代わって `CellChange` の項目を受け取ります。形は `{ sheet?, at, input }` か `{ sheet?, at, value, formula? }` です。`at` は A1 形式のアドレスか `{ row, col }` のセルアドレス、`sheet` はシートの番号、名前、`Sheet` のどれか（省略するとアクティブなシート）、`value` はエンジンの `Value` です。`{ kind: 'number', value: 42 }` は、`@libraz/formulon` の `ValueKind` を使って `{ kind: ValueKind.Number, number: 42 }` と書きます。オプションの引数は必須になり、省略したときと同じ動作は `{ history: 'reset' }` です。ホストが渡す `origin` は `'host:my-import'` のように `host:` で始めます。
- `applyChanges` は、1 件でも拒否された変更があれば何も書き込みません。履歴モードが `'reset'` の場合も含め、操作ポリシーとシートの保護で判定します。判定を通さない書き込みには、`Sheet` のセッターと `Sheet.importCsv` を使います。
- `importCSV`、`applyPasteSpecial`、`SpreadsheetInstance.pasteSpecial`、`clipboard.pasteSpecial` は `ChangeBatchResult` を返します。`ImportResult` と `PasteSpecialResult` は削除されました。
- `'noop'` のステータスはなくなりました。何も変えないバッチは、空の `applied` を持つ `'applied'` です。`'rejected'` は `'refused'`、`rejected` は `rejections` になり、`revision` は結果ではなくインスタンスから読みます。権限のコード `'unsupported'` は `'effectTooLarge'` になりました。範囲や結合セルが大きすぎて判定できないバッチや操作は、このコードで拒否されます。
- `InteractionPolicy.batchDenied`、`BatchDeniedMode`、`moveCells` の操作は削除されました。バッチは最初に拒否されたセルで拒否され、切り取り、ドラッグでの移動、コピーしたセルの挿入は、それぞれが行う貼り付けと挿入として判定します。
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

`inferPivotFieldItems` と `inferPivotSourceFields` も削除されました。既存のキャッシュのフィールドと項目は `PivotCache.listFields` と `listFieldSharedItems` で読み取ります。`openHostMenuFirstDropdown`、`chooseWorkbookSaveFormat`、`workbookSaveFormats` も削除され、`SAVE_FORMATS` と `SaveFormat` がルートからエクスポートされます。`saveWorkbookWithPrompts` と `SaveWorkbookWithPromptsOptions` は、`@libraz/formulon-cell/toolbar` の `saveWithPrompts(spreadsheet, { format, host })` と `SaveWithPromptsOptions` になりました。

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

`@libraz/formulon-cell/extensions` は、`presets`、`full`、`minimal`、`standard`（`ui.profile` か `resolveSpreadsheetUiOptions({ profile }).features` を使います）、`resolveFlags`、`DEFAULT_OFF_FEATURE_IDS`（`isFeatureDefaultOff` を使います）、`dedupeById`、`flattenExtensions`、`sortByPriority` をエクスポートしなくなりました。`resolveSpreadsheetPlatform` と UI オプションの型（`SpreadsheetUiOptions`、`SpreadsheetUiProfile`、`SpreadsheetPlatform`、`ResolvedSpreadsheetPlatform`、`SpreadsheetFeatureSwitches`）は、ルートのエントリーポイントだけからエクスポートされます。

`MountToolbarOptions` は `hooks`、`ribbonTabs`、`activeTab`、`formulaBarVisible` を残し、`displayMode` と `signal` が加わりました。ほかのオプションは削除されています。コールバックの `onTabChange`、`onCollapsedChange`、`onDisplayModeChange`、`onBackstageOpenChange`、`onFormulaBarChange` は `Toolbar.on('change')` になり、その状態は `activeTab`、`displayMode`、`formulaBarVisible`、`backstageOpen` を持ちます。マウント後に同じフィールドを設定するには `Toolbar.update(patch)` を使います。`onThemeChange` はインスタンスの `on('update')` です。

`@libraz/formulon-cell/charts` では、`CategoryChartData.categories` が `ChartCategory`（`{ id?, label }`）の一覧になったため `categoryIds` はなくなり、`categoryFormatCode` は `categoryNumberFormat` になりました。`CategoryChartSeries.values` と `states` は、`CategoryChartPoint`（`{ value, state? }`）の一覧である `points` になりました。`CategoryChartSeries` と `XYChartSeries` の `formatCode` は `numberFormat`、`xFormatCode` は `xNumberFormat` です。`DataLabelSpec` の別名は削除されたので、`ChartDataLabelSpec` を使います。`formatTick(value, true)` は `formatTick(value, { percent: true })`、`linearScale(v, 0, 10, 200, 0)` は `linearScale(v, { domain: { min: 0, max: 10 }, range: { from: 200, to: 0 } })` になりました。

### ロケールファイルと `Strings` {#strings}

`@libraz/formulon-cell/i18n/*` が解決するのはロケールファイルだけです。`de`、`en`、`fr`、`ja`、`ko`、`th`、`zh` のそれぞれが、自分の `Strings` を既定のエクスポートと、ロケール名のエクスポートの両方で公開します。

| 以前のパス | 現在 |
| --- | --- |
| `i18n/controller`（`createI18nController`、`I18nController`、`I18nControllerInit`） | 代わりはありません。`instance.i18n` が `I18n` ビュー（`locale`、`strings`、`override`、`on('change')`）です |
| `i18n/locales` | `BUILT_IN_LOCALES` と `Locale` はルートから読み込みます。`BuiltInLocale`、`isBuiltInLocale`、`builtInLocaleFor` は削除されました |
| `i18n/strings` | `Strings` と `DeepPartial` の型はルートから、辞書はロケールファイルから読み込みます。`dictionaries`、`defaultStrings`、`dictionaryLocaleFor`、`mergeStrings` は削除されました |
| `i18n/locale-for-strings`（`bundledLocaleForStrings`） | 代わりはありません |

`Strings` には必須の `mac` セクションができ、Mac 用の 7 つのセクションがキーの名前を変えずにその下へ移りました。`macData` → `mac.data`、`macSparkline` → `mac.sparkline`、`macSlicer` → `mac.slicer`、`macWorkbookStats` → `mac.workbookStats`、`macInk` → `mac.ink`、`macContextMenu` → `mac.contextMenu`、`macHomeRibbon` → `mac.homeRibbon` です。独自のロケールパックのように完全な `Strings` オブジェクトを渡すホストは、`mac` とほかの新しいキーを加えてください。全体の形は組み込みのロケールファイルで確認できます。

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

### コマンド ID {#command-ids}

`CommandId` は、`commands.execute` と `commands.can` が受け取る ID の型です。次の ID は削除されました。

| 削除された ID | 代わりに使うもの |
| --- | --- |
| `mac.view.zeros` | ゼロ値の表示は Mac の環境設定ウィンドウに移りました。`dialogs.open('preferences')` で表示のパネルが開きます。既定のプロファイルには `viewZeros` が残り、そこでは `dialogs.open('preferences')` が `unsupported-platform` を投げます |
| `mac.view.sheetViewSave`、`mac.view.sheetViewDelete` | `mac.view.sheetViewNew`、`mac.view.sheetViewKeep`、`mac.view.sheetViewExit`、`mac.view.sheetViewOptions` |
| `mac.view.show` | コントロールごとのコマンド。`mac.view.navigation`、`mac.view.ruler`、`mac.view.gridlines`、`mac.view.formulaBar`、`mac.view.headings`、`mac.view.dataTypeIcons`、`mac.view.cellFocus` |
| `mac.automate.gallery` | 「スクリプトの表示」メニュー。その「サンプル」で同じスクリプトの一覧が開きます |
| `showHideNoteReview`、`showAllNotesReview` | 既定のプロファイルの校閲タブにあるメモのメニュー `notesReview`。コメントの表示は `showCommentsReview` です |

メニューファクトリーのキー `reviewComments` と `reviewNewComment` は `reviewNotes` に置き換わりました。ウィンドウ枠の固定メニューの最初の項目は、メニュー項目 ID `mac.view.freeze.panes` を持ちます。インスタンスの API でスライサーやスパークラインを追加したときに、Mac のリボンのボタンの ID を確認していた操作ポリシーは、代わりに `slicerInsert` と `sparklineInsert` を確認します。

### React と Vue のアダプター {#adapters}

- アダプターは `@libraz/formulon-cell` から何も再エクスポートしなくなりました。`SpreadsheetInstance`、`ThemeName`、`InteractionPolicy`、`viewerPolicy` などのコアの名前は `@libraz/formulon-cell` から、`RibbonTab`、`RIBBON_TABS`、`EXCEL365_STANDARD_RIBBON_TABS` は `@libraz/formulon-cell/toolbar` から読み込みます。React のルートがエクスポートするのは `Spreadsheet`、`SpreadsheetToolbar`、`useSpreadsheet`、`useSelection`、`useI18n`、`useSpreadsheetEvent` と、型の `SpreadsheetProps`、`SpreadsheetRef`、`SpreadsheetToolbarProps` です。Vue のルートは同じコンポーネントとコンポーザブル、型の `SpreadsheetProps`、`SpreadsheetEmits`、`SpreadsheetExposed`、`SpreadsheetToolbarProps`、`SpreadsheetToolbarEmits` をエクスポートします。
- `Spreadsheet` の props は、`SpreadsheetOptions` のキーとアダプター独自の props です。React は `className`、`style`、`children`、`errorFallback`、Vue は `class`、`style`、`errorFallback` と、`{ spreadsheet }` を受け取る既定のスロットを持ちます。`seed` と `signal` 以外のキーは、変わったときに `update` で動作中のインスタンスへ反映するので、インラインのオブジェクトリテラルでも再マウントしません。`update` が拒否したオプションは `onError`（React）または `@error`（Vue）に通知されます。
- オプションと一緒に移った props: `features` は `ui.features` です。`getWorkbookName`、`printerProfiles`、`printerProfileId`、`refreshPrinterProfiles`、`captureScreenClip`、`getFunctionArgumentHelp` は、`host.workbookName`、`host.printerProfiles`、`host.printerProfileId`、`host.refreshPrinterProfiles`、`host.captureScreenClip`、`host.functionArgumentHelp` です。`toolbar` は `true` や `MountToolbarOptions` ではなく `ribbon()` か `null` を受け取り、`workbook` は `Workbook` を受け取ります。`functions` の prop は削除されました。
- React のイベントは `onReady`、`onChange`、`onCell`、`onWorkbook`、`onRecalc`、`onUpdate`、`onSelectionChange`、`onLocaleChange`、`onError` です。`onChangeBatch` は `onChange`、`onCellChange` は `onCell`、`onWorkbookChange` は `onWorkbook`、`onThemeChange` は `onUpdate` になりました。`onSelectionChange` は、`{ active, anchor, range }` に代わって `SelectionState`（`{ sheet, active, range, ranges }`）を受け取ります。Vue の emit は `ready`、`change`、`cell`、`workbook`、`recalc`、`update`、`selectionChange`、`localeChange`、`error` です。`change-batch` は `change`、`cellChange` は `cell`、`workbookChange` は `workbook`、`themeChange` は `update` になりました。
- React の ref と Vue のテンプレート ref は `{ spreadsheet }` を持ち、値はマウント済みの `SpreadsheetInstance` か `null` です。`instance` フィールドは名前が変わりました。
- `useSpreadsheet(spreadsheet, selector)`、`useSelection`、`useI18n`、`useSpreadsheetEvent` はインスタンスか `null` を受け取り、マウントされるまでと破棄された後は `null` を返します。代わりの値を渡す引数と、仮の `'ja'` ロケールは削除され、セレクターは `SpreadsheetInstance` を受け取ります。Vue のコンポーザブルは ref、getter、値のどれでも受け取り、ref を返します。`useI18n` は `{ locale, strings }` の ref を 1 つ返します。
- `SpreadsheetToolbar` は `instance` の代わりに `spreadsheet` を受け取ります。`onSpellingReview`、`onAccessibilityCheck`、`onRunScript`、`onDrawPen`、`onDrawEraser`、`onTranslate`、`onAddIn`、`dropdownActions` の代わりに、1 つの `hooks: RibbonHooks` オブジェクトを受け取ります。リボンはインスタンスに従うため、`locale` の prop は削除されました。フックを追加または削除するとリボンを再マウントし、関数の同一性が変わっただけならその場で反映します。React ではタブは `activeTab` と `onTabChange`（または `defaultActiveTab`）、`onToolbarReady` は `Toolbar` か `null` を受け取る `onReady` で、`onError` は prop のままです。Vue ではタブは `v-model:activeTab` で、`ready` と `error` は emit です。
- Vue は `SpreadsheetToolbar` をパッケージのルートからエクスポートし、`./toolbar.vue` のサブパスは削除されました。React の `SpreadsheetToolbar` の別名 `Toolbar` も削除されました。どちらのアダプターも `./toolbar.css` を公開しなくなったので、リボンの CSS は `@libraz/formulon-cell/styles/toolbar.css` か、それを含む `@libraz/formulon-cell/styles.css` から読み込みます。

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
- [エンジンのアップグレード](/ja/guides/upgrading) — このリリースが必要とする `@libraz/formulon` の変更。
