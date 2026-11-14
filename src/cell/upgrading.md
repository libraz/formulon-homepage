---
title: Upgrading formulon-cell
description: What code built on formulon-cell 0.14 has to change for the next release, covering the mount, removed and moved exports, locale strings, command IDs, and the React and Vue adapters.
---

# Upgrading

formulon-cell is before 1.0, so a minor release may change the API incompatibly. The [CHANGELOG](https://github.com/libraz/formulon-cell/blob/main/packages/formulon-cell/CHANGELOG.md) marks each breaking change; this page sorts them by what a host has to edit.

## Moving from 0.14

The release requires `@libraz/formulon` 0.19, whose own changes are on [Upgrading](/guides/upgrading). The root entry now exports `mount()`, the `Workbook` and `Sheet` facade, the policy helpers and the types their signatures use; everything else moved to a subpath or became internal.

1. Pin the new versions of `@libraz/formulon-cell`, the adapter you use, and `@libraz/formulon`. `zustand` is now a dependency of formulon-cell rather than a peer, so drop it from your own dependencies unless you use it yourself.
2. Run the TypeScript compiler. A removed export, a removed `Strings` key or a renamed option is a compile error.
3. Search for the command IDs listed under [Command IDs](#command-ids); a string ID is not checked by the compiler.
4. Run your tests.

### Mounting and the instance {#mount}

| 0.14 | Now |
| --- | --- |
| `Spreadsheet.mount(host, { workbook: handle, features, toolbar: true })` | `mount(host, { workbook, ui: { profile, features }, toolbar: ribbon() })` |
| `presets.standard()` | `ui: { profile: 'standard' }`; `resolveSpreadsheetUiOptions({ profile: 'standard' }).features` from `/extensions` reads a profile's switches |
| `WorkbookHandle.createDefault()` / `loadBytes(bytes)` | `Workbook.createDefault()` / `Workbook.load(bytes)`, with cell and sheet methods on `workbook.sheet(ref)` |
| `handle.setCalcMode(mode)` / `setIterative(...)` | `workbook.setCalcMode(mode)` / `updateIterative({ enabled, maxIterations, maxChange })` |
| `copySheet(i, before, name)` | `sheet.copy({ insertBefore, newName })` |
| `instance.setTheme('ink')` and the other `set*` methods | `instance.update({ theme: 'ink' })`, with the keys `policy`, `viewport`, `contextMenu`, `overlays`, `ui`, `extensions`, `locale`, `theme`, `toolbar`, `workbook`, `uploadStatus` and `macroRecording`; `setFeatures` is `ui.features`, and `setPrinterProfiles` / `setPrinterProfileId` are `host.printerProfiles` / `host.printerProfileId` |
| `instance.openFormatDialog()` and the other `open*` methods, `closeFindReplace`, `closeWatchWindow`, `toggleWatchWindow` | `instance.dialogs.open(id)` / `dialogs.close(id)`; the ID is the method name without `open` and `Dialog`, as in `'format'`, `'dataValidation'` and `'pivotTable'` |
| `instance.followActiveHyperlink()` | `instance.commands.execute('openHyperlink')` |
| `instance.pasteSpecial`, `undo`, `redo`, `recalc`, `locale`, `use`, `remove`, `off` | `clipboard.pasteSpecial(options)`, `history.undo()`, `history.redo()`, `workbook.recalc()`, `i18n.locale`, `extensions.add`, `extensions.remove`, and the disposer `on` returns |
| `toggleSheetProtection`, `setSheetProtected`, `isSheetProtected` | `Sheet.protect`, `Sheet.unprotect`, `Sheet.getSheetProtection` |
| `addSlicer`, `removeSlicer` | `Sheet.addSlicer`, `Sheet.removeDrawing` |
| `tracePrecedents`, `traceDependents`, `clearTraces` | `instance.audit.tracePrecedents`, `audit.traceDependents`, `audit.clear` |
| `instance.commands.canSelect()` / `canCopy()` / `canExecute(intent)` | `commands.can({ kind: 'select' })`, `{ kind: 'copy' }`, `{ kind: 'edit', operation, at }` |
| `on('themeChange' \| 'localeChange')` | `on('update')`, whose `source` is `'user'` for a change made in the UI |
| `importCSV(store, wb, text, anchor)` | `instance.importCsv(text, { at })` |
| `exportCSV(state)` | `sheet.exportCsv({ range: instance.selection.get().range })` |
| `findAll(state, opts)` / `replaceAll(...)` | `sheet.findAll({ query, ... })` / `sheet.replaceAll({ query, replacement })`; the watch helpers are `instance.watches` |
| The `functions` mount option and `formula.evaluate` | LAMBDA defined names in the workbook; `formulaHints` describes calls for the cell editor |

`SpreadsheetInstance` is the class `mount()` returns. `instance.store`, `instance.formula` and `instance.features` have no replacement on it; `resolveSpreadsheetUiOptions` from `/extensions` resolves a profile's switches. `instance.toolbar` returns an `InstanceRibbon` (`activeTab`, `update`, `execute`, `focusActiveTab`, `on('change')`).

`instance.cells` replaces `CellRegistry`: `registerFormatter`, `unregisterFormatter`, `resolveDisplay`, `formatterIds` and `subscribe` are `add`, `remove`, `get`, `list` and `on('change')`, and a formatter is a `CellFormatter`. `instance.history` keeps `clear`; `canUndo`, `canRedo` and `canRepeat` are read-only properties, `undo()` and `redo()` return nothing, `repeat()` replaces `repeatLast()`, and `on('change')` replaces `subscribe`. Its other members are gone.

`ExtensionContext` carries `workbook`, `spreadsheet` (an `ExtensionSpreadsheet`) and the `I18n` view as `i18n`; `store`, `history`, `getWb`, `onWorkbookChange` and `ExtensionHandle.rebindWorkbook` are gone. `SpreadsheetUiOptions` has no `theme` (use the `theme` option) and no `advancedFeatures`: its switches are in `features`.

### Results of cell writes {#change-batch-result}

Every batch of cell writes returns one `ChangeBatchResult`: `status` is `'applied'` or `'refused'`, `applied` lists the `{ sheet, at }` cells whose content changed, `range` is the rectangle the batch wrote, and `rejections` holds the one `BatchRejection { sheet, at, code, reason }` that refused it. A batch is all or nothing.

- `applyChanges` writes nothing when any change is refused, and is decided by the interaction policy and sheet protection whatever its history mode, `'reset'` included. Ungated writes go through the `Sheet` setters and `Sheet.importCsv`.
- `importCSV`, `applyPasteSpecial`, `pasteLink`, `SpreadsheetInstance.pasteSpecial` and `clipboard.pasteSpecial` return a `ChangeBatchResult`; `ImportResult` and `PasteSpecialResult` are removed.
- The `'noop'` status is gone: a batch that changes nothing is `'applied'` with an empty `applied`. The `'rejected'` status is `'refused'`, `rejected` is `rejections`, and `revision` is read from the instance instead of the result.
- `InteractionPolicy.batchDenied`, `BatchDeniedMode` and the `moveCells` interaction operation are removed. A batch is refused by its first refused cell, and cut, drag-move and Insert Copied Cells are decided as the paste and insert they perform.
- `RecalcEvent.dirty` is `RecalcEvent.cells`, a list of `ChangedCell`. `BatchRejection.addr` is `sheet` and `at`, and `reason` is always set.

### Removed exports {#removed-exports}

Removed from the root entry:

| Removed group | Use instead |
| --- | --- |
| The legacy mount | `mount()` and `SpreadsheetInstance`; events are `on('change' \| 'cell' \| 'workbook' \| 'recalc' \| 'update' \| 'error')`, `selection.on('change')` and `i18n.on('change')` |
| `WorkbookHandle` and the engine-layer helpers and records | The `Workbook` and `Sheet` facade; engine types come from `@libraz/formulon` |
| The UI store and its mutators | None. The instance API reads and changes the same state |
| CSV helpers | `Sheet.importCsv` / `Sheet.exportCsv`, or `instance.importCsv` for the gated import |
| Custom-function registry types | LAMBDA defined names in the workbook; `formulaHints` for the cell editor's hints |
| Session-only sheet views, error-indicator helpers, compatibility report builders, and session slicers, charts and tables | The engine-backed `Sheet.addSlicer`, `Sheet.addChart` and `Sheet.addTable` |
| Interaction and history internals | `applyChanges`, `commands.can` / `commands.execute` and `instance.history` |
| Command helpers that took the store and a `WorkbookHandle` | `commands.execute`, `dialogs.open`, the `Workbook` / `Sheet` facade, `audit`, `watches` and `Sheet.findAll` / `replaceAll` |
| Ribbon, dialog and editor internals | `ribbon()` and `mountToolbar`; the public ribbon pieces are in `@libraz/formulon-cell/toolbar`, and the locale dictionaries (`de`, `en`, `fr`, `ja`, `ko`, `th`, `zh`) in `@libraz/formulon-cell/i18n/<locale>` |

<details>
<summary>The legacy mount: 17 names</summary>

`CellChangeEvent`, `DefaultDynamicDropdownsOptions`, `LegacyRecalcEvent`, `LegacySpreadsheetEvents`, `LegacySpreadsheetInstance`, `LocaleChangeEvent`, `MountOptions`, `SelectionChangeEvent`, `Spreadsheet`, `SpreadsheetEventHandler`, `SpreadsheetEventName`, `SpreadsheetEvents`, `ThemeChangeEvent`, `ToolbarInstance`, `ToolbarInstanceRef`, `WorkbookChangeEvent`, `createDefaultDynamicDropdownsCtx`

</details>

<details>
<summary>`WorkbookHandle` and the engine-layer helpers and records: 67 names</summary>

`Addr`, `CellInput`, `CellPatch`, `CellPatchAtomicResult`, `CellSnapshot`, `CellValue`, `ChangeListener`, `EngineCapabilities`, `FileLossEntry`, `FileLossId`, `FileLossPhase`, `FunctionMetadataResult`, `LOCALE_TAGS`, `LoadDiagnostics`, `LoadOptions`, `PIVOT_SHOW_AS_BASE_NEXT`, `PIVOT_SHOW_AS_BASE_PREVIOUS`, `PhoneticProperties`, `PhoneticRun`, `PivotAggregation`, `PivotAxis`, `PivotCalendar`, `PivotCell`, `PivotDataFieldSpec`, `PivotDateGrouping`, `PivotFieldSpec`, `PivotFilterSpec`, `PivotFilterType`, `PivotFilterValueKind`, `PivotLayoutResult`, `PivotShowValuesAs`, `PivotSortOrder`, `PivotTableSummary`, `Range`, `RangeInput`, `SaveDiagnostics`, `SheetVisibility`, `SpreadsheetCompatibilityId`, `SpreadsheetCompatibilityItem`, `SpreadsheetCompatibilityStatus`, `SpreadsheetCompatibilitySummary`, `SpreadsheetProfileId`, `WORKBOOK_OBJECT_KINDS`, `WorkbookHandle`, `WorkbookHandlePivotMethods`, `WorkbookObjectKind`, `WorkbookObjectRecord`, `WorkbookSaveOptions`, `classifyWorkbookObjectPath`, `fileLossEntries`, `formatCell`, `hasLoadLosses`, `hydrateTableOverlaysFromEngine`, `isSpreadsheetFeatureAvailable`, `isSpreadsheetFeatureWritable`, `isUsingStub`, `listWorkbookObjects`, `spreadsheetCompatibilityItem`, `spreadsheetCompatibilityStatus`, `summarizePivotTables`, `summarizeSpreadsheetCompatibility`, `tableOverlaysFromEngine`, `workbookObjectExtension`, `workbookObjectKindCounts`, `workbookObjectKindLabel`, `workbookObjectName`, `workbookObjectsByKind`

</details>

<details>
<summary>The UI store and its mutators: 51 names</summary>

`CellAlign`, `CellBorderSide`, `CellBorderStyle`, `CellBorders`, `CellFormat`, `CellGradientFill`, `CellGradientStop`, `CellVAlign`, `CellValidation`, `ChartsSlice`, `ConditionalIconRef`, `ConditionalIconSet`, `ConditionalRule`, `ConditionalScalePoint`, `ConditionalSlice`, `CustomCellStyle`, `ErrorIndicatorSlice`, `FormatSlice`, `MergesSlice`, `NegativeStyle`, `NumFmt`, `PageMargins`, `PageOrientation`, `PageSetup`, `PageSetupSlice`, `PaperSize`, `ProtectionSlice`, `SessionChart`, `SessionChartKind`, `SessionChartUnsupportedReason`, `SlicerNativeSettings`, `SlicerSpec`, `SlicersSlice`, `Sparkline`, `SparklineGroupSettings`, `SparklineKind`, `SparklineSlice`, `SpreadsheetStore`, `State`, `StatusAggKey`, `ThreadedCommentsSlice`, `TracesSlice`, `ValidationErrorStyle`, `ValidationListSource`, `ValidationMeta`, `ValidationOp`, `WatchSlice`, `WorkbookViewMode`, `createSpreadsheetStore`, `getPageSetup`, `mutators`

</details>

<details>
<summary>CSV helpers: 4 names</summary>

`ExportOptions`, `ImportCSVOptions`, `exportCSV`, `importCSV`

</details>

<details>
<summary>Custom-function registry types: 4 names</summary>

`CustomFunction`, `CustomFunctionMeta`, `CustomFunctionReturn`, `FormulaRegistry`

</details>

<details>
<summary>Session-only sheet views, error-indicator helpers, compatibility report builders, and session slicers, charts and tables: 69 names</summary>

`ChartMutationAuthorization`, `ChartPlacement`, `CreateSessionChartOptions`, `CreateSlicerOptions`, `CreateSlicerResult`, `CustomTableStyle`, `FormatAsTableOptions`, `SessionChartLabels`, `SessionChartPatch`, `SessionChartSeriesInput`, `SessionChartsHandle`, `SheetView`, `SheetViewPatch`, `SheetViewSnapshotInput`, `SheetViewSort`, `SheetViewStoreResult`, `TableColumnTotals`, `TableNameError`, `TableOverlay`, `TableOverlayPatch`, `TableStyle`, `TableTotalsFunction`, `activateSheetView`, `addSessionChartSeries`, `applySheetView`, `captureSheetView`, `clearIgnoredCellErrors`, `clearSessionChart`, `clearSessionChartsInRange`, `clearSlicerSelection`, `clearTable`, `clearTablesInRange`, `createSessionChart`, `createSlicer`, `defaultTableOverlay`, `deleteSheetView`, `engineTableOverlays`, `findSheetView`, `findSlicerTable`, `formatAsTable`, `ignoreCellError`, `isBandedRow`, `isCellErrorIgnored`, `isHeaderRow`, `isTotalRow`, `listSessionCharts`, `listSlicerValues`, `listSlicers`, `listTableOverlays`, `recomputeSlicerFilters`, `removeSessionChartSeries`, `removeSlicer`, `removeTable`, `resolveSlicerSpec`, `restoreCellErrorIndicator`, `saveSheetView`, `sessionChartById`, `sessionChartsForRange`, `sessionTableOverlays`, `setSlicerSelected`, `tableForCell`, `tableOverlayAt`, `tableOverlayById`, `toggleCellErrorIgnored`, `updateSessionChart`, `updateSlicer`, `updateTableOverlay`, `upsertSheetView`, `upsertTable`

</details>

<details>
<summary>Interaction and history internals: 15 names</summary>

`CellBatchCommand`, `CellBatchOperation`, `CellChangeInput`, `HistoryEntry`, `HistoryTransaction`, `HostCellChangeInput`, `InteractionController`, `InteractionControllerOptions`, `OperationEffect`, `OperationIntent`, `Origin`, `canRedo`, `canUndo`, `redo`, `undo`

</details>

<details>
<summary>Command helpers that took the store and a `WorkbookHandle`: 134 names</summary>

`ActiveSignature`, `AllowedEditRangeOptions`, `AutoSumFunction`, `AutofitOptions`, `BorderPreset`, `BuildPrintDocumentOptions`, `CSVDelimiter`, `CSVEncodeOptions`, `CSVParseOptions`, `ClipboardCell`, `ClipboardSnapshot`, `CommentEntry`, `CopyResult`, `CreatePivotTableOptions`, `CreatePivotTableResult`, `DefinedNameAttrs`, `DefinedNameDeleteResult`, `DefinedNameEntry`, `DefinedNameMutationResult`, `ExternalLinkKind`, `ExternalLinkRecord`, `ExternalLinksSummary`, `FUNCTION_SIGNATURES`, `FindMatch`, `FindOptions`, `FormulaScanOptions`, `HyperlinkEntry`, `MarginPreset`, `PageSetupEntry`, `PageSetupPatch`, `PasteOperation`, `PasteSpecialOptions`, `PasteWhat`, `PivotFieldItemVisibility`, `PivotSourceField`, `PrintDocument`, `QuickAnalysisAction`, `QuickAnalysisActionId`, `QuickAnalysisGroup`, `QuickAnalysisInput`, `RibbonFillAction`, `STATUS_AGGREGATE_KEYS`, `SelectionStats`, `SheetProtectionOptions`, `SparklineEntry`, `StatusAggregateEntry`, `TableOption`, `TableRenameResult`, `WORKBOOK_SAVE_FORMATS`, `WorkbookSaveFormat`, `WorkbookSaveLoss`, `WorkbookSaveOutcome`, `XlsbContentLossId`, `addAllowedEditRange`, `addConditionalRule`, `addSheet`, `addTraceArrow`, `applyPasteSpecial`, `applyTextScriptToRange`, `autoSum`, `autofitColWidth`, `autofitColsWidth`, `autofitRowHeight`, `autofitRowsHeight`, `buildPrintDocument`, `clearConditionalRules`, `clearConditionalRulesInRange`, `clearFormat`, `clearHyperlink`, `clearSparkline`, `clearSparklinesInRange`, `clearTraceArrows`, `clearWatchedCells`, `conditionalRulesForRange`, `copy`, `countUniqueRangeCells`, `createPivotTableFromRange`, `cut`, `deleteCols`, `deleteDefinedName`, `deleteRows`, `enabledQuickAnalysisActions`, `findActiveSignature`, `findAll`, `formatNumber`, `hyperlinkAt`, `insertCols`, `insertRows`, `isQuickAnalysisActionEnabled`, `isSheetProtected`, `isWatched`, `listComments`, `listConditionalRules`, `listDefinedNames`, `listEngineHyperlinks`, `listExternalLinks`, `listHyperlinks`, `listPageSetups`, `listSparklines`, `pageSetupForSheet`, `pasteLink`, `protectedSheetPassword`, `quickAnalysisActionById`, `removeConditionalRuleAt`, `removeDuplicates`, `renameActiveTable`, `replaceAll`, `resetPageSetup`, `resolvePrinterProfileBounds`, `setHyperlink`, `setPageSetup`, `setPrintTitleCols`, `setPrintTitleRows`, `setProtectedSheet`, `setRowsHeight`, `setSparkline`, `setTableColumnFunction`, `setWatchWindowOpen`, `sparklineAt`, `statusAggregateValue`, `suggestFunctions`, `summarizeExternalLinks`, `textToColumns`, `toggleProtectedSheet`, `toggleTableOption`, `toggleWatchCell`, `traceDependents`, `tracePrecedents`, `unwatchCell`, `upsertDefinedName`, `visibleStatusAggregates`, `watchCell`, `whenSheetPasswordsHashed`, `writeWorkbook`

</details>

<details>
<summary>Ribbon, dialog and editor internals: 118 names</summary>

`ActiveState`, `ApplyRibbonCommandDeps`, `ArgHelperLabels`, `AutoSumFormulaName`, `AutocompleteLabels`, `BORDER_PRESETS`, `BORDER_STYLES`, `CellEditorHandle`, `ConditionalApplyFormatControls`, `ConditionalApplyFormatLabels`, `ConditionalApplyFormatOptions`, `ConditionalDialogOpenOptions`, `ConditionalFormatDialogStyle`, `ConditionalFormatStyleOption`, `ConditionalFormatStyleStrings`, `ContextMenuDeps`, `DYNAMIC_RIBBON_DROPDOWN_HANDLER_ATTRS`, `DYNAMIC_RIBBON_DROPDOWN_HANDLER_DATASET_KEYS`, `DYNAMIC_RIBBON_DROPDOWN_MENU_REFRESHERS`, `DynamicDropdownMenuRefresherKey`, `DynamicDropdownsApi`, `DynamicDropdownsCtx`, `DynamicDropdownsUiTheme`, `EMPTY_ACTIVE_STATE`, `ErrorTriangleHit`, `ErrorTriangleKind`, `FONT_FAMILIES`, `FONT_SIZES`, `FUNCTION_DESCRIPTIONS`, `FunctionCategory`, `FxDialogOpenOptions`, `GridHitState`, `RIBBON_KEYSHORTCUTS`, `RIBBON_TAB_LABELS`, `RangePickerControlOptions`, `ReportDialogLabels`, `ReportItem`, `ReportOptions`, `ResolvedTheme`, `ReviewCell`, `ReviewCellValue`, `RibbonActivationEntry`, `RibbonActivationKind`, `RibbonActivationSpec`, `RibbonCommandTableMutator`, `RibbonDropdownSpec`, `RibbonFillSeriesMode`, `RibbonMenuFactory`, `RibbonMenus`, `RibbonRenderHelpers`, `RibbonReportItem`, `RibbonReportLang`, `RibbonRuntime`, `RibbonUiState`, `SHAPE_CONTEXTUAL_RIBBON_TABS`, `ScriptCommand`, `SpreadsheetCompatibilityReportItem`, `TABLE_CONTEXTUAL_RIBBON_TABS`, `TableVariantId`, `ToolbarLang`, `ToolbarMenuText`, `ToolbarText`, `TotalsChevron`, `ValidationChevron`, `analyzeAccessibilityCells`, `analyzeSpellingCells`, `appendConditionalApplyFormatControls`, `applyConditionalStylePreview`, `applyPatchToConditionalApplyControls`, `applyPresetPatchToConditionalApplyControls`, `applyRibbonCommand`, `attachContextMenu`, `attachRangePickerButton`, `buildFileLossReport`, `buildSpreadsheetCompatibilityReport`, `collectConditionalApplyPatch`, `conditionalStyleFromValue`, `conditionalStyleOptions`, `createDynamicDropdowns`, `de`, `dictionaries`, `dictionaryLocaleFor`, `en`, `fr`, `full`, `gridHitState`, `isRibbonActivatableCommand`, `ja`, `ko`, `localizeBorderPresets`, `localizeBorderStyles`, `minimal`, `openDataTableDialog`, `parseScriptCommand`, `presets`, `projectActiveState`, `projectDisabledState`, `reportDialogLabels`, `resolveFlags`, `resolveTheme`, `ribbonActivatableCommandIds`, `ribbonActivatableCommands`, `ribbonActivatableSurfaceCommandIds`, `ribbonActivatableSurfaceCommands`, `ribbonActivationCategories`, `ribbonActivationCommandIds`, `ribbonActivationEntries`, `ribbonActivationEntriesForCommands`, `ribbonActivationForCommand`, `ribbonSurfaceCommandIds`, `ribbonSurfaceCommands`, `ribbonTabLabel`, `showConditionalFormatCustomStyleDialog`, `showReport`, `standard`, `th`, `updateRangePickerLabel`, `zh`

</details>

`inferPivotFieldItems` and `inferPivotSourceFields` are removed too; `PivotCache.listFields` and `listFieldSharedItems` read the fields and items of an existing cache. `openHostMenuFirstDropdown`, `chooseWorkbookSaveFormat` and `workbookSaveFormats` are gone; `SAVE_FORMATS` and `SaveFormat` are exported from the root. `saveWorkbookWithPrompts` and `SaveWorkbookWithPromptsOptions` became `saveWithPrompts(spreadsheet, { format, host })` and `SaveWithPromptsOptions` in `@libraz/formulon-cell/toolbar`.

### Moved exports {#moved-exports}

These names keep their meaning and are imported from a subpath:

<details>
<summary>Moved to `@libraz/formulon-cell/toolbar`: 28 names</summary>

`BuildRibbonModelOptions`, `BuildRibbonSearchIndexOptions`, `CHART_CONTEXTUAL_RIBBON_TABS`, `CONTEXTUAL_RIBBON_TABS`, `DisabledReasonProjectionOptions`, `EXCEL365_MAC_RIBBON_TABS`, `EXCEL365_STANDARD_RIBBON_TABS`, `ExcelRibbonIconName`, `MountToolbarOptions`, `OPTIONAL_RIBBON_TABS`, `PICTURE_CONTEXTUAL_RIBBON_TABS`, `RIBBON_TABS`, `RibbonCommand`, `RibbonDisplayMode`, `RibbonGroupModel`, `RibbonHooks`, `RibbonOption`, `RibbonProfile`, `RibbonSearchItem`, `RibbonSearchItemKind`, `RibbonSearchUsagePrior`, `RibbonTab`, `RibbonTabModel`, `buildRibbonModel`, `buildRibbonSearchIndex`, `createExcelRibbonSvg`, `projectDisabledReason`, `queryRibbonSearchIndex`

</details>

<details>
<summary>Moved to `@libraz/formulon-cell/extensions`: 34 names</summary>

`ALL_FEATURE_IDS`, `Extension`, `ExtensionContext`, `ExtensionHandle`, `ExtensionInput`, `FeatureFlags`, `FeatureId`, `ResolvedSpreadsheetUiOptions`, `allBuiltIns`, `charts`, `clipboard`, `conditionalDialog`, `contextMenu`, `findReplace`, `formatDialog`, `formatPainter`, `goToSpecialDialog`, `hoverComment`, `hyperlinkDialog`, `isFeatureDefaultOff`, `iterativeDialog`, `namedRangeDialog`, `pageSetupDialog`, `pasteSpecial`, `pivotTableDialog`, `quickAnalysis`, `resolveSpreadsheetUiOptions`, `slicer`, `statusBar`, `validationList`, `viewToolbar`, `watchWindow`, `wheel`, `workbookObjects`

</details>

<details>
<summary>Moved to `@libraz/formulon-cell/charts`: 34 names</summary>

`CategoryChartData`, `CategoryChartSeries`, `ChartAxisSpec`, `ChartData`, `ChartDataLabelSpec`, `ChartDataLabelsSpec`, `ChartEmptyCellMode`, `ChartFillSpec`, `ChartFilterSpec`, `ChartGrouping`, `ChartKind`, `ChartLabelPosition`, `ChartLegendSpec`, `ChartLineSpec`, `ChartMarkerSpec`, `ChartPlotBounds`, `ChartPointState`, `ChartPointStyleSpec`, `ChartPrimitive`, `ChartPrimitiveRole`, `ChartPrimitiveTag`, `ChartScatterStyle`, `ChartScene`, `ChartSeriesDirection`, `ChartSeriesStyleSpec`, `ChartSpec`, `ChartValueFormatter`, `XYChartData`, `XYChartPoint`, `XYChartSeries`, `formatChartNumber`, `formatChartValue`, `layoutChart`, `layoutUnsupportedChart`

</details>

`@libraz/formulon-cell/extensions` no longer exports `presets`, `full`, `minimal` and `standard` (use `ui.profile`, or `resolveSpreadsheetUiOptions({ profile }).features`), `resolveFlags`, `DEFAULT_OFF_FEATURE_IDS` (use `isFeatureDefaultOff`), `dedupeById`, `flattenExtensions` and `sortByPriority`. `resolveSpreadsheetPlatform` and the UI option types are exported from the root entry only.

`MountToolbarOptions` keeps `hooks`, `ribbonTabs`, `activeTab` and `formulaBarVisible`, and gains `displayMode` and `signal`; its other options are gone. The callbacks `onTabChange`, `onCollapsedChange`, `onDisplayModeChange`, `onBackstageOpenChange` and `onFormulaBarChange` are `Toolbar.on('change')`, whose state holds `activeTab`, `displayMode`, `formulaBarVisible` and `backstageOpen`, and `Toolbar.update(patch)` sets the same fields after mount. `onThemeChange` is the instance's `on('update')`.

In `@libraz/formulon-cell/charts`, `CategoryChartData.categories` is a list of `ChartCategory` (`{ id?, label }`), so `categoryIds` is gone, and `categoryFormatCode` is `categoryNumberFormat`. `CategoryChartSeries.values` and `states` are `points`, a list of `CategoryChartPoint` (`{ value, state? }`). `formatCode` is `numberFormat` on `CategoryChartSeries` and `XYChartSeries`, `xFormatCode` is `xNumberFormat`, and the `DataLabelSpec` alias is gone in favour of `ChartDataLabelSpec`.

### Locale files and `Strings` {#strings}

`@libraz/formulon-cell/i18n/*` resolves to the locale files only: `de`, `en`, `fr`, `ja`, `ko`, `th` and `zh`, each exporting its `Strings` as the default export and under its own name.

| Former path | Now |
| --- | --- |
| `i18n/controller` (`createI18nController`, `I18nController`, `I18nControllerInit`) | No replacement; `instance.i18n` is the `I18n` view (`locale`, `strings`, `override`, `on('change')`) |
| `i18n/locales` | `BUILT_IN_LOCALES` and `Locale` from the root; `BuiltInLocale`, `isBuiltInLocale` and `builtInLocaleFor` are gone |
| `i18n/strings` | The `Strings` and `DeepPartial` types from the root, the dictionaries from the locale files; `dictionaries`, `defaultStrings`, `dictionaryLocaleFor` and `mergeStrings` are gone |
| `i18n/locale-for-strings` (`bundledLocaleForStrings`) | No replacement |

`Strings` has a required `mac` section, and the seven Mac sections moved under it with their keys unchanged: `macData` → `mac.data`, `macSparkline` → `mac.sparkline`, `macSlicer` → `mac.slicer`, `macWorkbookStats` → `mac.workbookStats`, `macInk` → `mac.ink`, `macContextMenu` → `mac.contextMenu` and `macHomeRibbon` → `mac.homeRibbon`. A host that passes a complete `Strings` object, such as its own locale pack, adds `mac` and the other new keys; a built-in locale file shows the full shape.

Six keys moved to the section of their dialog:

| Former key | Now |
| --- | --- |
| `ribbonMenu.insertShiftDown` | `cellShiftDialog.shiftDown` |
| `ribbonMenu.insertShiftRight` | `cellShiftDialog.shiftRight` |
| `ribbonMenu.deleteShiftUp` | `cellShiftDialog.shiftUp` |
| `ribbonMenu.deleteShiftLeft` | `cellShiftDialog.shiftLeft` |
| `ribbonMenu.rowHeightLabel` | `dimensionDialog.rowHeightLabel` |
| `ribbonMenu.colWidthLabel` | `dimensionDialog.colWidthLabel` |

Keys that no part of the UI reads were removed. A locale pack or a `strings` override that still sets one fails the `Strings` type check; delete the key.

| Section | Removed keys |
| --- | --- |
| `ribbonMenu` | 59 keys: status and prompt messages (sort, print area, page breaks, sheet background, print titles, defined names, Text to Columns, Remove Duplicates, workbook protection), the `cellStyle*` names, the `tableStyle*` option labels, the four `createFromSelection` edge names, `pivotTableStyleCustom`, `scriptCommandPrompt`, `scriptCommandInvalid` |
| `pivotTableDialog` | 35 keys: the `filterDialog` and `filterCondition*` strings, `showValuesAsRunningTotalInRow`, `showValuesAsRunningTotalInColumn`, `engineFailed` |
| `conditionalMenu` | `dataBarSolidGray` and the six `colorScale*` preset names |
| `toolbar` | `formatPainterStickyHint`, `freezePanesMenu`, `freezeFirstRow`, `freezeFirstCol`, `freezeAtSelection` |
| `ribbon` | `manageRules`, `editComment`, `borderPattern`, `previousCommentOrNoteTitle`, `nextCommentOrNoteTitle` |
| `reviewReports` | `repeatedWord`, `repeatedSpaces`, `spaceBeforePunctuation`, `lowercaseSentence`, `typo` |
| `contextMenu` | `insertComment`, `deleteComment`, `pivotShowFieldList` |
| `cfRulesDialog` | `headerPriority`, `headerType`, `headerRange` |
| `namedRangeDialog` | `scopeWorkbookOnly`, `errorEngineFailed`, `confirmDeleteTitle` |
| `conditionalDialog` | `rangeAuto`, `formatPlain` |
| `workbookObjects` | `backToWorkbookObjects`, `pivotAvailableFields` |
| `findReplace` | `replaceLabel`, `lookInRequiresFindTab` |
| `formatDialog`, `backstage`, `goToDialog` | `formatDialog.validationListSource`, `backstage.statusValue`, `goToDialog.selectionTooLarge` |
| `mac` | `mac.data.consolidate.sourcesHint`, `mac.data.subtotal.unsupportedOption`, `mac.sparkline.outOfBounds`, `mac.slicer.table`, `mac.slicer.chooseTableAndColumn`, `mac.contextMenu.editPhonetic` |

### Command IDs {#command-ids}

`CommandId` is the type of the IDs `commands.execute` and `commands.can` take. These IDs are gone:

| Removed ID | Use instead |
| --- | --- |
| `mac.view.zeros` | Zero values is in the Mac Preferences window: `dialogs.open('preferences')` opens it on its View pane. The default profile keeps `viewZeros`, and there `dialogs.open('preferences')` throws `unsupported-platform` |
| `mac.view.sheetViewSave`, `mac.view.sheetViewDelete` | `mac.view.sheetViewNew`, `mac.view.sheetViewKeep`, `mac.view.sheetViewExit`, `mac.view.sheetViewOptions` |
| `mac.view.show` | One command per control: `mac.view.navigation`, `mac.view.ruler`, `mac.view.gridlines`, `mac.view.formulaBar`, `mac.view.headings`, `mac.view.dataTypeIcons`, `mac.view.cellFocus` |
| `mac.automate.gallery` | The View Scripts menu; View Scripts › Samples opens the same script list |
| `showHideNoteReview`, `showAllNotesReview` | `notesReview`, the Notes menu of the default profile's Review tab; `showCommentsReview` is Show Comments |

The menu factory keys `reviewComments` and `reviewNewComment` give way to `reviewNotes`. The Freeze Panes menu's first entry has the menu item ID `mac.view.freeze.panes`. An interaction policy that checked a Mac ribbon button's ID when a slicer or sparklines were added through the instance API checks `slicerInsert` and `sparklineInsert` instead.

### React and Vue adapters {#adapters}

- The adapters no longer re-export anything from `@libraz/formulon-cell`. Import `SpreadsheetInstance`, `ThemeName`, `InteractionPolicy`, `viewerPolicy` and the other core names from `@libraz/formulon-cell`, and `RibbonTab`, `RIBBON_TABS` and `EXCEL365_STANDARD_RIBBON_TABS` from `@libraz/formulon-cell/toolbar`. The React root exports `Spreadsheet`, `SpreadsheetToolbar`, `useSpreadsheet`, `useSelection`, `useI18n`, `useSpreadsheetEvent` and the types `SpreadsheetProps`, `SpreadsheetRef` and `SpreadsheetToolbarProps`. The Vue root exports the same components and composables and the types `SpreadsheetProps`, `SpreadsheetEmits`, `SpreadsheetExposed`, `SpreadsheetToolbarProps` and `SpreadsheetToolbarEmits`.
- The `Spreadsheet` props are the `SpreadsheetOptions` keys plus the adapter's own: React `className`, `style`, `children` and `errorFallback`; Vue `class`, `style`, `errorFallback` and a default slot that receives `{ spreadsheet }`. Every key except `seed` and `signal` is applied to the live instance with `update` when it changes, so an inline object literal no longer remounts, and an option `update` refuses is reported to `onError` (React) or `@error` (Vue).
- Props that moved with the options: `features` is `ui.features`; `getWorkbookName`, `printerProfiles`, `printerProfileId`, `refreshPrinterProfiles`, `captureScreenClip` and `getFunctionArgumentHelp` are `host.workbookName`, `host.printerProfiles`, `host.printerProfileId`, `host.refreshPrinterProfiles`, `host.captureScreenClip` and `host.functionArgumentHelp`; `toolbar` takes `ribbon()` or `null` in place of `true` or `MountToolbarOptions`; `workbook` takes a `Workbook`. The `functions` prop is gone.
- React events are `onReady`, `onChange`, `onCell`, `onWorkbook`, `onRecalc`, `onUpdate`, `onSelectionChange`, `onLocaleChange` and `onError`: `onChangeBatch` is `onChange`, `onCellChange` is `onCell`, `onWorkbookChange` is `onWorkbook`, and `onThemeChange` is `onUpdate`. Vue emits are `ready`, `change`, `cell`, `workbook`, `recalc`, `update`, `selectionChange`, `localeChange` and `error`: `change-batch` is `change`, `cellChange` is `cell`, `workbookChange` is `workbook`, and `themeChange` is `update`.
- A React ref and a Vue template ref hold `{ spreadsheet }`, the mounted `SpreadsheetInstance` or `null`; the `instance` field is renamed.
- `useSpreadsheet(spreadsheet, selector)`, `useSelection`, `useI18n` and `useSpreadsheetEvent` take the instance or `null` and return `null` until it is mounted and while it is disposed. The fallback-value argument and the placeholder `'ja'` locale are gone, and the selector receives the `SpreadsheetInstance`. In Vue the composables accept a ref, a getter or a plain value and return a ref; `useI18n` returns one ref of `{ locale, strings }`.
- `SpreadsheetToolbar` takes `spreadsheet` in place of `instance`, and one `hooks: RibbonHooks` object in place of `onSpellingReview`, `onAccessibilityCheck`, `onRunScript`, `onDrawPen`, `onDrawEraser`, `onTranslate`, `onAddIn` and `dropdownActions`. Its `locale` prop is gone because the ribbon follows the instance. Adding or removing a hook remounts the ribbon; a new function identity is picked up in place. In React the tab is `activeTab` with `onTabChange` (or `defaultActiveTab`), `onToolbarReady` is `onReady`, which receives the `Toolbar` or `null`, and `onError` stays a prop. In Vue the tab is `v-model:activeTab`, and `ready` and `error` are emits.
- Vue exports `SpreadsheetToolbar` from the package root, and the `./toolbar.vue` subpath is removed. React's `Toolbar` alias of `SpreadsheetToolbar` is removed. Neither adapter exposes `./toolbar.css`; load the ribbon CSS from `@libraz/formulon-cell/styles/toolbar.css`, or `@libraz/formulon-cell/styles.css`, which includes it.

| 0.14 | Now |
| --- | --- |
| `import { SpreadsheetInstance } from '@libraz/formulon-cell-react'` (or `-vue`) | `import { SpreadsheetInstance } from '@libraz/formulon-cell'` |
| `<Spreadsheet ref>` → `.instance` | `.spreadsheet` |
| `<SpreadsheetToolbar instance={...} />` | `<SpreadsheetToolbar spreadsheet={...} />` |
| `import '@libraz/formulon-cell-react/toolbar.css'` | `import '@libraz/formulon-cell/styles/toolbar.css'` |

## Read next

- [API surface](/cell/api) — the entry points and the live instance.
- [React and Vue adapters](/cell/frameworks) — the components, props and hooks.
- [Internationalization](/cell/i18n) — locale files and `Strings` overrides.
- [Upgrading the engine](/guides/upgrading) — the `@libraz/formulon` changes this release requires.
