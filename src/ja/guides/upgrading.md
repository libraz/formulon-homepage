---
description: 1.0 より前の Formulon のバージョン方針と、JavaScript・Python・C・CLI のコードを 0.19 リリースへ移行する手順、名前の変更、動作の変更をまとめます。
---

# アップグレード

## バージョン方針

Formulon は 1.0 より前の段階です。マイナーリリース（0.18 から 0.19 など）では API が非互換に変わることがあります。パッチリリース（0.19.0 から 0.19.1 など）では変わりません。破壊的な変更はすべて [CHANGELOG](https://github.com/libraz/formulon/blob/main/CHANGELOG.md) の BREAKING に載り、旧名と現在の名前の対応表が付きます。正確なバージョンを指定してインストールし、移行の前に、今のバージョンから新しいバージョンまでの CHANGELOG を読んでください。

## 0.19 への移行

0.19 リリースには、3 組の破壊的な変更があります。1 組目は、新しい命名、`Sheet` ハンドルのクラス、状態を返す代わりに例外を投げる呼び出しで、CHANGELOG の Name migration と Sheet handles に書かれています。2 組目は、パッチ、部分更新、引数の形を JavaScript と Python でそろえるものです。3 組目は、値の読み取りと入力の方法、色と構文エラーの報告、パーツ単位のメンバーの置き場所を変えるものです。このページは 2 組目と 3 組目を扱います。背景の規則は [API の規約](/ja/guides/api-conventions) にあります。削除された形に別名は残していません。

1. 新しいバージョンを指定してインストールします。
2. TypeScript ではコンパイラーを実行します。下の表のキーや型の名前の変更は、ほとんどがコンパイルエラーになります。
3. 型のない JavaScript と Python では、表のパターンをコード内で検索します。実行時にだけ失敗する変更もあります。未知のキーは `TypeError` になり、旧名のキーワード引数を渡した呼び出しも `TypeError` です。
4. テストを実行します。

### JavaScript

| 変更前 | 現在 |
| --- | --- |
| `table.update({ rect, ... })`（型は `TableUpdateInput`） | `table.update({ range, ... })`（型は `TablePatch`）。`range` は A1 文字列か、テーブル自身のシートの `SheetRect` |
| `TableProperties.headerRowCount`、`totalsRowCount`（数値） | `headerRow`、`totalsRow`（真偽値）。`TableInput` と同じ名前 |
| `updateSparklineGroup(index, spec)` と `updateProtectedRange(ref, spec)` は、省略したフィールドを既定値に戻していた | 部分更新。省略したキーは値が保たれ、`ranges` や `sparklines` を省略すると保存済みのものが残る。空の配列は `InvalidArgument` |
| パッチや入力レコードの未知のキーは無視されていた | 未知のキーは、どの深さでも `TypeError` |
| オプション（`Pivot.addFieldItem` の options）、`CivilTime` オブジェクト（`setPinnedNow`、`convertCivilToSerial`）、`Color` オブジェクト（`setTabColor`）の綴り違いのキーは無視されていた | 他のレコードと同じく `TypeError` |
| `PivotAxis.Col`、`ChartBarDirection.Col`、`PivotShowValuesAs.PercentOfCol`・`RunningTotalInCol`・`PercentOfParentCol` | `PivotAxis.Column`、`ChartBarDirection.Column`、`PercentOfColumn`・`RunningTotalInColumn`・`PercentOfParentColumn`。`Col` が残るのは `firstCol` のような座標の名前だけ |
| `table.update({ totalsRow: true })` は最後のデータ行を集計で上書きしていた | 範囲が 1 行広がり、集計はその下の新しい行に入る。`totalsRow: false` で 1 行縮む。その行が埋まっている場合やテーブルがグリッドの最終行で終わる場合は `PreconditionFailed` で、何も変わらない |
| 既存の `A1:B2` に重なる `ws.addMerge('B2:C3')` は両方を保存していた | `AlreadyExists`。`addMerge` は保存した `CellRect` を返す |
| `listLocaleErrorNames()` | 削除。エラー名は `getLocaleFacts` が持つ |
| `addCfRule` は何も返さず、`updateCfRule` と `removeCfRule` は位置を取った。`addProtectedRange` も何も返さなかった | `addCfRule` は `CfRuleId`、`addProtectedRange` は名前を返し、どちらのコレクションもそのキーで指定する（ルールは位置も引き続き使える） |
| 消去できないキーへの `null`（`Shape.update` は無視していた） | `TypeError`。`null` を受け付けるのは消去できるキーだけで、図形のパッチには消去できるキーがない |
| `ShapeInput`、`SlicerInput` とそのパッチの、平らな `anchorKind`、`fromRow`、`toRow`、オフセット、サイズのキーと、`row` / `col` を持つ `addPicture` の `anchor` | ネストした 1 つの `anchor`: `{ kind?, editAs?, fromRow, fromCol, toRow, toCol, ... }`。平らなキーは `TypeError` で、`kind` を省略すると操作の既定（画像は 1 セル、グラフ・図形・スライサーは 2 セル）になる |
| `picture.rename(name)`、`chart.rename(name)`、`shape.rename(name)`、`picture.setAnchor(anchor)`、`chart.setAnchor(anchor)` | どの描画でも `drawing.update({ name, description, hidden, anchor })`。アンカーはキーごとにマージされ、省略したキーと省略した `kind` は現在の値を保つ。`Shape.update` と `Slicer.update` は固有のキーに加えて同じキーを受け取る。`slicer.update({ name })` は `PreconditionFailed` |
| `AnchorKind` と `AnchorEditAs` の数値（`OneCell` 0、`TwoCell` 1、`Absolute` 2） | `Default` が 0 になり、`OneCell`、`TwoCell`、`Absolute` は 1、2、3。固有の塗りや線がない図形は、`Unset` や `null` だったところが `ShapePaint.Default` で読める |
| `ChartDataSource.kind` は文字列だった | `ChartSourceKind` の数値。`None` は 0、`Ref` は 1、`Literal` は 2 |
| `pivot.addFieldSharedItem(field, cacheIndex, false)` | `pivot.addFieldSharedItem(field, cacheIndex, { visible: false })` |
| `cache.setWorksheetSource({ present: true, ref, sheet })` と `{ present: false }` | `cache.setWorksheetSource({ range, sheet, name })` と `cache.setWorksheetSource(null)`。`range` は `SheetRect` か A1 形式の範囲で、`sheet` はシート名のない範囲を修飾する。`getWorksheetSource()` はキャッシュにソースがなければ `null`、あれば `{ range, sheet, name }` を返し、`range` は `SheetRect` か `null` |
| `pivot.setAnchor(rect)` | 引数名が `range` になった。型は変わらない |
| `ChartSeries.index`、`ChartDataSeries.index`、`ChartUnresolved.seriesIndex`、`seriesIndex` 引数 | `seriesId`。`addSeries` が返す。データ点の `index` は変わらない |
| `ExternalLink.index`、`PivotFieldInput.sourceName`、`axis` と `fieldName` を持つ `PivotFilterInput` | `ExternalLink.bookNumber`、`PivotFieldInput.fieldIndex`（数値、または文字列のソース名）、`PivotFilterInput.fieldIndex` |
| `pivot.addFieldSubtotalFn(field, fn)` と `clearFieldSubtotalFns(field)` | `pivot.setFieldSubtotalFunctions(field, [fns])`。`[]` で解除 |
| `insertRows(row, count)`、`deleteRows`、`insertColumns`、`deleteColumns` | 両端を含む `(first, last)`。`ws.insertRows(3, 5)` は 3 行、`ws.insertRows(3, 3)` は 1 行を挿入する |
| `copySheet(source, insertBefore, newName)`、`Sheet.move(toIndex)` | `copySheet(source, { insertBefore, newName })`、`addSheet(name?, { insertBefore })`、`Sheet.move(insertBefore)`。`insertBefore` は `SheetRef` か、末尾を表す `null`。`move` は移動前の並びでの位置を読む |
| `getView().visibility`、`updateView({ visibility })` | `ws.getVisibility()`、`ws.setVisibility(visibility)` |
| 位置を返していた `addValidation(...)` と `addSparklineGroup(...)`、位置を取る `removeValidation(index)`、`updateSparklineGroup(index, ...)` | ID（`ValidationId`、`SparklineGroupId`）を返し、レコードは `id` として持つ。削除と更新は ID か位置を取る。`ValidationOutcome.ruleIndex` は `ruleId` |
| `addThreadedComment` は何も返さず `id` が必須だった | `id` は省略可（エンジンが GUID を生成）で、`addThreadedComment` がそれを返す。`personId` は必須 |
| `ws.getSpillInfo(row, col)` はどのセルでも `engaged` を持つレコードを返していた | `ws.getSpill(row, col)` は `{ blocked, range }` を返す。スピルの内側でも妨げられたスピルのアンカーでもないセルでは `null` |
| `PIVOT_SHOW_AS_BASE_PREVIOUS` と `PIVOT_SHOW_AS_BASE_NEXT` | `PivotShowAsBase.Previous` と `PivotShowAsBase.Next`。`PIVOT_VALUES_FIELD` は残る |
| `pivot.clearFieldDateGroup(field)` | `pivot.setFieldDateGroup(field, null)`。グループ化されていないフィールドでは何もしない |
| 値がないことを `''`、`ColorKind.None`、`0`、または `engaged` / `present` フラグで表していた | `null`。対象は `PivotCell.fieldName`、`FunctionMetadata.signature` と `description`、`AutoFilterColumn.dxfIndex`、スパークライングループの色（入力の `null` は色の消去にもなる）、そして `ws.ooxml.getCellXfIndex`（セルが自分の XF を持たなければ `null`）。`PageSetup.orientationStated` はなくなり（`orientation === null` で分かる）、`PhoneticProperties.present` は読み取り専用の `stated` になった（入力では無視される） |
| `ws.evaluateCfRange(range, { today })` は `today` を省略すると、自分で選んだ日付で期間指定のルールを評価していた | `{ today?, timePeriodRules? }`。`timePeriodRules: false` では日付を使わず、`TimePeriod` ルールは一致しない。両方を同時に指定すると `InvalidArgument` |
| `wb.addPivotCache(0)` | `wb.addPivotCache()` または `addPivotCache(null)` で id が割り当てられる。明示した `0` は `InvalidArgument` |
| 負の行・列・インデックスは `RangeError` だった | 負の位置は `StatusCode.IndexOutOfRange`（シートは `SheetIndexOutOfRange`）の `FormulonError`、負の座標や数量は `StatusCode.InvalidArgument`。`RangeError` は小数と有限でない数に残る |
| `recalcParallel(-1)` は `RangeError` だった | `InvalidArgument`。8 を超える数も同じ。引数は省略できる |
| `@libraz/formulon-native` は、合うプリビルドがないと import で例外を投げていた | import は成功し、`createFormulon()` がプラットフォーム名を示す通常の `Error` で reject される |
| `StatusCode.SheetIndexOutOfRange` 5050、`InvalidSheetName` 5051、`SheetCountLimitExceeded` 5053、`IndexOutOfRange` 5054。`FnOverflow`、`SecResourceLimit` | 10、11、12、13。`FunctionOverflow` と `SecurityResourceLimit`。数値ではなく `StatusCode` のメンバーと比較すること |
| `StatusCode.ThreadedCommentInvalid`（9006）、Python の `ThreadedCommentInvalidError` | 廃止され、番号は再割り当てされない。不正なタイムスタンプ、本文の外のメンション、空の人物名、返信への `done` は `InvalidArgument` |

```js
import createFormulon from '@libraz/formulon'

const formulon = await createFormulon()
const wb = formulon.Workbook.createDefault()
try {
  const cache = wb.addPivotCache()
  cache.setWorksheetSource({ range: 'A1:C10', sheet: 'Sheet1' })
  cache.setWorksheetSource(null) // ソースを消去する
} finally {
  wb.dispose()
}
```

### 更新、リセット、テーブル、単位

| 変更前 | 現在 |
| --- | --- |
| `setPageSetup`、`setPageMargins`、`setPrintOptions`、`setHeaderFooter`、`setView`、`setFormatDefaults`、`setCellFormat`、`setIterative`、`setTableStyleDefaults`、`Pivot.setGrandTotals`、`Pivot.setOptions`、`Chart.setAxis`、`setDisplay`、`setSeries`、`setPlot` | `set` を `update` にした同じ名前。どれもパッチのキーをマージします。Python は既定値が `UNCHANGED` のキーワード引数を取ります |
| `Chart.setLegend(patch)`、`Chart.setPoint(..., patch)` | `updateLegend(patch)` と `updatePoint(..., patch)` はマージし、`setLegend(legend \| null)` と `setPoint(..., point \| null)` はレコードを置き換えるか削除します |
| `clearPinnedNow()`、`removeAutoFilter()`、`removeRowBreak(row)`、`ws.setSheetProtection({ enabled: false })` | `setPinnedNow(null)`、`setAutoFilter(null)`、`setRowBreak(row, null)`、`setSheetProtection(null)` |
| `clearRowHeight`、`clearColumnWidth`、`clearTheme`、`clearColumnStyle`、`clearRowStyle` | `resetRowHeight`、`resetColumnWidth`、`resetTheme`、`resetColumnXfIndex`、`resetRowXfIndex` |
| `ws.clearAutoFilter()` | `ws.clearAutoFilterCriteria()`。フィルター自体は `ws.setAutoFilter(null)` で削除します |
| `wb.addTable(input)`、`wb.table(index)`、`wb.listTables()`、`wb.removeTable(ref)` | `ws` の同じ呼び出し。テーブルのインデックスはシート内で通しで、`wb.table(name)` はどのシートのテーブルも名前で取得します |
| `ws.addHyperlink(cell, link)` | `ws.setHyperlink(cell, link)`。`null` でリンクを削除します。`addHyperlinkRange` は `setHyperlinkRange` です |
| `ws.addRowBreak(row)`、`ws.addColumnBreak(col)` | `ws.setRowBreak(row, { first?, last?, manual? })`、`ws.setColumnBreak(col, ...)`。改ページは `{ row, first, last, manual }` として読み取れます |
| `pivot.addFieldSharedItem(field, cacheIndex)`、`pivot.updateItem` | `pivot.addFieldItem(field, { cacheIndex })`、`pivot.updateFieldItem` |
| `getStyleInfo()` / `updateStyleInfo()`、`TableProperties` のスタイルのフィールド | `Table` と `Pivot` の `getStyleOptions()` / `updateStyleOptions(patch)` |
| 条件付き書式ルールの `dxfId` | `dxfIndex` |
| `getActiveSheet()` | `activeSheet()` |
| 余白の `left`、`right`、`top`、`bottom`、`header`、`footer`、`scale`、`zoomScale` | `leftIn` など（インチ）、`scalePct`、`zoomPct` |
| `setRowHeight(rows, height)`、`width`、`defaultColWidth`、`defaultRowHeight` | `setRowHeight(rows, heightPt)`、`widthChars`、`defaultColWidthChars`、`defaultRowHeightPt` |
| `pxWidth` / `pxHeight`、`rotation`、`gapWidth`、`transparency` | `widthPx` / `heightPx`、`rotationDeg`、`gapWidthPct`、`transparencyPct` |

既定値も 3 つ変わりました。入力規則の `allowBlank`、`showInputMessage`、`showErrorMessage` は Excel のダイアログと同じく `true` が既定なので、`allowBlank` を省略した規則は空セルを許可します。シート保護の `allow*` フラグは Excel の既定値（セルの選択は許可、それ以外は不許可）から始まります。新しいテーブルやピボットは、ワークブックのテーブルスタイル既定値からスタイルを取り、未設定なら行の縞模様つきの `TableStyleMedium2` です。

すでに使われている名前や id は `StatusCode.AlreadyExists`（Python では `AlreadyExistsError`）を投げ、ワークブックの状態が原因の拒否は `StatusCode.PreconditionFailed` を投げます。対象は、最後のシートまたは表示中の最後のシートの削除、非表示のシートのアクティブ化、別のオブジェクトと重なるテーブルやピボットテーブルの範囲、使用中のピボットキャッシュです。以前はどれも `InvalidArgument` か専用のコードでした。`CannotRemoveLastSheet` をはじめ、どの呼び出しも返さなかった 51 個のステータスコードは削除されています。未知のオブジェクト id（グラフ、描画オブジェクト、図形、スライサー、画像、スレッドコメント、ピボットキャッシュ）は `NotFound`、別のワークブックのハンドルは JavaScript でも Python でも `InvalidArgument` です。

セッターは Excel が拒否する値を `InvalidArgument` で拒否するようになりました。行の高さが 409 pt 超、列幅が 255 文字超、フォントサイズが 1 から 409 の範囲外、セルの文字数が 32,767 超、ズームや印刷倍率が 10 から 400 の範囲外が対象です。そうした値を持つファイルは、Excel と同じように丸められて読み込まれます。

パッチでは、`undefined`（Python では引数の省略）がフィールドを保持し、`null`（`None`）が消去できるフィールドを消去し、値が設定を表します。ほかのフィールドへの `null` は `InvalidArgument` です。保護範囲のパスワード系フィールド、図形の塗りに関する 4 つのフィールド、`PageSetupPatch.orientation` は消去できます。`ws.updateView(patch)`（`ws.update_view`）が個別のビューセッターに代わる 1 回の呼び出しで、固定と分割を同時に指定したパッチは `InvalidArgument` です。省略可能な文字列が無いときは、空文字列ではなく `null`（`None`）を返します。

名前付きのコレクションはすべて、シート名と同じく Unicode の単純なケースフォールディングで名前を比較します。対象は定義名、テーブル、テーブルスタイル、セルスタイル、保護範囲、ピボット、スライサー、人物、GUID の ID（大文字で保存）です。これまで非 ASCII 文字の大文字小文字だけが違う名前（セルスタイルと保護範囲では ASCII も）は別の名前でしたが、衝突するようになり、`=ä` は名前 `Ä` に解決されます。名前なしの `addSheet()` は、未使用の最小の番号を使って `Sheet2`、`Tabelle2` などになります。`id` のないスレッドコメントには生成した GUID が、`created` のないものには固定した時刻、なければ現在時刻が入ります。スライサーのフォールバック図形はフレームの ID と名前を持ちます。アンカーは `getDrawingProperties().anchor` で読み、そのまま `update` に渡し直せます。2 セルのアンカーは範囲を採用してサイズを無視し、1 セルのアンカーはサイズを採用します。

### 範囲、アドレス、レコード

| 変更前 | 現在 |
| --- | --- |
| `ArrayFormula`、`DataTable` と `addDataTable`、`Hyperlink`、`SpillInfo`、`PivotLayout`、`ParsedReference` の `rect` | `range`。矩形のリストを持つフィールドは `ranges` |
| `AutoFilter`、`AutoFilterSortState`、`AutoFilterSortCondition` の `ref` | `range` |
| `addChart`、`Chart.setSource`、`getPreview` の上書きにある A1 テキストの `source` | `range`（`SheetRect` か A1 形式の範囲）。`ChartProperties.source` は `ChartSource` で、その `range` は `SheetRect` |
| `listDefinedNames()` の要素の `localSheetId` | `scope`。ワークブックスコープなら `null`、それ以外は名前を限定したシートの番号 |
| `SheetView.topLeftRow` / `topLeftCol` と `paneTopLeftRow` / `paneTopLeftCol` | `topLeft` と `paneTopLeft`。どちらも `CellAddress`。`updateView` は `'C5'` のような A1 形式のセルも受け付ける |
| `ThreadedComment.row` / `col`、`addThreadedComment` の同名のキー | `cell`（`CellAddress`）。入力では A1 形式のセルも受け付け、省略すると A1 |
| `ws.listThreadedComments()` はすべてのスレッドだけを返した | `ws.listThreadedComments('B2')`（または `(row, col)`）は 1 つのセルのスレッドを返す |
| `Sparkline.formula`（先頭に `=` が付くテキスト）と `location`（A1 形式のテキスト） | `source`（`SheetRect` か `null`）と `location`（`CellAddress`）。入力では `source` に `SheetRect` か A1 形式のテキスト、`location` に `CellAddress` か A1 形式のテキストを渡す |
| `SparklineGroup.dateAxisRef` | `dateAxisRange`（`SheetRect` か `null`） |
| `table.setColumnTotals(column, { function, label, formula })` | `{ totalsRowFunction, totalsRowLabel, totalsRowFormula }`。`TableColumn` のキーと同じ |
| `customCount`、`operator1`、`value1`、`operator2`、`value2` を持つ AutoFilter の列 | `conditions: [{ operator, value }]`。`FilterKind.Custom` では 1 つか 2 つで、ほかの個数は `InvalidArgument` |
| `dxfIndexEngaged`、`barLengthPct`、`barFill`、`barBorderEngaged`、`iconSetName`、`iconIndex` などの平坦なフィールドを持つ 1 つのレコードだった `CfMatch` | `kind` で区別される 4 つの形のいずれか。`dxfIndex`（ルールが書式を適用しない場合は `null`）、`color`、`bar`（`lengthPct`、`axisPositionPct`、`isNegative`、`fill`、`border` または `null`、`gradient`、`direction`）、`icon`（`setName`、`index`） |
| `ChartLegend.hiddenSeries` と `updateLegend({ hiddenSeries })` | `hiddenEntries`。凡例の項目を指し、グラフフィルターが隠す系列とは独立している |
| `chart.setFilter(hiddenSeries, hiddenCategories)` と、`ChartProperties` の `hiddenCategories` | `chart.setFilter({ hiddenSeries, hiddenCategories })`。`getProperties().filter` がそのまま渡せるレコード |
| `ChartInsertKind` を使う `ws.addChart({ kind, source })` と `chart.setType(plot, kind, grouping)` | `ChartPlotType` を使う `ws.addChart({ type, barDirection, range })` と `chart.setType(plot, type, { barDirection, grouping })`。`barDirection` は `Bar` にだけ指定でき、ほかの種類に明示すると `TypeError`。`ChartInsertKind` は削除。下の表を参照 |
| `pivot.setFieldSort(field, order, { byField })` と `pivot.setFieldShowDetail(field, on)` | `pivot.updateField(field, { sortOrder, sortByField, showDetail })`。`sortByField: null` はラベルで並べ替える |
| `updatePoint(plot, series, point, {})` はデータ要素の設定を削除していた | 空のパッチは何も変えない。設定が空になったデータ要素は、`setPoint(..., null)` と同じく設定を失う |
| `getRangeXfBasesExcluding(range, excludedRows, excludedCols)` と `remapRangeXfs(range, fromXfs, toXfs)` | `getRangeXfBasesExcluding(range, excluded)`（要素は `CellAddress` か A1 形式）と `remapRangeXfs(range, mapping)`（`Map`。プレーンなオブジェクトは `TypeError`） |
| `convertCivilToSerial(civil, true)` と `convertSerialToCivil(serial, true)` | `convertCivilToSerial(civil, { date1904: true })` と `convertSerialToCivil(serial, { date1904: true })`。真偽値をそのまま渡すと `TypeError` |
| `getValues(range)`、`getTypedValues(range)`、`getCellsInRange(range)` は範囲が必須だった | ブロックの読み取り `getValues`、`getTypedValues`、`getCellsInRange`、`iterRows`、`listCells` は使用範囲が既定。使用範囲のないシートでは何も返さない |
| `CellXf` の `hasAlignment`、`hasHorizontal`、`hasVertical`、`hasWrapText`、`hasJustifyLastLine`、`hasProtection` | 削除。省略した、または `null` の `horizontal`、`vertical`、`wrapText`、`justifyLastLine`、`locked`、`hidden` は属性なしを表す |
| `author` が必須だった `setComment(cell, { text, author })` | `author` は省略可（`''`）。Python は `Comment(text, author="")` |
| セッターの引数としての `Font`、`Fill`、`Border`、`CellXf`、`CellStyle`、`Dxf`、`Person`、`Comment`、`WorkbookProtection`、`ProtectedRange`、`ArrayFormula`、`TableStyle`、`PrintTitles` | `FontInput`、`FillInput`、`BorderInput`、`CellXfInput`、`DxfInput`、`CellStyleInput`、`PersonInput`、`CommentInput`、`WorkbookProtectionInput`、`ProtectedRangeInput`、`ArrayFormulaInput`、`TableStyleInput`、`PrintTitlesInput` は設定する内容だけを書く。ゲッターが返すレコードはそのまま渡せる |
| `setPrintTitles({ rows: Span \| null, columns: Span \| null })` | 各軸は範囲文字列も受け付ける。`'1:2'`、`'3'`、`'A:B'`、`'B'` |
| 読み戻したときの型に `null` が含まれるキーは、すべて `null` で消去できた | `Patch<T, Clearable>`。`null` で消去できるのはパッチ型が挙げるキーだけで、空のパッチは何も変えない |

`ChartInsertKind` は削除されました。保存していた序数は次のように対応します。

| `ChartInsertKind` | 現在 |
| --- | --- |
| `Column` 0 | `ChartPlotType.Bar` 0 と `barDirection: ChartBarDirection.Col` |
| `Bar` 1 | `ChartPlotType.Bar` 0 と `barDirection: ChartBarDirection.Bar` |
| `Line` 2 | `ChartPlotType.Line` 2 |
| `Area` 3 | `ChartPlotType.Area` 4 |
| `Pie` 4 | `ChartPlotType.Pie` 6 |
| `Scatter` 5 | `ChartPlotType.Scatter` 10 |
| `Doughnut` 6 | `ChartPlotType.Doughnut` 8 |

### Python

| 変更前 | 現在 |
| --- | --- |
| `Sheet(...)`、`Table(...)`、`Pivot(...)` など、ハンドルクラスを直接構築できた | ハンドルはワークブックからだけ取得します（`wb.sheet(...)`、`ws.table(...)` など）。コンストラクターを直接呼ぶと `TypeError` になります |
| `shape.update(...)` と `slicer.update(...)` は `None` を「変更なし」に使っていた | 引数の既定値は `formulon.UNCHANGED`。`None` は `Slicer.update(style=None)` では消去、それ以外では `TypeError` |
| `picture.set_anchor(row=2, col=0)`、`rename(name)`、`add_picture(..., row=0, col=0)`、`add_chart(..., row=14, col=0)`、`add_shape` と `add_slicer` の平らな `anchor_kind=`、`from_row=` | `DrawingPlacementInput`、`ShapeInput`、`SlicerInput` の `anchor`（`DrawingAnchorInput`）1 つ。既存のオブジェクトは `drawing.update(name=, description=, hidden=, anchor=)` で変更し、アンカーはフィールドごとにマージされる: `picture.update(anchor=DrawingAnchorInput(from_row=2, from_col=0))`、`add_picture(data, DrawingPlacementInput(anchor=DrawingAnchorInput(from_row=0, from_col=0)))` |
| `set_cell_phonetic_properties(row, col, font_index=..., type=..., alignment=...)` | `set_cell_phonetic_properties(row, col, PhoneticProperties(...))` と `(a1, properties)`。入力では `present` は無視される |
| `ChartInsertKind` を使う `ws.add_chart(kind, source, grouping=..., anchor=...)` | `ws.add_chart(ChartInsertInput(type=ChartPlotType.BAR, range=..., bar_direction=..., placement=DrawingPlacementInput(anchor=...)))`。`ChartInsertKind` は削除され、序数は上の表にある |
| `chart.set_type(plot, kind, grouping)`、`chart.set_filter(hidden_series, hidden_categories)` | `chart.set_type(plot, type, bar_direction=..., grouping=...)`、`chart.set_filter(ChartFilter(hidden_series=..., hidden_categories=...))` |
| `chart.set_source(source, direction=..., header_row=..., header_column=...)` | `chart.set_source(ChartSourceInput(range=..., direction=...))`。`chart.get_preview(range=...)` と `update_legend(hidden_entries=...)` は JavaScript のキーに合わせる |
| `cache.set_worksheet_source(ref=..., sheet=..., name=...)` | `cache.set_worksheet_source(PivotWorksheetSourceInput(range=..., sheet=..., name=...))`。`set_worksheet_source(None)` で消去 |
| `pivot.set_field_date_group(field, periods=..., calendar=..., interval_days=...)` | `pivot.set_field_date_group(field_index, PivotDateGroupInput(periods=..., calendar=..., interval_days=...))` |
| `pivot.set_field_sort(...)` と `pivot.set_field_show_detail(...)` | `pivot.update_field(field_index, sort_order=..., sort_by_field=..., show_detail=...)` |
| `set_selection(active_row=..., active_col=..., ranges=...)` | `set_selection(SheetSelectionInput(active=..., ranges=...))` |
| `table.set_column_totals(column, function=..., label=..., formula=...)` | `table.set_column_totals(column, TableColumnTotalsInput(totals_row_function=..., totals_row_label=..., totals_row_formula=...))` |
| `set_theme_colors(colors=...)` と `set_theme_script_font(scheme=..., script=..., typeface=...)` | `set_theme_colors(ThemeColorsInput(colors))` と `set_theme_script_font(ThemeScriptFont(scheme, script, typeface))` |
| 読み取りレコードで注釈されていた `ws.set_auto_filter(auto_filter)` と `ws.add_sparkline_group(group)` | `AutoFilterInput(range, columns=..., sort=...)` と `SparklineGroupInput(...)`（`SparklineInput` は `source` と `location` を持つ）。読み取りレコードも引き続き受け付ける |
| 著者が必須だった `Comment(text, author)` | `Comment(text, author="")` |
| `PivotFilterInput` と `PivotFilter` はフィールドを位置引数で取っていた | キーワード専用。`PivotFilterInput(field_index=..., type=...)` |
| `formulon.Sheet(wb, 0, "X")`、`formulon.Table(wb, 0)` などのハンドルのコンストラクター | `TypeError` を送出する。ハンドルは `wb.sheet()`、`ws.table()`、`ws.pivot()` などのアクセサーから取得する |
| `update_sparkline_group(...)` と `update_protected_range(...)` | 既定値が `UNCHANGED` のキーワード専用の部分更新。`ranges=()` は `InvalidArgument`、`ranges=UNCHANGED` は保存済みの範囲を残す |
| 矩形の引数をキーワードで渡すときの名前がまちまちだった | `range`（`get_values(range)`、`add_merge(range)`、`set_cell_format(range, ...)` など）か、`add_data_table(rect, ...)` のように JavaScript のフィールド名。壊れるのは、その引数をキーワードで渡している呼び出しだけ |
| `TableProperties.header_row_count`、`totals_row_count` | `header_row`、`totals_row`（真偽値） |
| `ChartDataSource.kind` が `"none"`、`"ref"`、`"literal"` | `IntEnum` の `ChartSourceKind` |
| `ProtectedRange` の文字列フィールド（`password`、`algorithm_name`、`hash_value`、`salt_value`、`security_descriptor`）は、ない場合 `None` だった | JavaScript と同じ `""` |
| `formulon.LIB` | パッケージ直下の名前空間から削除。パッケージの関数を使う |
| `ErrorName`、`MarginsPt`、`PageLayout`、`Paper`、`Cfvo`、`CellInput`、`PassthroughPart` | `LocaleErrorName`、`PaginationMargins`、`PaginationPage`、`PaginationPaper`、`CfValueObject`、`CellValueInput`。`list_passthroughs()` はパーツ名を `str` で返す |
| `ConditionalFormatInput(type=..., ...)`、`ColorScale`、`DataBar`、`IconSet` | ルールの種類ごとのデータクラス（`CfCellIsRuleInput`、`CfColorScaleRuleInput` など）と、ペイロードの `CfColorScaleInput`、`CfDataBarInput`、`CfIconSetInput`。`ConditionalFormatInput` はそれらの Union |
| `PivotFieldInput(source_name=...)`、`PivotDataFieldInput(name, field_index)`、`ChartSeries.index`、`ExternalLink.index`、`ChartCategories.format_code` | `PivotFieldInput(field_index=...)`、`PivotDataFieldInput(field_index, name=None)`、`series_id`、`book_number`、`number_format` |
| `insert_rows(row, count)`、`add_sheet(name)`、`copy_sheet(source, insert_before, new_name)`、`Sheet.move(to_index)`、`update_view(visibility=...)`、`add_field_subtotal_fn` | `insert_rows(first, last)`、`add_sheet(name=None, *, insert_before=None)`、`copy_sheet(source, *, insert_before=None, new_name=None)`、`Sheet.move(insert_before)`、`get_visibility()` と `set_visibility()`、`set_field_subtotal_functions(field, fns)` |
| `wb[-1]` は `IndexOutOfRangeError` だった | 最後のシート。`wb.sheet(-1)` は引き続き `IndexOutOfRangeError` |
| `resolve_color(spec)` はコンテキストに、`format_value(value)` は書式に既定値があった | どちらも引数は必須で、`format_value(value, number_format)` は第 2 引数を JavaScript と同じ名前で受け取る |

### 読み取り、数式、値

| 変更前 | 現在 |
| --- | --- |
| `ws.getValue(cell)` はタグ付きの `Value` を返し、`formulon.toNative(value)` で変換していた | `getValue`、`getValues`、`listCells`、`getCellsInRange`、`iterRows`、`evaluateFormula` はネイティブ値を返す。`null`、数値、真偽値、文字列、`ExcelError`、2 次元配列のいずれか。タグ付きの `Value` は `getTypedValue`、`getTypedValues`、`evaluateTypedFormula`、`evaluateTypedFormulaArray` で得る |
| `RangeCell.value` は `Value` | `RangeCell.value` はネイティブ値、`RangeCell.kind` は `ValueKind` |
| `formulon.evaluateFormula('=SEQUENCE(2,2)')` は左上の値を返していた | 結果の全体を返す。1×1 ならスカラー、それ以外は 2 次元配列 |
| 数式の結果を読む前に `wb.recalc()` | `CalcMode.Auto` では読み取りが再計算待ちのセルを計算する。`recalc()` は `Manual` モードと、好きな時点で計算したいときのために残る |
| `setValue` に渡した `=` で始まる文字列はテキストだった | 数式になり、失敗の仕方は `setFormula` と同じ。テキストのままにしたい値は `setText` で入れる |
| 構文を解析できない数式は `#NAME?` になるか、invalid-argument のエラーで返っていた | 解析のステータス（1000〜1014）の `FormulonError` と、`parseError`（`code`、`start`、`end`、`line`、`column`） |
| `parseReference` は不正な文字列に `null` を返していた | `FormulonError`（ステータス 1004）を投げる |
| `Cell` | `RangeCell` |
| `getExcelProfileId`、`setExcelProfileId`、`ExcelProfileId` | `getProfileId`、`setProfileId`、`ProfileId` |
| `setDefinedName({ localSheetId, ... })` | `setDefinedName({ scope, ... })`。`scope` は `SheetRef` か `null` |
| `PivotInput.anchorRow`・`anchorCol`、`SheetSelectionInput.activeRow`・`activeCol` | `anchor: 'E1'`、`active: 'C3'`（A1 文字列か `{ row, col }`） |
| レコードの範囲は `CellRect` オブジェクトだけだった | セルや範囲を持つレコードのフィールドは A1 文字列を受け付け、範囲の配列は文字列 1 つも受け付ける |
| `Workbook.load` は `Uint8Array` を受け付けていた | `ArrayBuffer` と型付き配列のビューも受け付ける。それ以外（文字列を含む）はメソッド名と引数名を示す `TypeError` |

### パーツ単位のメンバーと色

| 変更前 | 現在 |
| --- | --- |
| `wb.getFont`、`addFont`、`listFonts`、`getFill`、`addFill`、`listFills`、`getBorder`、`addBorder`、`listBorders`、`getNumFmtString`、`addNumFmt`、`getDxf`、`addDxf`、`listDxfs`、`getCellXf`、`addCellXf`、`listCellXfs`、セルスタイル XF と名前付きスタイルのメンバー、`listPassthroughs`、`getPassthrough` | 同じ名前を `wb.ooxml` に置く |
| `ws.getAutoFilterXml` とその setter。ページ設定、余白、印刷オプション、ヘッダーとフッター、シートのプロパティも同様。`setColumnStyle`、`setRowStyle` とそのクリア、`getCellXfIndex`、`setCellXfIndex`、`clearCellXfIndex`、`setRangeXfIndex` | 同じ名前を `ws.ooxml` に置く。`ColumnLayout.styleXf` と `RowLayout.styleXf` は `ws.ooxml.getColumnStyle(col)` と `ws.ooxml.getRowStyle(row)` で読む |
| `fgArgb`、`bgArgb`、`colorArgb` などの `*Argb` キー | `fg`、`bg`、`color`。`'#RRGGBB'` 文字列か `Color`（`kind`、`rgb`、`theme`、`tint`、`indexed`） |
| `Shape.update({ fillRgb, lineRgb })` | `fillColor`、`lineColor` |
| 条件付き書式や検証の数値の `type`、`op`、`timePeriod`、`iconSet` | `CfRuleType`、`ComparisonOperator`、`DatePeriod`、`CfValueObjectType`、`IconSetName`、`ValidationType` の表で名前が付く。`operator` と `timePeriod` は新しい数値になる（`ComparisonOperator` は入力規則やオートフィルターの条件と共通で、`DatePeriod` はファイル形式の順序に従う）ので、保存済みの数値は意味が変わる。ほかの表の数値は同じ。`CfIconInput.iconSet` は `IconSetName` の数値 |

### Python の読み取り、エラー、パッケージ

| 変更前 | 現在 |
| --- | --- |
| `ws.get_value(cell)` は `Value` を返し、`.to_python()` で変換していた | `get_value`、`get_values`、`list_cells`、`ws[...]` はネイティブ値を返す。`get_typed_value` と `get_typed_values` は `Value` を返す。`ws["A1:B2"]` は行のリストを返す |
| `formulon.evaluate_formula` は左上の値を返していた | 結果の全体を返す。`evaluate_typed_formula` は `Value` を返す |
| `ws[...] =` に代入した `=` で始まる文字列はテキストだった | 数式になる。テキストは `set_text` で入れる |
| 構文を解析できない数式は invalid-argument のエラーになるか、`#NAME?` に評価されていた | `FormulaSyntaxError`（`FormulonError` かつ `ValueError`。`InvalidArgumentError` ではなくなった）。`code`、`start`、`end`、`line`、`column` を持つ `ParseError` の `parse_error` を持つ。解析を囲む `except InvalidArgumentError` は `except FormulaSyntaxError`（または `ValueError`）に直す |
| `parse_reference` は不正な文字列に `None` を返していた | `FormulaSyntaxError` を送出する |
| `PivotAxis.COL`、`ChartBarDirection.COL`、`PivotShowValuesAs.PERCENT_OF_COL`・`RUNNING_TOTAL_IN_COL`・`PERCENT_OF_PARENT_COL` | `PivotAxis.COLUMN`、`ChartBarDirection.COLUMN`、`PERCENT_OF_COLUMN`・`RUNNING_TOTAL_IN_COLUMN`・`PERCENT_OF_PARENT_COLUMN` |
| `table.update(totals_row=True)` は最後のデータ行を上書きしていた | 範囲が 1 行広がり、集計はその下に入る。`totals_row=False` で縮む。その行が埋まっている場合は `PreconditionFailed` |
| 既存のマージに重なる `ws.add_merge` は両方を保存していた。`list_locale_error_names()` | `AlreadyExistsError`。リストは削除（名前は `get_locale_facts` が持つ） |
| 一般範囲以外のステータスは素の `FormulonError` を送出していた | 範囲ごとに 1 クラス：`IoError`、`EvaluationError`、`FunctionError`、`RecalcError`、`SecurityError`、`BindingError`、`PivotError`、`PrintError`。`InvalidFileError` は `IoError` かつ `ValueError` |
| `Workbook` のフォント・塗り・罫線・DXF・XF・パススルーのメソッドと、`Sheet` の XML 断片・XF インデックスのメソッド | 同じ名前を `wb.ooxml` と `ws.ooxml` に置く |
| `fg_argb`、`bg_argb`、`color_argb`、`CfColor`、`fill_rgb`、`line_rgb` | `fg`、`bg`、`color` は `Color` か `"#RRGGBB"` の文字列。図形は `fill_color` と `line_color` |
| `Cell`、`ExcelProfileId`、`get_excel_profile_id`、`set_excel_profile_id` | `RangeCell`、`ProfileId`、`get_profile_id`、`set_profile_id` |
| `wb.save("out.dat")` は XLSX を書いていた | `save` は `.xlsx` と `.xlsb` の拡張子で形式を決め、それ以外の拡張子は `format=` がなければ拒否する |
| Python 3.9 | Python 3.10 以降 |
| 壊れたパッケージと未対応のパッケージのエラーが同じクラス | ワークブックとして開けないパッケージは `InvalidFileError` |
| `ws.get_spill_info(row, col)` は `engaged` を持つ `Spill` を返していた | `ws.get_spill(row, col)` は `Spill(blocked, range)` か `None` を返す |
| `PIVOT_SHOW_AS_BASE_PREVIOUS`、`PIVOT_SHOW_AS_BASE_NEXT`。`pivot.clear_field_date_group(field)` | `PivotShowAsBase.PREVIOUS`、`PivotShowAsBase.NEXT`。`pivot.set_field_date_group(field, None)` |
| 値がないことを `""`、`-1`、`Color()`、または present フラグで表していた | `None`。対象は `ProtectedRange` のパスワード関連フィールド、`PivotCell.field_name` と `number_format`、`TableColumn.totals_row_label` と `totals_row_formula`、`ExternalLink.target`、`ConditionalFormat.formula1`・`formula2`・`text`、`ChartTitle.text` と `formula`、`AutoFilterColumn.dxf_index`、`PivotCacheOptions.missing_items_limit`、`Pagination.print_titles`、スパークライングループの色、セルが自分の XF を持たないときの `get_cell_xf_index`。`PageSetup.orientation_stated` はなくなり、`PhoneticProperties.present` は入力では無視される `stated` になった |
| `pivot_cache.update_options(missing_items_limit=-1)` で自動の上限にしていた | `None`。`-1` は `InvalidArgumentError` |
| `ws.evaluate_cf_range(range, today)` | `ws.evaluate_cf_range(range, *, today=None, time_period_rules=True)`。位置引数の `today` は `TypeError` |
| `wb.add_pivot_cache(requested_id=0)` | `requested_id=None` で id が割り当てられる。明示した `0` は `InvalidArgumentError` |
| 整数が必要な所に `2.0` や `True` を渡せた。負のインデックスは `ValueError` | `float` と `bool` はすべて `TypeError`。負の位置は `IndexOutOfRangeError`（シートは `StatusCode.SHEET_INDEX_OUT_OF_RANGE`）、負の座標や数量は `InvalidArgumentError`。引数の幅を超える整数は引き続き `ValueError`。行の長さが揃わない `set_values` のグリッドは `InvalidArgumentError`、`base_row` と `base_col` の片方だけを渡した `parse_reference` は `TypeError` |
| `wb[-1]` は `ValueError` だった | `wb[-1]` はシーケンスと同じく最後のシート。`wb.sheet(-1)` は `IndexOutOfRangeError` |
| `FormulonError(code, message, context, parse_error_code=..., start=...)`、末尾に `[context]` が付く `str(e)` | `FormulonError(code, message="", context="", parse_error=None)`。`str(e)` は `[CODE_NAME] message` で、コンテキストは `e.context` にある |
| `copy.copy(wb)` と `copy.deepcopy(wb)` はエンジンのハンドルを共有していた | `Workbook` もすべてのハンドルクラスも `TypeError`。pickle も同様に拒否される。独立したコピーは `Workbook.load(wb.save())` で作る |
| `StatusCode.SHEET_INDEX_OUT_OF_RANGE` 5050、`INVALID_SHEET_NAME` 5051、`SHEET_COUNT_LIMIT_EXCEEDED` 5053、`INDEX_OUT_OF_RANGE` 5054。`FN_OVERFLOW`、`SEC_RESOURCE_LIMIT` | 10、11、12、13。`FUNCTION_OVERFLOW` と `SECURITY_RESOURCE_LIMIT` |

### C とコマンドライン

| 変更前 | 現在 |
| --- | --- |
| 入出力のレコードにサイズのフィールドがなかった | すべてのレコードが `uint32_t struct_size` で始まる。C では `FM_STRUCT_INIT(T)`、C++ では `fm_struct_init<T>()` で設定する |
| `fm_cf_color_t`、グラフと図形のレコードの `*_argb` フィールド | `fm_color_t`。図形のフィールドは `fill_color` と `line_color` |
| `fm_workbook_get_excel_profile_id`、`fm_workbook_set_excel_profile_id` | `fm_workbook_get_profile_id`、`fm_workbook_set_profile_id` |
| `fm_compare_text(a, b, profile_id, strength, out)` | `fm_compare_text(a, b, strength, profile_id, out)`。`fm_get_collation_classes` も同様に変わる |
| 数式の入力は汎用の invalid-argument ステータスで失敗していた | 解析のステータス（1000〜1014）。`fm_get_last_parse_error` が位置を返す |
| ステータス 7005〜7007 | 削除。コマンドラインの内部に移った |
| `formulon --version` は番号だけを出力していた | `formulon <version>` を出力する |
| `formulon eval` は構文エラーに `#NAME?` を出力していた | 終了ステータス 65。位置は標準エラーに出る |
| `recalc -o out.dat` は XLSX を書いていた | `.xlsx` か `.xlsb`。それ以外は `--format xlsx\|xlsb` が必要（終了ステータス 64） |
| `formulon dump --formulas`、`--values`、`--sheets`、`--metadata` | `formulon dump --view formulas\|values\|sheets\|metadata`（既定は `formulas`）。4 つのフラグは未知のオプション（終了ステータス 64） |
| `formulon paginate --sheet` は番号だけを取っていた | シート名か番号。`dump --sheet` と同じ |
| `formulon recalc` は結果を stderr の文章で報告していた | `recalc --json` は `{"format":1,"status":"ok","output":...,"bytes":N,"warnings":[...]}` を stdout に出力する。`-o -` との併用は終了ステータス 64 |
| `fm_sheet_update_cf_rule`、`fm_sheet_remove_cf_rule`、`fm_sheet_update_protected_range`、`fm_sheet_remove_protected_range` は位置を取り、`fm_sheet_add_cf_rule` は `size_t* out_cf_rule_index` を書いていた | ルールの id か範囲の名前を取り、`fm_sheet_add_cf_rule` は `const char** out_cf_rule_id` を書く。`fm_sheet_get_cf_rule` は新規で、`fm_sheet_get_protected_range` は名前で読む（位置で読むのは `_at`） |
| `FM_PIVOT_AXIS_COL`、`FM_PIVOT_SHOW_VALUES_AS_*_COL` | `FM_PIVOT_AXIS_COLUMN`、`FM_PIVOT_SHOW_VALUES_AS_*_COLUMN`（番号は同じ） |
| 文字列だった `fm_chart_insert_spec_t.title` | `has_title` と `fm_chart_title_t`。再コンパイルが必要 |
| `fm_defined_name_input_t` と、それを受け取っていた `fm_workbook_set_defined_name` | 削除。`fm_workbook_set_defined_name(wb, const fm_defined_name_t*)`。`fm_workbook_get_defined_name(wb, name, local_sheet_id, out_present, out)` は名前の有無を報告する |
| 個別のスカラー引数を取る `fm_sheet_add_table` と `fm_sheet_add_pivot`、オプション引数を取る `fm_workbook_parse_reference` | それぞれ 1 つの構造体。`fm_table_spec_t`、`fm_pivot_spec_t`、`fm_parse_reference_spec_t`。テーブルはスタイルのトグルを含めて 1 回の呼び出しで追加される |
| `fm_pagination_is_row_break_manual` と `fm_pagination_is_column_break_manual` | 削除。`fm_pagination_get_row_break_at(p, i, fm_row_break_t*)` と `fm_pagination_get_column_break_at(p, i, fm_column_break_t*)` が、`manual` を持つレコードを埋める |
| `fm_sheet_set_pivot_field_sort` を含む、フィールドとアイテムごとの 12 個のピボット設定関数 | 削除。`fm_pivot_field_patch_t`（`sort_order`、`sort_by_field`、`show_detail` など。それぞれに保持・消去・設定を表す `_op` がある）を取る `fm_sheet_update_pivot_field` と、`fm_pivot_item_patch_t` を取る `fm_sheet_update_pivot_field_item`。`fm_pivot_style_options_patch_t` も同じ形で、`fm_pivot_field_info_t` には `show_detail` が加わる |
| 個別の引数で渡していたピボットの日付グループ化 | `fm_sheet_set_pivot_field_date_group` は `fm_pivot_date_group_spec_t` を取る |
| `custom_count`、`operator1`、`value1`、`operator2`、`value2` を持つ `fm_filter_column_t` | `fm_filter_condition_t`（`operator`、`value`）のリスト。ユーザー設定の列では 1 つか 2 つ |
| `fm_chart_insert_kind_t`、および `fm_sheet_set_chart_type` と `fm_chart_insert_t` の kind 引数 | 削除。`fm_chart_insert_spec_t.type` と `.bar_direction`、`fm_sheet_set_chart_type(wb, sheet, object_id, plot, type, bar_direction, grouping)`。`bar_direction` が 0 なら縦棒で、どの種類にも受け付けられる。棒以外の種類に `BAR` を指定すると `FM_STATUS_INVALID_ARGUMENT` |
| グラフの凡例レコードの `hidden_series` | `hidden_entries`。`fm_sheet_set_chart_filter` は `hidden_series` のまま |
| `fm_chart_axis_patch_t`、`fm_chart_labels_patch_t`、`fm_chart_display_patch_t`、`fm_chart_series_patch_t` | 軸のパッチに `minor_unit`、`minor_gridlines`、`position`、`source_linked`、ラベルのパッチに `source_linked` と `deleted`、表示のパッチに `style` が加わる。系列の各ロールは `<role>_op` と `fm_chart_data_source_spec_t` を取る |
| ロール別の名前を持つレコード、`engaged` フラグや `-1` で表していたパッチ | `_spec_t` は入力のみ、`_info_t` は出力のみ、`_t` は入出力の両方、`_patch_t` は部分更新です（改名は CHANGELOG に一覧があります）。パッチは各フィールドの前に `<field>_op` として `fm_patch_op_t`（`FM_PATCH_OP_KEEP`、`_CLEAR`、`_SET`）を持ち、`FM_CHART_PATCH_*` は削除されました |
| `FM_SHAPE_FIELD_*` と `FM_SLICER_FIELD_*` のマスク、`fm_shape_t`、`fm_slicer_t` | 削除。追加には `fm_shape_spec_t` と `fm_slicer_spec_t`、更新には `fm_shape_patch_t` と `fm_slicer_patch_t`、読み出しには `fm_shape_info_t` と `fm_slicer_info_t` を使う。アンカーは埋め込みの `fm_drawing_anchor_t` で、共通フィールドは `fm_sheet_update_drawing` で変更する |
| 単一フィールドの `fm_sheet_set_*` ビューセッター 14 個 | `fm_sheet_update_view(wb, sheet_index, const fm_sheet_view_patch_t*)`。`fm_sheet_set_selection` は残る |
| `fm_workbook_get_table_info` とワークブック全体のテーブル getter | `fm_sheet_get_table_at(wb, sheet_index, table_index, fm_table_info_t*)`。名前と範囲を含む |
| `_at` のない位置指定 getter、「なし」を `NOT_FOUND` や番兵値で表していた読み出し | 位置指定 getter はすべて `_at`、省略可能な読み出しは `(…, int32_t* out_present, T* out)`、無い文字列は `NULL`、NaN や `-1` の代わりに `has_<field>`（`fm_sheet_evaluate_cf_range` は `today_serial` の前に `has_today_serial` を取る） |
| 名前の衝突や状態の競合が `FM_STATUS_INVALID_ARGUMENT` だった | `FM_STATUS_ALREADY_EXISTS`（7）と `FM_STATUS_PRECONDITION_FAILED`（9）。未知のオブジェクト id は `FM_STATUS_NOT_FOUND` |
| 52 個のステータスコード（`FM_STATUS_UNKNOWN_ERROR`、`FM_STATUS_CANNOT_REMOVE_LAST_SHEET`、`EVAL_*`、`GRAPH_*`、`CRYPTO_*` など、どの関数も返さなかったコード） | `formulon_status.h` から削除。一覧は CHANGELOG にあります |
| `fm_sheet_get_spill_info`、`fm_spill_info_t.engaged`、`fm_array_formula_info_t.engaged` | `fm_sheet_get_spill(wb, sheet_index, row, col, int32_t* out_present, fm_spill_info_t* out)` と `fm_sheet_get_array_formula(..., out_present, out)`。妨げられたアンカーは `blocked` を立てた present になる |
| `fm_table_style_options_t.present`、`fm_pivot_style_options_t.present`、XF を持たないセルに対する `fm_sheet_get_cell_xf_index` の 0 | `fm_sheet_get_table_style_options`、`fm_sheet_get_pivot_style_options`、`fm_sheet_get_cell_xf_index` は、出力のレコードまたは値の前に `int32_t* out_present` を取る。NULL は不可 |
| `fm_sheet_clear_pivot_field_date_group` | 削除。`fm_sheet_set_pivot_field_date_group(..., NULL)` でグループ化を解除する |
| `fm_sheet_set_drawing_anchor`、`fm_sheet_set_drawing_name`、`fm_sheet_remove_shape`、`fm_sheet_remove_slicer`、`fm_sheet_get_shape_count` / `_at`、`fm_sheet_get_slicer_count` / `_at` | `fm_sheet_update_drawing`、`fm_sheet_remove_drawing`、`fm_sheet_get_drawing_object_count` / `_at` |
| `fm_sheet_insert_rows(wb, sheet, row, count)` と他の 3 つ | `(wb, sheet, first, last)`。両端を含む |
| `fm_workbook_add_sheet(wb, name, out)`、`fm_workbook_move_sheet(wb, from, to)` | `fm_workbook_add_sheet(wb, name, insert_before, out)`（`NULL` の名前は次の既定名）と `fm_workbook_move_sheet(wb, from, insert_before)`。`insert_before == sheet_count` で末尾 |
| `size_t` の位置で指定していた入力規則とスパークライングループ | `const char*` の ID: `fm_sheet_get_validation`、`fm_sheet_update_validation`、`fm_sheet_remove_validation`、`fm_sheet_get_sparkline_group`、`fm_sheet_update_sparkline_group`、`fm_sheet_remove_sparkline_group`。`_count` と `_at` は残る |
| `FM_ANCHOR_KIND_*`、`FM_ANCHOR_EDIT_AS_*` | `_DEFAULT` が 0、ほかのメンバーは 1 から 3。`FM_SHAPE_PAINT_UNSET` は `FM_SHAPE_PAINT_DEFAULT`（0） |
| レコードのフィールドで「なし」を表す `-1` や `0xFFFFFFFF`（ピボットの `axis`、`cache_field_index`、`group_base_index`、`cache_index`、`show_as_base_field`、`show_as_base_item`、`fm_function_metadata_info_t.max_arity`、`fm_filter_column_t.dxf_index`、`fm_pivot_cache_options_t.missing_items_limit`） | `uint32_t` のフィールドに `has_<field>`。列挙型の 2 つのフィールドは `FM_PIVOT_AXIS_ABSENT` と `FM_CHART_EXTENDED_LAYOUT_ABSENT`。条件付き書式の色フラグ（`has_bar_border` と `has_data_bar_*` の色フラグ）は削除され、色がないことは `FM_COLOR_KIND_NONE` で表す |
| `<field>_engaged` フィールド（`fm_page_setup_t`、`fm_page_margins_t`、`fm_print_options_t`、`fm_cf_rule_t` など） | `has_<field>` |
| 定義名のワークブックスコープを表す `-1`、除外するデータフィールドなしを表す `SIZE_MAX`、表示形式の基準 `Previous` と `Next` の数値 | `FM_DEFINED_NAME_SCOPE_WORKBOOK`、`FM_PIVOT_DATA_FIELD_NONE`、`FM_PIVOT_SHOW_AS_BASE_PREVIOUS`、`FM_PIVOT_SHOW_AS_BASE_NEXT` |
| グラフタイトルの空の `text` や `formula` は `""` で読めた | タイトルの種類が使わないフィールドは `NULL` |
| `FM_STATUS_SHEET_INDEX_OUT_OF_RANGE`（5050）、`FM_STATUS_INVALID_SHEET_NAME`（5051）、`FM_STATUS_SHEET_COUNT_LIMIT_EXCEEDED`（5053）、`FM_STATUS_INDEX_OUT_OF_RANGE`（5054）。`FM_STATUS_FN_OVERFLOW`、`FM_STATUS_SEC_RESOURCE_LIMIT` | （10）、（11）、（12）、（13）。`FM_STATUS_FUNCTION_OVERFLOW` と `FM_STATUS_SECURITY_RESOURCE_LIMIT`。5050〜5054 は廃止され、再利用されない |
| `FM_STATUS_THREADED_COMMENT_INVALID`（9006） | 廃止され、番号は再割り当てされない。対象だった場合は `FM_STATUS_INVALID_ARGUMENT` を返す |
| レコード内の `int32_t`、`uint32_t`、`size_t` | 列挙フィールドは `int32_t`、系列の `c:idx` と xf インデックスは `uint32_t`、位置インデックスは `size_t`。`fm_picture_insert_spec_t` は `struct_size` で始まる |

## 追加されたもの

- `FormulonOptions.wasm` は、モジュールのバイト列か `WebAssembly.Module` を受け取ります。Worker など、`formulon.wasm` の場所を指定できない環境向けです。
- `convertCivilToSerial` と `convertSerialToCivil`（Python は `convert_civil_to_serial` と `convert_serial_to_civil`）は、暦の日付時刻と Excel のシリアル値を、どちらの日付システムでも相互変換します。
- すべての描画に、名前、説明、非表示フラグ、アンカーを変更する `update(patch)` が加わりました。`Picture`、`Chart`、`Shape` には `setZOrder` と `snapshot` が、`Slicer` には `setZOrder` があります。
- `wb.sheetCount`、`wb.hasSheet(ref)`、`formulon.listProfileIds()`、`wb.listThemeScriptFonts(scheme)`、`ws.getVisibility()` / `setVisibility()`、`ws.updateValidation()` / `updateCfRule()`、`pivot.getField()` / `getDataField()` / `getFilter()`、`cache.getRecordValue()`、`ooxml.setFill()` / `setBorder()` / `setCellXf()` / `setDxf()`、C の `fm_sheet_set_value` が加わりました。
- `getCellRectPt` と `getWidthModel` は、省略可能な `mode` を取ります。既定は `GeometryMode.Display` です。
- dispose し忘れた WASM の `Workbook` は、ネイティブパッケージと同じく、ガベージコレクションで解放されることがあります。[API の規約](/ja/guides/api-conventions#lifetime) を参照してください。
- JavaScript の `getTypedValue`、`getDate`、`getUsedRange`、`iterRows`、`getTabColor`、`setTabColor`、`enumName`、`ExcelError` クラスと、Python の対応するメンバー。`Workbook` はシートを反復でき、`getMemoryUsage` はネイティブ版と同じく WebAssembly パッケージにもあります。
- `eval -` は標準入力から数式を読み、`eval --in FILE` はワークブックに対して評価し、`dump --range A1:B2` はダンプを範囲で絞り、`--local` はローカライズされた数式テキストを受け付けます。
