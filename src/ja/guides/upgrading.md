---
description: 1.0 より前の Formulon のバージョン方針と、JavaScript・Python・C・CLI のコードを 0.19 リリースへ移行する手順、名前の変更、動作の変更をまとめます。
---

# アップグレード

## バージョン方針

Formulon は 1.0 より前の段階です。マイナーリリース（0.18 から 0.19 など）では API が非互換に変わることがあります。パッチリリース（0.19.1 など）では変わりません。破壊的な変更はすべて [CHANGELOG](https://github.com/libraz/formulon/blob/main/CHANGELOG.md) の BREAKING に載り、旧名と現在の名前の対応表が付きます。正確なバージョンを指定してインストールし、移行の前に、今のバージョンから新しいバージョンまでの CHANGELOG を読んでください。

## 0.19 への移行

0.19 リリースには、3 組の破壊的な変更があります。1 組目は新しい命名で、C、JavaScript、Python のすべての公開関数、型、フィールドが 1 つの規則に従います。以前の名前は CHANGELOG の Name migration に一覧があり、このページは、シグネチャの変更を伴う改名を繰り返し載せています。2 組目は、`Sheet` ハンドルのクラス、状態を返す代わりに例外を投げる呼び出し、JavaScript と Python でそろえたパッチ、部分更新、引数の形です。3 組目は、値の読み取りと入力の方法、色・引数エラー・構文エラーの報告、パーツ単位のメンバーの置き場所を変えるものです。背景の規則は [API の規約](/ja/guides/api-conventions) にあります。削除された形に別名は残していません。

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
| 消去できないキーへの `null`（`Shape.update` は無視していた） | `TypeError`。`null` を受け付けるのは消去できるキーだけで、図形のパッチで消去できるのは `fill` と `line` の 2 つだけ |
| `ShapeInput`、`SlicerInput` とそのパッチの、平らな `anchorKind`、`fromRow`、`toRow`、オフセット、サイズのキーと、`row` / `col` を持つ `addPicture` の `anchor` | ネストした 1 つの `anchor`: `{ kind?, editAs?, fromRow, fromCol, toRow, toCol, ... }`。平らなキーは `TypeError` で、`kind` を省略すると操作の既定（画像は 1 セル、グラフ・図形・スライサーは 2 セル）になる |
| `picture.rename(name)`、`chart.rename(name)`、`shape.rename(name)`、`picture.setAnchor(anchor)`、`chart.setAnchor(anchor)` | どの描画でも `drawing.update({ name, description, hidden, anchor })`。アンカーはキーごとにマージされ、省略したキーと省略した `kind` は現在の値を保つ。`Shape.update` と `Slicer.update` は固有のキーに加えて同じキーを受け取る。`slicer.update({ name })` は `PreconditionFailed` |
| `AnchorKind` と `AnchorEditAs` の数値（`OneCell` 0、`TwoCell` 1、`Absolute` 2） | `Default` が 0 になり、`OneCell`、`TwoCell`、`Absolute` は 1、2、3。固有の塗りや線がない図形は、`Unset` の塗りだったところが、`fill` と `line` が `null`（図形のスタイルで描かれる）として読める |
| `ChartDataSource.kind` は文字列だった | `ChartSourceKind` の数値。`None` は 0、`Ref` は 1、`Literal` は 2 |
| `pivot.addFieldSharedItem(field, cacheIndex, false)` | `pivot.addFieldItem(field, { cacheIndex }, { visible: false })`。Python は `add_field_item(field, cache_index=..., visible=False)`。`addFieldItem` はラベルか `{ cacheIndex }` のどちらか一方を取り、`addFieldSharedItem` は `PivotCache` にだけある |
| `cache.setWorksheetSource({ present: true, ref, sheet })` と `{ present: false }` | `cache.setWorksheetSource({ range, sheet, name })` と `cache.setWorksheetSource(null)`。`range` は `SheetRect` か A1 形式の範囲で、`sheet` はシート名のない範囲を修飾する。`getWorksheetSource()` はキャッシュにソースがなければ `null`、あれば `{ range, name }` を返す。`range` はシート番号と矩形を合わせた `SheetRect` か `null` |
| `pivot.setAnchor(rect)` | `pivot.setAnchor(cell)`。1 つのセル（`CellAddress` か `'C3'` のような A1 セル）を取り、`PivotInput.anchor` と同じ。Python は `set_anchor(cell)` |
| `ChartSeries.index`、`ChartDataSeries.index`、`ChartUnresolved.seriesIndex`、`seriesIndex` 引数 | `seriesId`。`addSeries` が返す。データ点の `index` は変わらない |
| `ExternalLink.index`、`axis` と `fieldName` を持つ `PivotFilterInput` | `ExternalLink.bookNumber`、`PivotFilterInput.fieldIndex`。`PivotFieldRef` で、ピボットフィールドのインデックスか、キャッシュフィールドのソース名 |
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
| `ws.evaluateCfRange(range, { today })` は `today` を省略すると、自分で選んだ日付で期間指定のルールを評価していた | `CfRangeEvaluationOptions`、つまり `{ today?, timePeriodRules? }`。`timePeriodRules: false` では日付を使わず、`TimePeriod` ルールは一致しない。両方を同時に指定すると `InvalidArgument` |
| `wb.addPivotCache(0)` | `wb.addPivotCache()` または `addPivotCache(null)` で id が割り当てられる。明示した `0` は `InvalidArgument` |
| 負の行・列・インデックスは `RangeError` だった | 負の位置は `StatusCode.IndexOutOfRange`（シートは `SheetIndexOutOfRange`）の `FormulonError`、負の座標や数量は `StatusCode.InvalidArgument`。`RangeError` は小数と有限でない数に残る |
| `recalcParallel(-1)` は `RangeError` だった | `InvalidArgument`。8 を超える数も同じ。引数は省略できる |
| `@libraz/formulon-native` は、合うプリビルドがないと import で例外を投げていた | import は成功し、`createFormulon()` がプラットフォーム名を示す通常の `Error` で reject される |
| `StatusCode.SheetIndexOutOfRange` 5050、`InvalidSheetName` 5051、`SheetCountLimitExceeded` 5053、`IndexOutOfRange` 5054。`FnOverflow`、`SecResourceLimit` | 10、11、12、13。`FunctionOverflow` と `SecurityResourceLimit`。数値ではなく `StatusCode` のメンバーと比較すること |
| `StatusCode.ThreadedCommentInvalid`（9006）、Python の `ThreadedCommentInvalidError` | 廃止され、番号は再割り当てされない。不正なタイムスタンプ、本文の外のメンション、空の人物名、返信への `done` は `InvalidArgument` |

```js run
import createFormulon from '@libraz/formulon'

const formulon = await createFormulon()
const wb = formulon.Workbook.createDefault()
try {
  const cache = wb.addPivotCache()
  cache.setWorksheetSource({ range: 'A1:C10', sheet: 'Sheet1' })
  console.log(JSON.stringify(cache.getWorksheetSource().range.rect)) // {"firstRow":0,"firstCol":0,"lastRow":9,"lastCol":2}
  cache.setWorksheetSource(null) // clears the source
  console.log(cache.getWorksheetSource()) // null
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
| `ws.addHyperlink(cell, link)`、`addHyperlinkRange` | `ws.setHyperlink(cell, link)`。`null` でリンクを削除します。リンクが覆うセルは `HyperlinkInput.range`（キーのセルから始まる `CellRect` か A1 範囲）で指定します |
| `ws.addRowBreak(row)`、`ws.addColumnBreak(col)` | `ws.setRowBreak(row, { first?, last?, manual? })`、`ws.setColumnBreak(col, ...)`。改ページは `{ row, first, last, manual }` として読み取れます |
| `pivot.addFieldSharedItem(field, cacheIndex)`、`pivot.updateItem` | `pivot.addFieldItem(field, { cacheIndex })`、`pivot.updateFieldItem` |
| `getStyleInfo()` / `updateStyleInfo()`、`TableProperties` のスタイルのフィールド | `Table` と `Pivot` の `getStyleOptions()` / `updateStyleOptions(patch)` |
| 条件付き書式ルールの `dxfId` | `dxfIndex` |
| `getActiveSheet()` | `activeSheet()` |
| 余白の `left`、`right`、`top`、`bottom`、`header`、`footer`、`scale`、`zoomScale` | `leftIn` など（インチ）、`scalePct`、`zoomPct` |
| `setRowHeight(rows, height)`、`width`、`defaultColWidth`、`defaultRowHeight` | `setRowHeight(rows, heightPt)`、`widthChars`、`defaultColumnWidthChars`、`defaultRowHeightPt` |
| `pxWidth` / `pxHeight`、`rotation`、`gapWidth`、`transparency` | `widthPx` / `heightPx`、`rotationDeg`、`gapWidthPct`、`transparencyPct` |
| `firstSliceAngle`、`normalFontSize`、フォントの `size`、`effectiveDefaultRowHeight` | `firstSliceAngleDeg`、`normalFontSizePt`、`sizePt`、`effectiveDefaultRowHeightPt`。単位のないフィールド（`indent`、`textRotation`、`fitToWidth`、`fitToHeight`）は名前が変わらない |

既定値も 3 つ変わりました。入力規則の `allowBlank`、`showInputMessage`、`showErrorMessage` は Excel のダイアログと同じく `true` が既定なので、`allowBlank` を省略した規則は空セルを許可します。シート保護の `allow*` フラグは Excel の既定値（セルの選択は許可、それ以外は不許可）から始まります。新しいテーブルやピボットは、ワークブックのテーブルスタイル既定値からスタイルを取り、未設定なら行の縞模様つきの `TableStyleMedium2` です。

すでに使われている名前や id は `StatusCode.AlreadyExists`（Python では `AlreadyExistsError`）を投げ、ワークブックの状態が原因の拒否は `StatusCode.PreconditionFailed` を投げます。対象は、最後のシートまたは表示中の最後のシートの削除、非表示のシートのアクティブ化、別のオブジェクトと重なるテーブルやピボットテーブルの範囲、使用中のピボットキャッシュです。以前はどれも `InvalidArgument` か専用のコードでした。`CannotRemoveLastSheet` をはじめ、どの呼び出しも返さなかった 51 個のステータスコードは削除されています。未知のオブジェクト id（グラフ、描画オブジェクト、図形、スライサー、画像、スレッドコメント、ピボットキャッシュ）は `NotFound`、別のワークブックのハンドルは JavaScript でも Python でも `InvalidArgument` です。

セッターは Excel が拒否する値を `InvalidArgument` で拒否するようになりました。行の高さが 409 pt 超、列幅が 255 文字超、フォントサイズが 1 から 409 の範囲外、セルの文字数が 32,767 超、ズームや印刷倍率が 10 から 400 の範囲外が対象です。そうした値を持つファイルは、Excel と同じように丸められて読み込まれます。

パッチでは、`undefined`（Python では引数の省略）がフィールドを保持し、`null`（`None`）が消去できるフィールドを消去し、値が設定を表します。ほかのフィールドへの `null` は、消去状態を持たない真偽値のキーも含め、どのパッチ経路でも `TypeError` です。保護範囲のパスワード系フィールド、図形の `fill` と `line`、`PageSetupPatch.orientation` は消去できます。`ws.updateView(patch)`（`ws.update_view`）が個別のビューセッターに代わる 1 回の呼び出しで、固定と分割を同時に指定したパッチは `InvalidArgument` です。省略可能な文字列が無いときは、空文字列ではなく `null`（`None`）を返します。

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
| `dxfIndexEngaged`、`barLengthPct`、`barFill`、`barBorderEngaged`、`iconSetName`、`iconIndex` などの平坦なフィールドを持つ 1 つのレコードだった `CfMatch` | `kind` で区別される 4 つの形のいずれか。`dxfIndex`（ルールが書式を適用しない場合は `null`）、`color`、`bar`（`lengthPct`、`axisPositionPct`、`isNegative`、`fill`、`border` または `null`、`gradient`、`direction`）、`icon`（`iconSet`、`iconIndex`） |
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
| `Column` 0 | `ChartPlotType.Bar` 0 と `barDirection: ChartBarDirection.Column` |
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
| `shape.update(...)` と `slicer.update(...)` は `None` を「変更なし」に使っていた | 引数の既定値は `UNCHANGED`。`None` は `Slicer.update(style=None)` では消去、それ以外では `TypeError` |
| `picture.set_anchor(row=2, col=0)`、`rename(name)`、`add_picture(..., row=0, col=0)`、`add_chart(..., row=14, col=0)`、`add_shape` と `add_slicer` の平らな `anchor_kind=`、`from_row=` | `DrawingPlacementInput`、`ShapeInput`、`SlicerInput` の `anchor`（`DrawingAnchorInput`）1 つ。既存のオブジェクトは `drawing.update(name=, description=, hidden=, anchor=)` で変更し、アンカーはフィールドごとにマージされる: `picture.update(anchor=DrawingAnchorInput(from_row=2, from_col=0))`、`add_picture(data, DrawingPlacementInput(anchor=DrawingAnchorInput(from_row=0, from_col=0)))` |
| `set_cell_phonetic_properties(row, col, font_index=..., type=..., alignment=...)` | `set_cell_phonetic_properties(row, col, PhoneticProperties(...))` と `(a1, properties)`。入力では `present` は無視される |
| `ChartInsertKind` を使う `ws.add_chart(kind, source, grouping=..., anchor=...)` | `ws.add_chart(ChartInput(type=ChartPlotType.BAR, range=..., bar_direction=..., anchor=DrawingAnchorInput(...)))`。`ChartInsertKind` は削除され、序数は上の表にある |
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
| 矩形の引数をキーワードで渡すときの名前がまちまちだった | `range`（`get_values(range)`、`add_merge(range)`、`update_cell_format(range, ...)` など）か、`add_data_table(rect, ...)` のように JavaScript のフィールド名。壊れるのは、その引数をキーワードで渡している呼び出しだけ |
| `TableProperties.header_row_count`、`totals_row_count` | `header_row`、`totals_row`（真偽値） |
| `ChartDataSource.kind` が `"none"`、`"ref"`、`"literal"` | `IntEnum` の `ChartSourceKind` |
| `ProtectedRange` の文字列フィールド（`password`、`algorithm_name`、`hash_value`、`salt_value`、`security_descriptor`）は、ない場合 `None` だった | JavaScript と同じ `""` |
| `formulon.LIB` | パッケージ直下の名前空間から削除。パッケージの関数を使う |
| `ErrorName`、`MarginsPt`、`PageLayout`、`Paper`、`Cfvo`、`CellInput`、`PassthroughPart` | `LocaleErrorName`、`PaginationMargins`、`PaginationPage`、`PaginationPaper`、`CfValueObject`、`CellValueInput`。`list_passthroughs()` はパーツ名を `str` で返す |
| `ConditionalFormatInput(type=..., ...)`、`ColorScale`、`DataBar`、`IconSet` | ルールの種類ごとのデータクラス（`CfCellIsRuleInput`、`CfColorScaleRuleInput` など）と、ペイロードの `CfColorScaleInput`、`CfDataBarInput`、`CfIconSetInput`。`ConditionalFormatInput` はそれらの Union |
| `PivotDataFieldInput(name, field_index)`、`ChartSeries.index`、`ExternalLink.index`、`ChartCategories.format_code` | `PivotDataFieldInput(field_index, name=None)`、`series_id`、`book_number`、`number_format` |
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
| `ws.getAutoFilterXml` とその setter。ページ設定、余白、印刷オプション、ヘッダーとフッター、シートのプロパティも同様。`setColumnStyle`、`setRowStyle` とそのクリア、`getCellXfIndex`、`setCellXfIndex`、`clearCellXfIndex`、`setRangeXfIndex` | 同じ名前を `ws.ooxml` に置く。`ColumnLayout.styleXf` と `RowLayout.styleXf` は `ws.ooxml.getColumnXfIndex(col)` と `ws.ooxml.getRowXfIndex(row)` で読む |
| `fgArgb`、`bgArgb`、`colorArgb` などの `*Argb` キー | `fg`、`bg`、`color`。`'#RRGGBB'` 文字列か `Color`（`kind`、`rgb`、`theme`、`tint`、`indexed`） |
| `Shape.update({ fillRgb, lineRgb })` | `Shape.update({ fill, line })`。グラフの塗り・線のレコードで、`color` は `Color`。`null` で図形固有の塗りと線を外し、図形のスタイルで描かれる |
| 条件付き書式や検証の数値の `type`、`op`、`timePeriod`、`iconSet` | `CfRuleType`、`ComparisonOperator`、`DatePeriod`、`CfValueObjectType`、`IconSetName`、`ValidationType` の表で名前が付く。`operator` と `timePeriod` は新しい数値になる（`ComparisonOperator` は入力規則やオートフィルターの条件と共通で、`DatePeriod` はファイル形式の順序に従う）ので、保存済みの数値は意味が変わる。ほかの表の数値は同じ。`CfIconInput.iconSet` は `IconSetName` の数値 |

### エントリーポイント、シート、コレクション

シート単位の呼び出しはワークブックから `Sheet` ハンドルに移り、シートの引数はなくなります。

```diff
- wb.setNumber(sheet, row, col, 42)
+ wb.sheet(sheet).setNumber(row, col, 42)
```

```diff
- wb.set_number(sheet, row, col, 42.0)
+ wb[sheet].set_number(row, col, 42.0)  # or wb.sheet(sheet)
```

ワークブック全体を対象にする呼び出し（`save`、`recalc`、`addFont`、`setDefinedName`、`setProfileId` など、シートの引数がないもの）は `Workbook` に残ります。

| 以前 | 現在 |
| --- | --- |
| `const Module = await createFormulon()`。`@libraz/formulon-native` のトップレベルから `Workbook` と `evalFormula` をエクスポート | `const formulon = await createFormulon()` は、どちらのパッケージでも `Formulon` オブジェクトに解決される。ネイティブパッケージにトップレベルの `Workbook` はなく、`formulon.Workbook` を使う |
| `{ status, ... }` の結果に対する `if (!r.status.ok)`、`r.value`、`r.index`、`r.bytes`、`lastErrorMessage()` | 呼び出しは値を返し、失敗すると `FormulonError`（`code`、`message`、`context`）を投げる。`try` / `catch` を使う。リストの結果は通常の配列で、一致なしの検索は `null`。結果の型は `Result` の接尾辞を失い、更新の入力は `Patch<T>` を取る |
| 2 つのパッケージをまたぐ `e instanceof FormulonError` | 1 つのパッケージの中では成り立つ。`@libraz/formulon` と `@libraz/formulon-native` をまたぐときは `e.name === 'FormulonError'` で判定する |
| `saveAs(format)` | `wb.save(format)` |
| 数値と比較していた値の種類 | `kind` で判別するユニオン。`v.kind === ValueKind.Error` のように比較する。値は種類ごとのフィールドだけを持ち、`boolean` は本物の `boolean` |
| embind の `delete()`、`clone()`、`isDeleted()`、`wb instanceof Module.Workbook`、`wb.$$` | `wb.dispose()` か `wb[Symbol.dispose]()`、および `wb.disposed`。解放済みのワークブックへのほかの呼び出しは、`StatusCode.BindingInvalidHandle` の `FormulonError` を投げる。`Workbook` は `createFormulon()` の呼び出しごとに作り直される通常のクラスで、2 回の呼び出しがクラスを共有することはない |
| すべてのシート単位の呼び出しで、最初の引数にシートのインデックスか名前を渡していた | `wb.sheet(key)` は、インデックス、名前（大文字小文字を区別しない）、別の `Sheet` のいずれかから `Sheet` を返す。同じシートを指すなら `wb.sheet(0)` と `wb.sheet('Data')` は同じオブジェクトで、ハンドルは追加、コピー、移動、名前の変更を通してシートに追従する。`removeSheet` のあとは `StatusCode.NotFound`（Python は `NotFoundError`）を投げる |
| `sheetCount()`、`sheetName(i)`、`renameSheet(s, n)`、`moveSheet(s, i)` | プロパティ `wb.sheetCount`（Python は `len(wb)`）、`hasSheet(ref)`（`ref in wb`）、`sheet(i).name`、`wb.sheet(s).rename(n)`、`wb.sheet(s).move(i)`。`sheet(name).index` は名前でシートを探し、なければ例外を投げる |
| `tableCount()` と `tableAt(i)`、`getCellPhoneticRunCount` と `getCellPhoneticRun`、そのほかの件数とインデックス付きゲッターの組 | 1 回の `list*` 呼び出しが新しい配列を返す。`listTables()[i]`、`getCellPhoneticRuns(row, col)`、`listCells`、`listPivots`、`PivotCache.listFields`、`PivotCache.listFieldSharedItems`、`listFonts`、`listFills`、`listBorders`、`listCellXfs`、`listCellStyleXfs`、`listDxfs`、`Pivot.listFieldItems`。残るのは `PivotCache.getRecordCount` だけ |
| `listTables()`、`listPivots()`、`listCharts()`、`listShapes()`、`listSlicers()` はレコードを返していた | ハンドルを返す。`JSON.stringify` に渡す前に、各要素を `getProperties()` に通す。レコード型はハンドルのクラス名に `Properties` を付けた名前になる。`TableEntry` は `TableProperties`、`ChartInfo` は `ChartProperties`、`ImageResult` は `ImageInfo`、`ImageInsertOptions` は `DrawingPlacementInput`、`DrawingObject` は `DrawingProperties`、`Shape` は `ShapeProperties`、`Slicer` は `SlicerProperties`、`PivotProperties` は新規。Python では `Table`、`Chart`、`Shape`、`Slicer` がハンドルのクラスになり、`__all__` はクラスと `*Properties` レコードの両方をエクスポートする |
| `pivotFieldAdd(sheet, p, spec)`、`pivotSetName` | `ws.pivot(p).setFieldAxis(field, axis)` と `addDataField(spec)`、`Pivot.rename`。親は `add*`、`remove*`、`list*` とアクセサ（`ws.table(name)`、`ws.pivot(p)`、`ws.chart(id)`）を保ち、`add*` はすべてハンドルを返す |
| `evalFormula`、`setSheetFitToPage(sheet, b)`、`setSparklineGroupSparklines`、`setThreadResolved`、`insertImage`、`removeShape`、`removeSlicer`、`listDrawingObjects` | `evaluateFormula`（Python は `evaluate_formula`）、`ws.updatePageSetup({ fitToPage: b })`、`updateSparklineGroup` と `updateThreadedComment` に統合、`addPicture`、`removeDrawing`、`listDrawings`（`listPictures` は新規） |
| ピボットの表示形式としての `String(addNumFmt(code))` | 書式コードそのもの |
| `Workbook` にあった `getFunctionMetadata` などの状態を持たない関数 | `Formulon` オブジェクトのメンバー。`getFunctionMetadata`、`listFunctionNames`、`localizeFunctionName`、`canonicalizeFunctionName`、`localizeFormula`、`canonicalizeFormula`、`getLocaleFacts`、`compareText`、`getCollationClasses`、`getImageInfo`。Python にはモジュールレベルの `get_image_info` がある |
| `errorDisplayName(code)`。未知のコードでは `#UNKNOWN!` を返していた | `ErrorDisplayName[ErrorCode.Div0]`、Python は `ErrorCode.display_name`。未知のコードは JavaScript では `undefined`、Python では `ErrorCode(code)` が `ValueError` を送出する |

### エラー、ログ、オプション

| 以前 | 現在 |
| --- | --- |
| 引数エラーの文面が WebAssembly パッケージ、ネイティブパッケージ、Python で異なった（`formulon: ` 接頭辞、`argument <n>`、`uint32` のような C の型名） | 3 つとも `<Class>.<method> <path> <constraint>` の 1 つの形。たとえば `Sheet.updateView patch.zoomPct must be an integer` や `Sheet.remove_validation validation 99 is out of range (0 items)`。`<Class>` は呼び出しを行ったクラス、`<path>` はレコードのフィールドを含む引数名（`patch.sparklines[2].location`）、制約は [API の規約](/ja/guides/api-conventions#errors)にある固定の語彙から選ばれる。比較にはクラスと `code` を使い、文面は使わない |
| 符号なしフィールドや座標への負の値は `RangeError`、32 bit を超える値も `RangeError` だった | 負の値は `InvalidArgument`（Python は `InvalidArgumentError`）。小数、NaN、無限大は `RangeError`（Python は `TypeError`）、32 bit を超える値は `RangeError`（Python は `ValueError`）、末尾を超えるインデックスは `IndexOutOfRange` |
| `setDate1904('yes')`、`setCalcOnSave(null)`、`parseReference(text, { r1c1: 1 })`、`updateView({ showGridLines: 1 })`。Python の `set_date1904(1)`、`format_reference(range, absolute=1)` は真偽として解釈されていた | `TypeError`。真偽値の引数やフィールドは `true` と `false` だけを取る |
| `Workbook.setIterative` のエラー、別のラベルの `PivotCache` のエラー、静的ファクトリやモジュール関数への余分な引数 | エラーのラベルは `Workbook.updateIterative` と `PivotCache.<method>`。`Workbook.createDefault`、`Workbook.load`、モジュール関数は `takes at most <n> arguments` を投げる |
| `Formulon` オブジェクトの `getStatusName(code)`、Python の `get_status_name(code)` | `enumName(StatusCode, code)`、Python は `enum_name(StatusCode, code)`。C には `fm_get_status_name` が残る |
| エンジンの JSON 行を `Uint8Array` で受け取り、ステータスを返す `setLogSink(sink)` のシンク | シンクは解析済みの `LogEvent`（`{ level, event, ...fields }`、`level` は `LogLevel`）を受け取り、それを自分で所有する |
| 検査されないオプションの袋だった `createFormulon(options)` | どちらのパッケージも、オブジェクトでない値、未知のキー、関数でない `locateFile`・`print`・`printErr`、空または非バイナリの `wasm` を `TypeError` で拒否する。ネイティブパッケージは値を無視する。`FORMULON_NATIVE_ROOT` は、プリビルドを探すディレクトリを置き換える |
| `canonicalizeFormula` と `localizeFormula` は不正なテキストも書き換えていた | どちらも文法を検査し、渡したテキストへの `parseError` のオフセット（UTF-16）つきで投げる。Python の `canonicalize_formula` と `localize_formula`、`--profile` 付きの CLI `eval` も同じで、CLI は入力したとおりのテキストでの位置を出力する |
| `formatReference(range, ReferenceRangeInput)`、Python の `format_reference` | `formatReference(range, { sheetName, absolute })`。`range` は A1 文字列、`CellRect`、`ParsedReference` のいずれか。`ReferenceRangeInput` は削除。Python は `format_reference(range, sheet_name=None, absolute=False)` |
| 型のない袋を取る `evaluateCfRange(range, { today, timePeriodRules })` | オプションは `CfRangeEvaluationOptions` 型の `evaluateCfRange(range, options?)`。位置引数の `todaySerial` はなくなり、`today` を省略するとピン留めした時計、なければローカルの日付になる |
| タグ付きの `Value` だけを取る `formatValue(value, formatCode)` | あらゆるネイティブのセル値（数値、文字列、真偽値、`Date`、`ExcelError`、タグ付きの `Value`）を取り、`setValue` と同じ規則で変換する。`undefined` と配列は `TypeError`。Python の `format_value` も同じ変換をする |
| `getCellsInRange(range, cursor, limit)`、`getInvalidCells(cursor, limit)` | `getCellsInRange(range, { cursor, limit })`、`getInvalidCells({ cursor, limit })` は `PageOptions` オブジェクトを取る。3 つ目の位置引数は `TypeError` |
| `getColumnWidthPt`、`getRowHeightPt`、`SheetOoxml.getColumnXfIndex`、`getRowXfIndex` はインデックスを取った | A1 の列や行（`'B'`、`'3'`）も受け付ける。`'B:D'` のような範囲は `InvalidArgument` |
| `SheetView.showRowColHeaders`。`SheetFormatDefaults` のキー `defaultColWidthChars`、`baseColWidthChars`、`effectiveDefaultColWidthChars` | `showRowColumnHeaders`。`defaultColumnWidthChars`、`baseColumnWidthChars`、`effectiveDefaultColumnWidthChars`（Python は `default_column_width_chars` など。`update_format_defaults` のキーワードでもある） |
| `PivotFilterInput.value` と `valueHigh` は `null` にできなかった。`TableColumnTotalsInput` は `name` を必須としていた | どちらも読み取りが返すレコードを受け付ける。`null` は未設定を表し、`name` は無視される。`Sheet.addProtectedRange(input)` は引数名が `input` |

### 日付、値、セルの書式

| 以前 | 現在 |
| --- | --- |
| `setValue(Date)` と `setPinnedNow(Date)` は UTC のフィールドを読んでいた | `Date` はローカルの getter（`getFullYear()` から `getSeconds()`、ミリ秒は切り捨て）で読む。Python が naive な `datetime` を読むのと同じ。Invalid Date は `RangeError` |
| 日時の引数が呼び出しごとに別の形を取っていた | どこでも 1 つのユニオン。`CivilTime`（`hour`、`minute`、`second` の既定は 0）か `Date`、Python は `date` か `datetime`。対象は `setValue`、`setPinnedNow`、`ThreadedCommentInput.created`、`PivotCache.setRecordValue`、`PivotCache.addFieldSharedItem`、`PivotDateGroupInput` の `start` と `end`、`convertCivilToSerial`、`evaluateCfRange` の `today` オプション |
| `YYYY-MM-DDTHH:MM:SS.ss` 形式の文字列だった `ThreadedCommentInput.created` | `ThreadedCommentInput.created` は `Date` を UTC の getter で、civil オブジェクトを UTC として読む。Python は aware な `datetime` を UTC に変換し、naive なものと `date` は UTC として扱い、`created` は naive な UTC で返す。ほかのスロットは、これまでどおり aware な `datetime` を `ValueError` で拒否する |
| `PivotCache.addFieldSharedItem(field, value, { date: true })` | `Date` は日付、数値は数値として扱う。オプションはなくなった。日付項目の値は、どちらのバインディングでもシリアル値。`PivotCacheValue` は `isDate`（Python は `is_date`）を持ち、ピボットのセルはシリアル値を読み、日付であることは `numberFormat` が示す |
| 文字列だった `ThreadedComment.created` | `CivilTime`（Python は `datetime`）。スタンプがない、または解析できないときは `null`。`getDate` はローカルのフィールドにシリアル値を載せた `Date` を返すので、`ws.setValue(r, c, ws.getDate(r, c))` は元に戻る |
| タグ付きの `Value` を返す `evaluateCfFormula`、`Value.to_python()`、エラーコードの数値を取る `setError`、`Value` を取る `validateValue` | `evaluateCfFormula` は `boolean` を返す（`evaluate_cf_formula` と同じ）。`formulon.to_native(value)` が `Value.to_python()` の代わり。`setError` は `ExcelError` も受け付ける。`validateValue`（`validate_value`）は `setValue` の値のユニオンを受け付ける |
| スカラーだけを展開する `formulon.toNative(value)` | `Value` を `null`、数値、真偽値、文字列に変換する。エラー、配列、参照、ラムダは `Value` のまま。Python の `formulon.to_native(value)` も同じ |
| `valueKind`、`valueInt`、`valueDouble`、`valueText`、`valueHighText` を持つピボットフィルターと `PivotFilterOperandKind` | `value` と `valueHigh`（数値、文字列、`null`）。`PivotFilterOperandKind` は両バインディングで削除。ピボットのセルの `value` と共有項目の `value` はネイティブ値なので、`cell.value.text` は `cell.value` になる |
| `setCellFormat(range, patch)` | `updateCellFormat(range, patch)` と `getCellFormat(cell)`（Python は `update_cell_format`、`get_cell_format`）が、表示形式、フォント、塗り、罫線、配置、保護を変更・読み取りする。省略したキーは属性を保ち、`null` は消す。列全体（`"D:D"`）、行全体（`"3:3"`）、シート全体の範囲は、その軸の書式を設定する。`getCellFormat` は `source` を報告し、XF インデックスは `ws.ooxml.getCellXfIndex` に残る。Python では `add_border` がレコードを、`add_cell_xf` が `CellXfInput` を取る |
| `getNumFmtString(id)`、`addNumFmt(code)`。書式の名前としての `numFmtId` | `numberFormat` がどこでも共通の名前。`getNumberFormat(id)` と `addNumberFormat(code)` が書式の表を扱い、`numFmtId` は XF レベルの ID にだけ残る。`Dxf` は `numberFormat` を書式コード（`string \| null`）として持ち、ID は保存時に割り当てられる |
| `CellXf.styleXf`、および XF インデックスに使っていた「style」 | `styleXfIndex`。配置は `horizontal` と `vertical`。XF インデックスの系列は `*Xf*` の綴りになり（`setColumnXfIndex`、`setRowXfIndex`、`getColumnXfIndex`、`getRowXfIndex`、`remapRangeXfs`、`snapshotRangeXfs`、`restoreRangeXfs`）、「style」は名前付きスタイルだけを指す。アイコンセットは `iconSet` と `iconIndex` を使い、`setCellPhoneticProperties` は `fontIndex` を取る |
| `wb.ooxml.setCellStyle`、`getCellStyle`、`removeCellStyle`、`listCellStyles`、`hasPassthrough` | テーブルスタイルとセルスタイルのレジストリ（`list`、`get`、`set`、`remove`）は `Workbook` にある。`hasPassthrough(path)` は真偽値を返し、`setDefaultFont` には `getDefaultFont()` が加わる |
| 追加用の `ShapeInput`、`SlicerInput`、グラフ系列の追加が、パッチと同じレコードだった | 必須キーを持つ別の型に分かれた。`ShapeInput` と `ShapePatch`、スライサーとグラフ系列の追加も同様。シグネチャのフィールド名は `signature` に統一 |
| `CfValueObjectInput`、`CfIconInput` | `CfValueObject`、`CfIcon` |

### メソッドの形

名前は JavaScript のものです。Python は snake_case の対応する名前を使い、レコードの引数はキーワード専用の引数リストになります。

| 以前 | 現在 |
| --- | --- |
| `setIterative(enabled, maxIterations, maxChange)` | `updateIterative(patch)`。省略したフィールドは保存済みの値を保つ。`maxIterations` は設定するとき 1 から 32767。0 や、それより大きい値は `InvalidArgument` で、32767 として保存されることはない。負の `maxChange` は `InvalidArgument` |
| `setPinnedNow(y, m, d, h, mi, s)` | `CivilTime` か `Date` を取る `setPinnedNow(time)`。`null` で固定を解除する。Python は naive な `datetime.datetime` を取って返す |
| `setSheetPrintTitles(sheet, repeatRows, repeatCols)`、`getSheetPrintTitles(sheet)` | `ws.setPrintTitles(titles)`、`ws.getPrintTitles()`。`PrintTitles = { rows: Span \| null, columns: Span \| null }`、`Span = { first, last }`（0 始まり、両端を含む）。`Pagination.printTitles` も同じ型 |
| `pivotSetGrandTotals(sheet, pivot, rows, cols)`、`PivotGrandTotals.cols` | `ws.pivot(pivot).updateGrandTotals({ rows, columns })`、`columns` |
| 空のテキストでコメントを削除していた `setComment(sheet, row, col, author, text)` | `ws.setComment(row, col, { text, author? })` は、空のテキストも含めてコメントを書き込む。`ws.setComment(row, col, null)` は削除し、コメントがなければ何もしない。スレッド形式のコメントを持つセルは `AlreadyExists` |
| 全ゼロのレコードで解除していた `setWorkbookProtection(p)` と `setSheetProtection(sheet, p)` | `wb.setWorkbookProtection(null)` と `ws.setSheetProtection(null)` で解除する。全ゼロのブック保護レコードも、これまでどおり解除になる。シート保護に `enabled` フィールドはなく、レコードがあれば保護中。`updateSheetProtection(patch)` が個別のフラグを変える |
| `setCellPhoneticRuns(sheet, row, col, runs)` | `ws.setCellPhoneticRuns(row, col, runs)`。`null` と `[]` は消去 |
| `addHyperlink(sheet, row, col, target, display, tooltip, location)` | `ws.setHyperlink(row, col, { target, location?, display?, tooltip? })` がセルのリンクを設定または置換する。`target` が `null` ならブック内リンクで `location` が必要。`range` でリンクを複数のセルに広げる |
| `removeMergeAt` | `removeMerge` |
| `setThemeScriptFont(major, script, typeface)` | `setThemeScriptFont({ scheme, script, typeface })`。`scheme` は `FontScheme`（`Major` か `Minor`）。`getThemeScriptFont({ scheme, script })`。Python は `set_theme_script_font(ThemeScriptFont(scheme=..., ...))`。`FontScheme.None` とそれ以外の値は `InvalidArgument` |
| `editThreadedComment(sheet, id, text, mentions)`、`addThreadedComment(sheet, partial)` | `ws.updateThreadedComment(id, { text?, mentions? })`、`ThreadedCommentInput` を取る `ws.addThreadedComment(input)` |
| `setDefinedName`、`setDefinedNameScoped`、`setDefinedNameAttrs` | `setDefinedName({ name, formula, scope?, comment?, hidden? })`。`scope` はシートのインデックスか名前で、`null` か省略ならブック全体。`getDefinedName` と `removeDefinedName(name, scope?)` も同じ形。既存の名前を設定すると全属性が置き換わり、数式が空だと `InvalidArgument`（削除は `removeDefinedName`） |
| `getTheme(): Theme` | `getThemeFonts(): ThemeFonts` と `getThemeColors(): ThemeColors`。`Theme` 型はなくなった |
| `setSheetViewMode(sheet, mode: string)`、`setSheetTabHidden(sheet, hidden)` | `SheetViewMode` を取る `ws.updateView({ viewMode })`。タブの状態は `ws.setVisibility(visibility)` で、非表示（very hidden）も扱う。`SheetView.tabHidden` はなくなった |
| インラインのオブジェクトを取る `setTableStyleDefaults` と `setSheetFormatDefaults` | `updateTableStyleDefaults` と `updateFormatDefaults` は `...Patch` レコードを取る。省略したキーは値を保ち、`null` は null を許すキーを消去する |
| `pivotFieldSetAxis(..., axis \| -1)`、`pivotCacheCreate(requestedId = 0)`、`pivotFieldSetNumberFormat(..., utf8)` | `pivot.setFieldAxis(field, axis: PivotAxis \| null)`、`addPivotCache(requestedId?)`、書式コードを取る `pivot.updateField(field, { numberFormat })` |
| `setColumnStyle`、`setRowStyle` | `setColumnXfIndex`、`setRowXfIndex` |
| 空文字列で値を消していた `set*Xml(sheet, '')`、`setCellPhonetic(..., '')`、空のキャプション、カスタム名、表示形式、スタイル名 | `null` を渡す。対応するゲッターは `''` の代わりに `null` を返す |
| `setSheetPrintArea(sheet, '')` | `ws.setPrintArea(null)` と `ws.setPrintArea([])` のどちらでも消去する。`getPrintArea` は未設定なら `null`（Python は `None`）を返し、JavaScript では `[]` だった |
| `PivotCache.setOptions` | `PivotCache.updateOptions` |
| タイトルや凡例がないグラフは、`kind` や `position` が `None` のレコードを返していた | `title: null` と `legend: null`。パッチで `null` を渡すと削除する |
| `Chart.setDisplay(sheet, objectId, blanksAs, plotVisibleOnly)` | `Chart.updateDisplay(patch)`（Python は `update_display`）。キーは `blanksAs`、`plotVisibleOnly`、`naAsBlank`。省略したキーは要素を保ち、`null` は要素を削除し、値は設定する |
| 何も返さなかった `addMerge`、`addDataTable`、`addPerson`、`PivotCache.addFieldSharedItem` | 作ったものを返す。保存された `CellRect`、結果範囲の左上の `CellAddress`、保存された ID、新しい項目のインデックス |

### 列挙型

「なし」を表していたメンバーは表から取り除かれ、フィールドや引数は `null`（Python は `None`）になります。取り除かれたメンバーを読むと、JavaScript では `undefined`、Python では `AttributeError` になり、設定すると `TypeError` を投げます。

| 列挙型 | 取り除かれたメンバー | 現在 |
| --- | --- | --- |
| `ChartAxisCrosses`、`BlanksAs`（以前の `ChartBlanksAs`） | `Absent` | `null` |
| `ChartLegendPosition` | `None` | `null`（凡例なし） |
| `ChartTitleKind` | `None` | `null`（タイトルなし） |

ファイル形式に既定値がある閉じた集合は、その既定値を 0 に置き、残りをフォーマットのスキーマの順に並べます。機能ごとに表があった概念は、1 つの表にまとまりました。名前でなく数値を書いているコードは意味が変わります。

| 列挙型 | 以前 | 現在 |
| --- | --- | --- |
| `AnchorEditAs` | `TwoCell` 0、`OneCell` 1、`Absolute` 2 | `Default` 0、`OneCell` 1、`TwoCell` 2、`Absolute` 3 |
| `ChartAxisCrosses` | `AutoZero` 1、`Min` 2、`Max` 3、`At` 4 | `AutoZero` 0、`Min` 1、`Max` 2、`At` 3 |
| `ChartLegendPosition` | `Bottom` 1、`Top` 2、`Left` 3、`Right` 4、`TopRight` 5 | `Right` 0、`Bottom` 1、`TopRight` 2、`Left` 3、`Top` 4 |
| グラフの `blanksAs` 用の `BlanksAs`（以前の `ChartBlanksAs`） | `Gap` 1、`Zero` 2、`Span` 3 | `Zero` 0、`Gap` 1、`Span` 2 |
| スパークライングループの `emptyCellsAs` 用の `BlanksAs`（以前の `SparklineEmptyCells`） | `Gap` 0、`Zero` 1、`Span` 2 | `Zero` 0、`Gap` 1、`Span` 2 |
| `PivotSortOrder` | `Descending` 0、`Ascending` 1、`Manual` 2 | `Manual` 0、`Ascending` 1、`Descending` 2 |
| `cellIs` ルール用の `ComparisonOperator`（以前の `CfOperator`） | `LessThan` 0、`LessThanOrEqual` 1、`Equal` 2、`NotEqual` 3、`GreaterThanOrEqual` 4、`GreaterThan` 5、`Between` 6、`NotBetween` 7 | `Between` 0、`NotBetween` 1、`Equal` 2、`NotEqual` 3、`LessThan` 4、`LessThanOrEqual` 5、`GreaterThan` 6、`GreaterThanOrEqual` 7 |
| 入力規則用の `ComparisonOperator`（以前の `ValidationOperator`） | `GreaterThan` 4、`LessThan` 5、`GreaterThanOrEqual` 6、`LessThanOrEqual` 7 | `LessThan` 4、`LessThanOrEqual` 5、`GreaterThan` 6、`GreaterThanOrEqual` 7 |
| オートフィルターの条件用の `ComparisonOperator`（以前の `FilterOperator`） | `Equal` 0、`LessThan` 1、`LessThanOrEqual` 2、`NotEqual` 3、`GreaterThanOrEqual` 4、`GreaterThan` 5 | `Equal` 2、`NotEqual` 3、`LessThan` 4、`LessThanOrEqual` 5、`GreaterThan` 6、`GreaterThanOrEqual` 7 |
| ルールの `timePeriod` 用の `DatePeriod`（以前の `CfTimePeriod`） | `ThisWeek` 4、`LastWeek` 5、`NextWeek` 6、`ThisMonth` 7、`LastMonth` 8、`NextMonth` 9 | `ThisMonth` 4、`LastMonth` 5、`NextMonth` 6、`ThisWeek` 7、`LastWeek` 8、`NextWeek` 9 |

同じように数値が動いた `AnchorKind` は、このページ最初の表にあります。`SlicerSortOrder` は `Ascending` 0 と `Descending` 1 のままです。ユーザー定義のオートフィルター条件は、必ず演算子を明示し、範囲でない 6 つのメンバーだけを取ります。そこでの `Between` と `NotBetween` は `InvalidArgument` です。ユーザー定義の列は、`customCount`、`operator1`、`value1`、`operator2`、`value2` の代わりに、1 つか 2 つの `conditions`（`{ operator, value }`）を持ちます。

閉じた集合を文字列で表していたものは、数値になりました。これらのフィールドに文字列を渡すと `TypeError` です。

| 列挙型 | フィールド | 以前 | 現在 |
| --- | --- | --- | --- |
| `TableTotalsRowFunction` | `TableColumn.totalsRowFunction`、`TableColumnTotalsInput.totalsRowFunction` | `'none'`、`'sum'`、`'min'`、`'max'`、`'average'`、`'count'`、`'countNums'`、`'stdDev'`、`'var'`、`'custom'` | `None` 0、`Sum` 1、`Min` 2、`Max` 3、`Average` 4、`Count` 5、`CountNumbers` 6、`StdDev` 7、`Var` 8、`Custom` 9 |
| `TableStyleElementType` | `TableStyleElement.type` | OOXML のテキスト（`'wholeTable'`、`'headerRow'` など） | `WholeTable` 0、`HeaderRow` 1、`TotalRow` 2 と、OOXML スキーマの順に続く |
| `ChartTickLabelPosition` | `ChartAxis.tickLabelPosition` | `'nextTo'`、`'high'`、`'low'`、`'none'` | `NextTo` 0、`High` 1、`Low` 2、`None` 3（未設定は引き続き `null`） |
| `ChartDomain` | `ChartData.domain` | `'category'`、`'xy'` | `Category` 0、`Xy` 1 |
| `WidthPlatform` | `WidthModel.platform` | `'win'`、`'mac'` | `Win` 0、`Mac` 1 |
| `IconSetName` | `CfIcon.iconSet` | OOXML のテキスト（`'3Arrows'` など） | 既存の 0 から 16 の数値。カスタムのアイコンレベルだけが取る `ThreeStars`、`ThreeTriangles`、`FiveBoxes`、`NoIcons` が加わる |

そのほかの列挙型の変更は次のとおりです。

- `ChartAxis.position` は、`'b'`、`'t'`、`'l'`、`'r'` の代わりに `ChartAxisPosition` を取ります。`ChartLegendPosition` は `Bottom`、`Top`、`Left`、`Right` をこれと共有します。
- `PivotFilterType` は `PivotFilterKind` になりました。相対期間のメンバーは `DatePeriod` と `DynamicFilterType` の綴りに合わせています（`Tomorrow` から `LastMonth`、`NextQuarter` から `YearToDate`、`Q1` から `Q4`、`M1` から `M12`。Python は `TODAY`）。比較の種類（`DateEqual`、`DateBetween`、`DateOlderThan` など）だけが `Date` の接頭辞を残します。
- `ChartRole` に `Title` と `AxisTitle` が加わり、`unresolved.source` は文字列でなく `ChartRole` になりました。`ChartPlotType.Extended` は chartex のプロットを表し、`extendedLayout`（`ChartExtendedLayout | null`）と `isExtended` で読みます。
- `PageOrientation` は `Portrait` 0 と `Landscape` 1 です（以前の `Orientation` は `Default` 0、`Portrait` 1、`Landscape` 2 で、未設定の `orientation` は縦向きで印刷されます）。`SheetViewMode` は、`view` 属性の文字列 `''`、`pageBreakPreview`、`pageLayout` を置き換えます。`ExternalLinkKind`、`ChartBarDirection`、`CfDataBarDirection`、`CfDataBarAxisPosition`、`PhoneticType`、`PhoneticAlignment`、`PageOrder`（`Pagination.pageOrder`）、`FunctionAvailability`、`ChartPointState`、`PaperSize`（Letter 1、Legal 5、A3 8、A4 9、A5 11、B4 12、B5 13、A6 70。ほかのコードも往復できるよう、`paperSize` は数値のまま）が、数値や文字列だった値に型を与えます。ピボットの日付グループのマスクのフィールドは `PivotDatePeriodMask`（`PivotDatePeriod` のビットの OR。Python は `IntFlag`）です。
- 集合の外の列挙引数は `InvalidArgument` です。`-1`、整数でない値、`NaN` は `RangeError`、文字列は `TypeError` です（Python は、範囲外の数値が `InvalidArgumentError`、ほかは `TypeError`）。
- スタイルの表が 10 個増えました（`BorderStyle`、`FillPattern`、`FontFamily`、`FontScheme`、`FontVerticalAlign`、`GradientType`、`HorizontalAlign`、`ReadingOrder`、`UnderlineStyle`、`VerticalAlign`。Python は同名の `IntEnum`）。値は変わらないので、数値を渡している呼び出しはそのまま動きます。

### 結果のフィールド

ないものは、番兵の値でなく `null`（Python は `None`）で読めます。`field === -1` のような比較は、黙って偽になります。

| 以前 | 現在 |
| --- | --- |
| `-1` | `null`。`PivotField.axis`、`cacheFieldIndex`、`groupBaseIndex`、`PivotItem.cacheIndex`、`PivotDataField.showAsBaseField`、`showAsBaseItem`、`PivotCacheOptions.missingItemsLimit`、`DefinedName.scope`、`ValidationOutcome.ruleId` |
| `''` | `null`。`DefinedName.comment`、`Hyperlink.location`・`display`・`tooltip`、`PivotCell.numberFormat`、`PivotDataField.numberFormat`、`PivotField.customName` と `numberFormat`、`PivotOptions` のキャプションと代替テキスト、`PivotWorksheetSource.name`、`SheetProtection` と `WorkbookProtection` のパスワード・アルゴリズム・ハッシュ・ソルトのフィールド、`Slicer.style`、`TableStyleDefaults.tableStyleName` と `pivotStyleName` |
| `has...` フラグの隣にあった数値や真偽値 | null を許すフィールドになり、フラグはなくなった。`AutoFilterColumn.filterValue`・`dynamicValue`・`dynamicMaxValue`・`iconIndex`、`AutoFilterSortCondition.dxfIndex` と `iconIndex`、`CellXf` の配置・折り返し・ロック・非表示のフィールド、`ColumnLayout.widthChars`、`RowLayout.heightPt`、`SheetFormatDefaults.defaultColumnWidthChars` と `defaultRowHeightPt`、`PageSetup.orientation`、`ChartInput.legend`。`Table.hasStyleInfo` は削除 |
| `PivotOptions.showEmptyCol`、`DataTable.colInput`、`Pagination.horizontalBreaks` | `showEmptyColumn`、`columnInput`、レコードとしての `rowBreaks` と `columnBreaks`。オートフィルターの上位 10 のペアは `topValue` と `filterValue` で区別する |
| 入力規則の `showDropDown` | `showInCellDropdown`（Python は `show_in_cell_dropdown`、C は `fm_tristate_t show_in_cell_dropdown`）。ファイルの `showDropDown` とは逆の意味。`visible` は、読み取りのレコードとそのパッチで共通の名前 |
| グラフの `style` | 1 から 48 の 1 つの尺度。`c14:style` だけを持つファイルは、100 + n を n として読む |

### A1 アドレスとブロックアクセス

| 以前 | 現在 |
| --- | --- |
| `Sheet.get`、`Sheet.set`、`row, col` だけのセル引数、Python の `row=` と `col=` キーワード | セルの引数を取るメソッドはすべて `(row, col)` か A1 文字列を取り（`ws.setValue('A1', 42)`、Python は `ws.set_value("A1", 42)`）、矩形の引数を取るメソッドはすべて `CellRect` のほかに `'A1:B2'` も取る。シート名つきの文字列、セル 1 つの所に範囲、アドレスでないテキストは `InvalidArgument`。`Sheet.get` と `Sheet.set` は削除され、Python の `ws["A1"]` と `ws[row, col]` がネイティブ値を読み書きする。座標は位置引数のみ |
| 先頭と末尾のインデックスを取る `setColumnWidth`、`insertRows`、`deleteRows` など | `"B:D"` や `"2:5"` のようなスパン文字列も受け付ける |
| `PivotCache.addFieldSharedItem` と `setRecordValue` の型ごとのライター | それぞれ 1 つのライターになり、`value` の型で振り分ける |

### 名前が同じままの動作変更

| 以前 | 現在 |
| --- | --- |
| `=` なしで読み返していた数式テキスト | Excel が `=` を表示する所では先頭に `=` が付く。`getFormulaR1C1`、`PivotCacheField.formula`、テーブルの集計行の数式、計算アイテムの数式、条件付き書式と入力規則の `formula1` と `formula2`、カラースケール・データバー・アイコンセットの数式しきい値、配列数式のテキスト、`getLambdaText`。C の読み取りにも付く。範囲（グラフのタイトルと系列、印刷範囲）は付かないまま。入力は `=` の有無どちらでも受け付ける |
| スパークライングループは、未設定の `displayEmptyCellsAs` を gap として読んでいた | スキーマの既定である 0 として読み、0 は書き出さない。属性のないファイルは、Excel と同じく空白を 0 として描く |
| 存在しないグラフ、描画オブジェクト、ピボットキャッシュの ID は `InvalidArgument` だった | ID を取るすべての関数で `NotFound`。`removeDrawing`、`Chart.getData`、`Chart.getPreview` も含む |
| セルの setter や、フリガナ、ラムダテキスト、スピル、ハイパーリンク、コメント、データテーブル、スタイル、トレースのゲッター、`validateValue`、`Pivot.showDetails` は、グリッド外のセル、行、列のインデックスを受け付けていた | 取るすべての関数で `InvalidArgument`。グリッド外の改ページの削除は `NotFound` だった |
| 読み取り用のレコード型を取っていた `setAutoFilter`。上位 10 の列で `top` を省略すると下位の項目として読んでいた | `setAutoFilter` は `AutoFilterInput` を取る（必須は `range`、各列の `columnOffset`、各並べ替え条件の `range`）。`getAutoFilter` が返すレコードも引き続き受け付ける。`top` を省略すると `true` として読む |
| 使用済みの ID を持つ条件付き書式ルールは拒否されていた | 新しい ID が付く。`addCfRule` は `id` として波括弧つきの GUID を取り、GUID でないテキストは `InvalidArgument`。省略、空、使用済みの ID は、エンジンが生成した大文字の ID に置き換えられる |
| ASCII の大文字小文字だけ、あるいは完全一致で比較していた名前 | 名前つきのコレクションはすべて、シート名と同じく Unicode の単純なケースフォールディングで比較する。定義名、テーブル、テーブルスタイル、セルスタイル、保護された範囲、ピボット、スライサー、ユーザー、GUID の ID（大文字小文字どちらでも受け付け、大文字で保存）。`Budget` と `BUDGET` は衝突し、`=ä` は名前 `Ä` を解決する。構造化参照とテーブルの列名も同じ規則で比較する |
| 名前なしの `addSheet()`（Python は `add_sheet()`、C は `NULL`） | プロファイルの最初のシート名から末尾の `1` を除き、2 から始まる最小の空き番号を、大文字小文字を無視して付ける。`Sheet2`、`Tabelle2`、`Feuil2` |
| `id` や `created` のないスレッド形式のコメント | 生成された GUID と、固定した時計（なければ現在時刻）が付く。どちらもファイルに書き出され、`addThreadedComment` は ID を返す |
| 描画のアンカーと塗り | アンカーはキー単位でマージされる。追加で省略した種類は、その操作の既定になる。固有の塗りや線を持たない図形は `fill` と `line` が `null` で読め、パッチで `null` を渡すと外れる。直線コネクタは幅や高さが 0 でもよい。`Slicer.update` と `Shape.update` は共通のキー（`description`、`hidden`、`anchor`、図形では `name` も）を受け付け、先に適用する。スライサーのフォールバック図形は、フレームの ID と名前を持つ |
| 位置で指定していた入力規則やスパークライングループ | 構造の編集をまたいで有効な ID で指定する。ID は不透明な文字列で、ワークブックの読み込みやシートのコピーで割り当て直される。数値は引き続き位置を意味し（末尾を超えると `IndexOutOfRange`）、未知の ID は `NotFound`。`updateValidation` と `updateCfRule` は、読み取りが返したレコードを受け付ける。ルールの種類の変更は `InvalidArgument` |
| `convertColumnCharsToPt`、`convertColumnPtToChars`、`getColumnWidthPt` で、他の引数の前にあった `mode` | `mode` は最後の引数。以前の順序は `RangeError` を投げる。ただし先頭の位置にある 0 か 1 の `mode` は誤読されることがある |
| Python のピボットオプションは、未設定の文字列を `""` で読んでいた | `None` |
| `""` でだけテキストフィールドを消していた `updateHeaderFooter` | `null` でも消える |
| 未知のキーをすべて無視するパッチメソッドがあり、`Pivot.updateField` は `axis` を拒否していた | パッチメソッドはすべて、ゲッターが返すレコードを、設定できないフィールドを無視して受け付け、それ以外のキーは `TypeError` を投げる。入力レコードを取る setter（`setComment`、`addFont`、`setSelection`、`addChart` など）も同じ |
| CLI の `dump --view metadata` は、定義名の数式を `=` なしで出力していた | 先頭に `=` を付ける |
| `.xlsb` から読み込んだ描画（1 つの描画レコードにリンクされた画像とグラフ）は読み取り専用で、`IoDrawingUnparseable` で失敗していた | `.xlsx` から読み込んだものと同じく編集できる。`addPicture`、`addChart`、グラフの setter が成功し、`copySheet` がコピーし、行や列の挿入がアンカーを動かす。リーダーが解釈できない描画は読み取り専用のまま |
| テーブルの作成、サイズ変更、名前変更は、Excel が開けないブックを書き出していた | Excel が拒否するものは `InvalidArgument`。Excel の名前の構文に合わない表示名（`T1`、`R2D2`、`TRUE`、先頭の数字、空白）、どのスコープの定義名とも重なる名前、ほかのテーブルと重なる範囲。作成では、ピボットテーブル、データテーブル、複数セルの配列数式と重なる範囲、結合セルを横切る範囲も拒否し、範囲が覆う結合は解除する。サイズ変更では、同じ重なり、新しい範囲内の結合セル、先頭行の移動、ヘッダー行の下にデータ行がなくなる範囲を拒否する。この構文に合わない新しい定義名や、テーブルが使っている名前も拒否する |
| スピル範囲がテーブルに触れる動的配列の結果 | Excel と同じく `#SPILL!`（アンカーのセルを含む）。テーブルの追加、サイズ変更、削除、テーブルを動かす行や列の編集は、妨げられた、または解放されたスピルを再計算する |
| キーなしの `Chart.updatePoint` はデータ点の書式を消していた | 空のパッチはすべてのパッチメソッドで何も変えない。`Pivot.updateField`、`updateFieldItem`、`updateStyleOptions` も同じ（C の全 `KEEP` のパッチは何もしない）。上書きが塗り、線、マーカーのどれも持たなくなったデータ点は、上書きを失う |
| `PivotField.showDetail` | 全項目とフィールドの既定マーカーが展開されているときだけ `true`（項目のないフィールドは `true`）。書き込むと全項目を展開または折りたたむ。`PivotDataField.aggregation` は入力で省略でき、既定は `PivotAggregation.Sum` |
| リストを省略した `Chart.setFilter`、`legend` なしの `addChart`、リテラルの系列ソース | 省略したリストは何も隠さない。`legend` の省略は Excel がグラフを挿入するときと同じく下に置き、`null` は凡例なし。リテラルの系列ソースは書き出され（以前は拒否）、リテラルの系列名は `<c:tx><c:v>` として書き出される |
| 保存されたテキストが解析できないスパークラインの `source` と `dateAxisRange` | `null` で読み、保存されたテキストは書き出しで保たれる |
| 地域化された項目がない `getFunctionMetadata` | `localizedName` はすべての関数にあり、地域化された名前がなければ関数自身の `name` |
| C: `fm_sheet_add_pivot` の未知の `cacheId` によるピボット検索や、更新関数の範囲外のピボット、フィールド、項目のインデックスは `FM_STATUS_INVALID_ARGUMENT` だった | キャッシュ ID は `FM_STATUS_NOT_FOUND`、`fm_sheet_update_pivot_field`、`fm_sheet_update_pivot_field_item`、`fm_sheet_update_pivot_style_options` のインデックスは `FM_STATUS_INDEX_OUT_OF_RANGE`（13） |
| General のセルに書き込んだ JavaScript の `Date` | ローカルの 0 時なら組み込みの短い日付（ID 14。ja-JP では `yyyy/m/d`）、それ以外は日付と時刻（ID 22）。Python の `date` は 14、`datetime` は 22、`time` は `h:mm:ss`（21） |
| 地域化された形のない名前での `localizeFunctionName` | `NotFound`。未知のプロファイル ID は `InvalidArgument` のまま。ブックの外の `localSheetId` は `SheetIndexOutOfRange`。解析できない参照テキストは `ParserInvalidReference`。0 以下のフォントサイズは、すべてのバインディングで `InvalidArgument` |

### キーワード専用の引数（Python）

次の引数は、位置引数では渡せなくなりました。

| メソッド | キーワード専用の引数 |
| --- | --- |
| `HyperlinkInput`（`Sheet.set_hyperlink` に渡す） | `target`、`location`、`display`、`tooltip` |
| `Sheet.add_picture` | `name`、`description`、`anchor` |
| `Sheet.add_shape`、`Shape.update` | `anchor`、`preset_geometry` とほかの図形フィールド |
| `Sheet.add_slicer`、`Slicer.update` | `anchor`、`row_height_pt` とほかのスライサーのフィールド |
| `Chart.update_legend` | `position`、`overlay`、`hidden_entries` |
| `Pivot.update_grand_totals` | `rows`、`columns` |
| `Pivot.add_field_item` | `cache_index`、`visible` |
| `Sheet.update_threaded_comment` | `text`、`mentions`、`done` |
| `TableInput`（`Sheet.add_table` に渡す） | `range`、`name`、`columns`、`style_name`、`header_row`、`totals_row` とスタイルのトグル。`range` は `SheetRect`、`columns` は列名 |
| `Table.update` | `range`、`name`、`header_row`、`totals_row` |
| `Table.update_style_options` | `style_name` とスタイルのトグル |
| `Workbook.update_table_style_defaults` | `table_style_name`、`pivot_style_name` |
| `Workbook.update_iterative` | `enabled`、`max_iterations`、`max_change` |
| `Workbook.get_theme_script_font` | `scheme`、`script` |

`Sheet.set_selection` は `SheetSelection` を取り、`get_border` は `Border` dataclass を返し、`add_border` はそれを取ります。`PrintTitles` は名前を保ちますが、`rows` と `columns` を、`has_rows`、`first_row`、`last_row`、`has_cols` などの代わりに `Span | None` で持ちます。`UNCHANGED` は `formulon` パッケージの公開名で、`__all__` は公開名だけを並べます。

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
| `fg_argb`、`bg_argb`、`color_argb`、`CfColor`、`fill_rgb`、`line_rgb` | `fg`、`bg`、`color` は `Color` か `"#RRGGBB"` の文字列。図形の色は `fill` と `line` が持つ |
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
| タプルで返していた結果（`PivotGrandTotals`、`SheetPrintTitles`、`SheetSelection`、`TableStyleDefaults`、`IterativeSettings`、`StyleBatchIndices`、および `get_display_text`、`format_value`、`evaluate_auto_filter`、`evaluate_table_auto_filter`、`get_cells_in_range`、`get_invalid_cells` が返していたタプル） | 凍結された dataclass。`Cell`、`Table`、`DefinedName` も同様。`get_display_text` と `format_value` は `DisplayText`、`evaluate_auto_filter` と `evaluate_table_auto_filter` は `AutoFilterEval`、`get_cells_in_range` と `get_invalid_cells` は `CellsInRange` を返す。`get_comment_visible` は `Optional[bool]` を返す。`formulon/__init__.pyi` は削除され、パッケージはインラインの型注釈と `py.typed` を持つ |
| 末尾を超えるインデックス、存在しないキー、不正な引数、閉じたワークブックに対する `FormulonError` | `IndexOutOfRangeError`（`IndexError` でもある）、`NotFoundError`（`KeyError` でもある）、`InvalidArgumentError` と `AlreadyExistsError`（どちらも `ValueError` でもある）、`WorkbookClosedError`。`FormulonError` を捕捉するコードはそのまま動く。比較にはメッセージでなくクラスを使う |
| `Workbook.is_valid`、`Workbook.save_as(...)`、Excel エラー値に対する `formulon.to_native(value)` | `Workbook.closed`、`Workbook.save(format=...)`。`to_native` は Excel エラー値に対して `ExcelError` を返す |
| `Workbook.add_batch`、`rename_table`、`set_table_style_info`、`has_cell_phonetic_properties`、`save_with_diagnostics` | 削除（最後のものは `PhoneticProperties.present` が代わり）。`save_with_diagnostics(dest)`。明示した `save` の `format` が `.xlsx` や `.xlsb` の拡張子と食い違うと `InvalidArgumentError` |
| 宣言と異なっていた引数名（`set_pinned_now(t)` など） | `set_pinned_now(time)`、`get_person(id)` と `remove_person(id)`、`add_dxf(input)`、`set_dxf(dxf_index, input)`、`set_auto_filter(filter)`、`set_cell_phonetic(row, col, phonetic)`、`get_threaded_comment(id)`、`update_threaded_comment(id, ...)`、`remove_threaded_comment(id)`、`set_row_break(row, input)`、`set_column_break(col, input)`、`add_picture(bytes, input=None)`、`restore_drawing(bytes, ...)`、`add_shape(spec)`、`add_slicer(table, column, spec)`、`add_sparkline_group(spec)`、`add_protected_range(input)`、`Chart.set_point(plot, series_id, point_index, point)`、`Chart.add_series(plot, input)`。`PivotCache` の計算アイテムのメソッドは `calculated_item_index` を取る。壊れるのは、その引数をキーワードで渡している呼び出しだけ |
| `Slicer.update(name=...)`、`Sheet.update_cell_format(range, source=...)` | `Slicer.update` に `name` はない。スライサーの名前はキャッシュで決まるため。書式のコピーは `ws.update_cell_format("B1", **vars(ws.get_cell_format("A1")))` |
| `Sheet.set_row_break(row, ...)`、`Sheet.set_column_break(col, ...)` | `PageBreakInput`（`first`、`last`、`manual`）か、読み取った改ページを取る |
| `Chart.get_preview(ChartPreviewOverridesInput(...))` | キーワード専用の引数を取る `Chart.get_preview(...)`。`ChartPreviewOverridesInput` は削除 |

### C とコマンドライン {#c-and-the-command-line}

| 変更前 | 現在 |
| --- | --- |
| 入出力のレコードにサイズのフィールドがなかった | すべてのレコードが `uint32_t struct_size` で始まる。C では `FM_STRUCT_INIT(T)`、C++ では `fm_struct_init<T>()` で設定する |
| `fm_cf_color_t`、グラフと図形のレコードの `*_argb` フィールド | `fm_color_t`。図形の塗りと線は `fm_shape_spec_t` の `fill` と `line` レコード |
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
| `const char*` だった `fm_chart_spec_t.title` | `int32_t has_title` と `fm_chart_title_t title`。`fm_sheet_set_chart_title` が取る形と同じで、`has_title == 0` は Excel の自動タイトル、種類が `NONE` のタイトルはタイトルなし。空文字列のグラフタイトルはどのバインディングでも `InvalidArgument`。再コンパイルが必要 |
| `fm_defined_name_input_t` と、それを受け取っていた `fm_workbook_set_defined_name` | 削除。`fm_workbook_set_defined_name(wb, const fm_defined_name_t*)`。`fm_workbook_get_defined_name(wb, name, local_sheet_id, out_present, out)` は名前の有無を報告する |
| 個別のスカラー引数を取る `fm_sheet_add_table` と `fm_sheet_add_pivot`、オプション引数を取る `fm_workbook_parse_reference` | それぞれ 1 つの構造体。`fm_table_spec_t`、`fm_pivot_spec_t`、`fm_parse_reference_spec_t`。テーブルはスタイルのトグルを含めて 1 回の呼び出しで追加される |
| `fm_pagination_is_row_break_manual` と `fm_pagination_is_column_break_manual` | 削除。`fm_pagination_get_row_break_at(p, i, fm_row_break_t*)` と `fm_pagination_get_column_break_at(p, i, fm_column_break_t*)` が、`manual` を持つレコードを埋める |
| `fm_sheet_set_pivot_field_sort` を含む、フィールドとアイテムごとの 12 個のピボット設定関数 | 削除。`fm_pivot_field_patch_t`（`sort_order`、`sort_by_field`、`show_detail` など。それぞれに保持・消去・設定を表す `_op` がある）を取る `fm_sheet_update_pivot_field` と、`fm_pivot_item_patch_t` を取る `fm_sheet_update_pivot_field_item`。`fm_pivot_style_options_patch_t` も同じ形で、`fm_pivot_field_info_t` には `show_detail` が加わる |
| 個別の引数で渡していたピボットの日付グループ化 | `fm_sheet_set_pivot_field_date_group` は `fm_pivot_date_group_spec_t` を取る |
| `custom_count`、`operator1`、`value1`、`operator2`、`value2` を持つ `fm_filter_column_t` | `fm_filter_condition_t`（`operator`、`value`）のリスト。ユーザー設定の列では 1 つか 2 つ |
| `fm_chart_insert_kind_t`、および `fm_sheet_set_chart_type` と `fm_chart_insert_t` の kind 引数 | 削除。`fm_chart_spec_t.type` と `.bar_direction`、`fm_sheet_set_chart_type(wb, sheet, object_id, plot, type, bar_direction, grouping)`。`bar_direction` が 0 なら縦棒で、どの種類にも受け付けられる。棒以外の種類に `BAR` を指定すると `FM_STATUS_INVALID_ARGUMENT` |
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
| `FM_ANCHOR_KIND_*`、`FM_ANCHOR_EDIT_AS_*` | `_DEFAULT` が 0、ほかのメンバーは 1 から 3 |
| レコードのフィールドで「なし」を表す `-1` や `0xFFFFFFFF`（ピボットの `axis`、`cache_field_index`、`group_base_index`、`cache_index`、`show_as_base_field`、`show_as_base_item`、`fm_function_metadata_info_t.max_arity`、`fm_filter_column_t.dxf_index`、`fm_pivot_cache_options_t.missing_items_limit`） | `uint32_t` のフィールドに `has_<field>`。列挙型の 2 つのフィールドは `FM_PIVOT_AXIS_ABSENT` と `FM_CHART_EXTENDED_LAYOUT_ABSENT`。条件付き書式の色フラグ（`has_bar_border` と `has_data_bar_*` の色フラグ）は削除され、色がないことは `FM_COLOR_KIND_NONE` で表す |
| `<field>_engaged` フィールド（`fm_page_setup_t`、`fm_page_margins_t`、`fm_print_options_t`、`fm_cf_rule_t` など） | `has_<field>` |
| 定義名のワークブックスコープを表す `-1`、除外するデータフィールドなしを表す `SIZE_MAX`、表示形式の基準 `Previous` と `Next` の数値 | `FM_DEFINED_NAME_SCOPE_WORKBOOK`、`FM_PIVOT_DATA_FIELD_NONE`、`FM_PIVOT_SHOW_AS_BASE_PREVIOUS`、`FM_PIVOT_SHOW_AS_BASE_NEXT` |
| グラフタイトルの空の `text` や `formula` は `""` で読めた | タイトルの種類が使わないフィールドは `NULL` |
| `FM_STATUS_SHEET_INDEX_OUT_OF_RANGE`（5050）、`FM_STATUS_INVALID_SHEET_NAME`（5051）、`FM_STATUS_SHEET_COUNT_LIMIT_EXCEEDED`（5053）、`FM_STATUS_INDEX_OUT_OF_RANGE`（5054）。`FM_STATUS_FN_OVERFLOW`、`FM_STATUS_SEC_RESOURCE_LIMIT` | （10）、（11）、（12）、（13）。`FM_STATUS_FUNCTION_OVERFLOW` と `FM_STATUS_SECURITY_RESOURCE_LIMIT`。5050〜5054 は廃止され、再利用されない |
| `FM_STATUS_THREADED_COMMENT_INVALID`（9006） | 廃止され、番号は再割り当てされない。対象だった場合は `FM_STATUS_INVALID_ARGUMENT` を返す |
| レコード内の `int32_t`、`uint32_t`、`size_t` | 列挙フィールドは `int32_t`、系列の `c:idx` と xf インデックスは `uint32_t`、位置インデックスは `size_t`。`fm_drawing_placement_spec_t` は `struct_size` で始まる |
| `sheet_index` を取らずにシートに作用していた関数、件数を直接返していた件数ゲッター、`const` でないゲッターのハンドル、ワークブックレベルの paginate 関数 | シートを扱う関数はすべて `size_t sheet_index` を取る。件数ゲッターは `fm_status_t` を返し、件数は `size_t* out_count` に書く。ゲッターは `const` のハンドルを取り、列挙のパラメーターとフィールドは `int32_t` で ABI を渡る。`fm_sheet_paginate` がワークブックレベルの paginate 関数に代わる。NULL のハンドルは `FM_STATUS_BINDING_NULL_POINTER` |
| 範囲外のシートインデックスは `FM_STATUS_INVALID_ARGUMENT` を返していた | `FM_STATUS_SHEET_INDEX_OUT_OF_RANGE`（10）。シートを取る関数は、ハンドル、NULL のポインター、シートインデックス、残りの引数の順に検査する。シート以外のコレクションの末尾を超えるインデックス（テーブルの末尾を超える `dxf_index` や `style_xf_index` を含む）は `FM_STATUS_INDEX_OUT_OF_RANGE`、存在しない自然キーでのレコード削除は `FM_STATUS_NOT_FOUND`、成功した呼び出しは `fm_get_last_error_message` を空にする。メッセージには C の関数名が入らなくなり、表示用で比較には使わない |
| 値が必須のレコード内の NULL のポインターや文字列（オートフィルターの配列、スレッドコメントのテキストとメンション、入力規則、スパークラインの項目、照合のフィールド）は `FM_STATUS_BINDING_NULL_POINTER` を返していた | `FM_STATUS_INVALID_ARGUMENT`。`FM_STATUS_BINDING_NULL_POINTER` になるのは、トップレベルのポインター引数（ハンドル、レコードのポインター、出力パラメーター）が NULL のときだけ。引数エラーのメッセージは関数名なしで、C のパラメーターやフィールドから始まる（`max_iterations must be in 1..32767`） |
| 1 から 32767 の外の `max_iterations` は丸められていた | 設定するとき `fm_iterative_settings_patch_t.max_iterations` は 1 から 32767。0 や、それより大きい値は `FM_STATUS_INVALID_ARGUMENT` で、32767 として保存されることはない（`updateIterative`、`update_iterative`） |
| `fm_sheet_view_info_t` と `fm_sheet_view_patch_t` の `split_x` と `split_y` | `split_x_twips` と `split_y_twips`（パッチでは `_op` の組も）。サイズとレイアウトは変わらない |
| 保存関数 save-as（`format`、`&bytes`、`&len`） | `fm_workbook_save(wb, FM_WORKBOOK_FORMAT_XLSX, &bytes, &len)`。`fm_workbook_save` は、削除された関数が取っていた `int32_t format` を取る |
| スカラーを返すシートレベルの数式評価関数 | 削除。`fm_sheet_evaluate_formula_array` を使い、結果の左上のセルを取る。バインディングの `evaluateFormula` もそうしている |
| レコードを値渡ししていた、レコードを取る add と set の関数（`fm_sheet_set_hyperlink`、`fm_sheet_add_merge`、`fm_sheet_add_validation`、`fm_sheet_add_cf_rule`、`fm_workbook_add_font`、`fm_workbook_add_cell_xf` など） | `const T*`。NULL のレコードは `FM_STATUS_BINDING_NULL_POINTER` |
| 1 行を対象にしていた `fm_sheet_set_row_height`、`fm_sheet_set_row_auto_height`、`fm_sheet_set_row_hidden`、`fm_sheet_set_row_outline`、`fm_sheet_set_row_collapsed`、`fm_sheet_reset_row_height` | 列の関数と同じ、両端を含む `(sheet_index, first, last, ...)` のスパン。`last < first` は `FM_STATUS_INVALID_ARGUMENT` |
| 結合、印刷範囲、条件付き書式、ビューポートごとの範囲レコード。条件付き書式、入力規則、保護された範囲、印刷範囲の A1 テキスト | 両端を含む 0 始まりの角を持つ 1 つの `fm_cell_rect_t`。逆順やグリッド外の角は、正規化されずに拒否される。それらの範囲は `fm_cell_rect_t` の配列を取り、テーブル、グラフ、参照のレコードは `range` か `SheetRect` を持つ |
| `NOT_FOUND` で答えていた自然キー（定義名、テーブルスタイル、セルスタイル、ハイパーリンク、ユーザー、スレッドコメント、図形、スライサー、描画オブジェクト、パススルーパーツ、テーマのスクリプトフォント）の検索。割り当てたインデックスを返さなかった追加 | キーがなければ `out_present = 0`（JavaScript では `null`、Python では `None`）。インデックスを割り当てる追加（`fm_workbook_add_sheet`、`fm_sheet_add_validation`、`fm_workbook_add_cell_style_xf` など）は、末尾に `size_t* out_index` を取る |
| ワークブックのセル単位の配列結果ゲッター。位置で指定していたスライサー | 所有される `fm_value_array_t`。`fm_sheet_add_slicer` が返したオブジェクト ID で指定するスライサー |
| `fm_workbook_get_sheet_index` とバージョン番号 | `fm_workbook_get_sheet_index` は名前でシートを探す。`fm_get_version_number` はバージョンを 1 つの数値で返し、`FM_CHECK_VERSION()` はヘッダーのバージョンとライブラリのバージョンを比べる |
| ピボットの日付グルーピングのレコード、`fm_pivot_field_info_t` の `date_*` メンバー、粒度と年の引数を取る `fm_sheet_set_pivot_field_date_group` | `FM_PIVOT_PERIOD_*` のビットのマスク、暦、日数の間隔、開始と終了のシリアル値（自動は NaN）を持つ `fm_pivot_date_group_spec_t`。`fm_pivot_field_info_t` は `date_periods`、`date_calendar`、`group_base_index`、`insert_blank_row`、`fill_down_labels` を報告する。以前の「年と月」のグルーピングは Excel の月の期間と同じではないので、代わりはない。`fm_pivot_item_info_t` は末尾に `caption` と `show_detail` が加わる |
| 下限だけを持つ `fm_pivot_filter_t`。種類の少ない `fm_pivot_filter_kind_t` | 末尾に `value_high_text` が加わる。ラベルの Between と Not Between の上限。種類は OOXML のピボットフィルターの全種類（ラベル、値、上位・下位の件数、割合、合計、日付の比較、相対期間、四半期、月）をカバーし、既存の数値は変わらない。`fm_pivot_field_info_t` には `show_all` が加わる |
| `blanks_as` と `plot_vis_only` を別々の引数で取るグラフ表示の setter | `fm_sheet_update_chart_display` は `fm_chart_display_patch_t`（フィールドごとに keep、clear、set）を取る。呼び出しは、以前の値が `ABSENT` だったフィールドを clear にし、ほかを set にして移す。`ABSENT` を set の値にすると `FM_STATUS_INVALID_ARGUMENT`。`fm_chart_info_t` に `na_as_blank`、`fm_chart_preview_overrides_spec_t` に `na_as_blank_op` と `na_as_blank`、`fm_spill_info_t` に `blocked` が、それぞれ末尾に加わる |
| 型名を持たない列挙定数、`plot_vis_only`、レイアウトのハンドルとしての `fm_pivot_report_layout_t`、概念に対する `col`、別の名前の byte count、別の呼び出しで追加していた画像 | 列挙定数はすべて型名で始まる（`FM_PIVOT_FILTER_KIND_*`、`FM_PIVOT_FILTER_OPERAND_KIND_*`、`FM_SLICER_CROSS_FILTER_*`）。`plot_visible_only`。ピボットのレイアウトのハンドルは `fm_pivot_report_t` と `fm_pivot_report_*` 関数。`col` は座標だけに使い、概念にはすべて `column`。byte count は `out_byte_count`。画像は `fm_drawing_placement_spec_t` を取る `fm_sheet_add_picture` で追加する |
| 入力レコードの省略可能な真偽値は `int32_t` | `_spec_t` の入力では `fm_tristate_t`。`FM_TRISTATE_DEFAULT`（0）は Excel の既定、`FM_TRISTATE_FALSE` は 1、`FM_TRISTATE_TRUE` は 2。読み取りのレコードと `_patch_t` の真偽値は `int32_t` の 0 か 1 のまま。入力規則の真偽値とシート保護の 2 つの選択フラグがこれを使う |
| 機能ごとの列挙の typedef と、閉じた集合を表す文字列、アイコンセットの typedef と `FM_ICON_SET_*` 定数 | `fm_comparison_operator_t`、`fm_date_period_t`、`fm_blanks_as_t`、`fm_phonetic_type_t`、`fm_phonetic_alignment_t`、`fm_page_order_t`、`fm_effective_style_source_t`、`fm_theme_source_t`、`fm_table_totals_row_function_t`、`fm_table_style_element_type_t`、`fm_chart_tick_label_position_t`（未設定は `FM_CHART_TICK_LABEL_POSITION_ABSENT`、-1）、`fm_width_platform_t`、`fm_icon_set_name_t`（`FM_ICON_SET_NAME_*`）。各フィールドは対応する typedef を持つ `int32_t`。CF のルール、演算子、期間、値オブジェクトのフィールド、入力規則の種類と演算子、アイコンセットにも型付きの列挙がある |
| ワークブックを通して扱っていたテーブルの関数 | C のテーブル関数はすべて `fm_sheet_*table*`。`fm_workbook_find_table` は、名前でワークブック全体を探す唯一の検索として残る。スタイルは `fm_table_style_options_t`、`fm_sheet_get_table_style_options`、`fm_sheet_update_table_style_options`、`fm_sheet_update_pivot_style_options` が持つ |
| テーマのスクリプトフォントの `major` 真偽値 | `int32_t scheme`（`FontScheme`）。`FontScheme.None` とそれ以外の値は `FM_STATUS_INVALID_ARGUMENT` |
| 寿命が示されていなかった、ポインターを返す関数 | ポインターを返す関数はすべて、有効な期間を示す。静的（プロセスの間）、一時的（同じスレッドまたは同じハンドルでの次の `fm_*` 呼び出しまで）、所有（指定された destroy 関数まで）。一時的なポインターを呼び出しをまたいで保持するコードは、以前から誤りだった |

### コマンドライン

| 以前 | 現在 |
| --- | --- |
| プレーン出力のエスケープする文字が異なり、`paginate` は印刷範囲を別の表記で出力していた | プレーン出力がエスケープするのは改行、復帰、タブ、バックスラッシュだけで、値はそのまま貼り戻せる。`paginate` は印刷範囲を A1 表記で出力する |
| 数式なしの `eval`。ファイルを開けない失敗は `1` を報告していた | 数式なしの `eval` は終了ステータス 64。終了ステータスは、`0` が成功、`1` がエンジンによる要求の拒否（空または破損したワークブックを含む）、`64` が使い方の誤り、`66` が存在しない・読めない・ディレクトリの入力ファイル、`73` が作成できない出力ファイル、`74` がストリームの読み書きの I/O エラー（stdout の閉じたパイプを含む） |
| `eval --json` は、1 セルなら値のオブジェクトだけ、それ以外は配列の配列だけを出力していた | どの結果にも `{"format":1,"rows":[[{"kind":...,"value":...}]]}`（1 セルも含む）。stdout に書く `--json` の出力（`eval`、`dump`、`paginate`、`profiles`）はすべて `"format": 1` を持つオブジェクト。`profiles --json` はプロファイル ID を JSON で一覧する（usage の表示には含まれなくなった） |
| テキストだけだった `dump`。再計算の規則がなかった `--view` | `dump --json` は選んだビューを出力する。式または空でないセルをすべて含む `{"format":1,"sheets":[{"name":...,"cells":[{"ref","kind","value","formula"?}]}]}` で、`"format"` はスキーマのバージョン。`--view formulas` はキャッシュされた値を報告し、`--view values` は先に再計算する。`--json` は `--view sheets` と `--view metadata` とも組み合わせられる |
| `dump --view metadata` のセクションと JSON キー `defined_names`、`passthrough_parts` | `definedNames`、`tables`、`passthroughParts` |
| `paginate` のキー `sheet=`、`pages=<count>`、`print_area`、`horizontal_breaks`、`vertical_breaks`。`--sheet` はインデックスを出力していた | `name`、`pageCount`、`printArea`、`rowBreaks`、`columnBreaks`、`pages`。プレーン出力では 1 行に 1 つ、`--json` では同じキー: `{"format":1,"sheets":[{"name":...,"pageCount":N,"printArea":[...],"rowBreaks":[...],"columnBreaks":[...],"pages":[{"range":...}]}]}`。`--sheet` を指定した実行はシート名を出力する |
| `-` という名前のファイルと、オプションのあとの位置引数 | 入力 `-` は標準入力からワークブックを読み、`-o -` は結果を標準出力に書く。どちらも端末ではステータス 64 で拒否される。実際に `-` という名前のファイルは `./-` と書く。オプションは `--opt value` と `--opt=value` を取り、`--opt=` は空の値、値を取らないフラグに `=value` を付けるとステータス 64 で拒否され、`--` 以降はすべて位置引数 |

## 追加されたもの

- `Sheet.insertCells(range, shift)` と `deleteCells(range, shift)`（Python は `insert_cells`、`delete_cells`、C は `fm_sheet_insert_cells`、`fm_sheet_delete_cells`）は、`CellShift` で帯のセルを動かします。`Down` と `Right` は挿入、`Up` と `Left` は削除です。行全体や列全体の範囲は `insertRows` や `insertColumns` と同じに動きます。呼び出しに合わない方向や、テーブル、旧式の配列ブロック、データテーブル、ピボットテーブルに食い込む操作は `InvalidArgument` か `PreconditionFailed` になり、ワークブックは変わりません。
- `getValues(range)` は、空のセルを `Blank` とした密な配列を返し、`setValues(a1, values)` はそれを書き込みます。`hasDirtyCells()`（Python は `has_dirty_cells()`）は、最後の完全な `recalc` のあとに行われた編集を報告します。
- テーブル、ピボット、条件付き書式のルール、入力規則、保護された範囲は、位置かキーで指定できます（`removeTable('Sales')`、`removePivot('Pivot1')`）。
- `Pivot.getPageFieldOrder()` と `setPageFieldOrder(indices)`（Python は `get_page_field_order`、`set_page_field_order`、C は `fm_sheet_get_pivot_page_field_order`、`fm_sheet_set_pivot_page_field_order`）は、ページ軸の順序を読み書きします。Values レベルはここでは `InvalidArgument` です。
- `FormulonOptions.wasm` は、モジュールのバイト列か `WebAssembly.Module` を受け取ります。Worker など、`formulon.wasm` の場所を指定できない環境向けです。
- `convertCivilToSerial` と `convertSerialToCivil`（Python は `convert_civil_to_serial` と `convert_serial_to_civil`）は、暦の日付時刻と Excel のシリアル値を、どちらの日付システムでも相互変換します。
- すべての描画に、名前、説明、非表示フラグ、アンカーを変更する `update(patch)` が加わりました。`Picture`、`Chart`、`Shape` には `setZOrder` と `snapshot` が、`Slicer` には `setZOrder` があります。
- `wb.sheetCount`、`wb.hasSheet(ref)`、`formulon.listProfileIds()`、`wb.listThemeScriptFonts(scheme)`、`ws.getVisibility()` / `setVisibility()`、`ws.updateValidation()` / `updateCfRule()`、`pivot.getField()` / `getDataField()` / `getFilter()`、`cache.getRecordValue()`、`ooxml.setFill()` / `setBorder()` / `setCellXf()` / `setDxf()`、C の `fm_sheet_set_value` が加わりました。
- `getCellRectPt` と `getWidthModel` は、省略可能な `mode` を取ります。既定は `GeometryMode.Display` です。
- dispose し忘れた WASM の `Workbook` は、ネイティブパッケージと同じく、ガベージコレクションで解放されることがあります。[API の規約](/ja/guides/api-conventions#lifetime) を参照してください。
- JavaScript の `getTypedValue`、`getDate`、`getUsedRange`、`iterRows`、`getTabColor`、`setTabColor`、`enumName`、`ExcelError` クラスと、Python の対応するメンバー。`Workbook` はシートを反復でき、`getMemoryUsage` はネイティブ版と同じく WebAssembly パッケージにもあります。
- `eval -` は標準入力から数式を読み、`eval --in FILE` はワークブックに対して評価し、`dump --range A1:B2` はダンプを範囲で絞り、`--local` はローカライズされた数式テキストを受け付けます。
