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
| パッチの未知のキーは無視されていた | 未知のキーは、どの深さでも `TypeError` |
| 消去できないキーへの `null`（`Shape.update` は無視していた） | `TypeError`。`null` を受け付けるのは消去できるキーだけで、`fillKind` と `lineKind` では「変更なし」の意味 |
| `anchorKind`（または `fromRow`）なしでアンカーのキーを渡した `Shape.update` と `Slicer.update` は、何も適用しなかった | `TypeError` |
| `slicer.update({ name })` は `InvalidArgument` だった | `name` と、更新できないほかのキーは無視される。読み取ったレコードをそのまま渡し直せる |
| `ChartDataSource.kind` は文字列だった | `ChartSourceKind` の数値。`None` は 0、`Ref` は 1、`Literal` は 2 |
| `pivot.addFieldSharedItem(field, cacheIndex, false)` | `pivot.addFieldSharedItem(field, cacheIndex, { visible: false })` |
| `cache.setWorksheetSource({ present: true, ref, sheet })` と `{ present: false }` | `cache.setWorksheetSource({ ref, sheet })` と `cache.setWorksheetSource(null)` |
| `pivot.setAnchor(rect)` | 引数名が `range` になった。型は変わらない |

```js
import createFormulon from '@libraz/formulon'

const formulon = await createFormulon()
const wb = formulon.Workbook.createDefault()
try {
  const cache = wb.addPivotCache()
  cache.setWorksheetSource({ ref: 'A1:C10', sheet: 'Sheet1' })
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

### Python

| 変更前 | 現在 |
| --- | --- |
| `shape.update(...)` と `slicer.update(...)` は `None` を「変更なし」に使っていた | 引数の既定値は `formulon.UNCHANGED`。`None` は `Slicer.update(style=None)` では消去、`fill_kind` と `line_kind` では変更なし、それ以外では `TypeError` |
| 引き金になるキーなしでアンカーのキーを渡すと、何も適用されなかった | `TypeError` |
| `picture.set_anchor(row=2, col=0)`、`add_picture(..., row=0, col=0)`、`add_chart(..., row=14, col=0)` | `DrawingAnchor` を渡す。`picture.set_anchor(DrawingAnchor(row=2, col=0))`、`add_picture(data, anchor=DrawingAnchor(row=0, col=0))` |
| データクラスの `ThemeColorsInput`、`ThemeScriptFontInput`、`PhoneticPropertiesInput`、`ChartPreviewOverridesInput` | キーワード引数。`set_theme_colors(colors=...)`、`set_theme_script_font(scheme=..., script=..., typeface=...)`、`set_cell_phonetic_properties(row, col, font_id=..., type=..., alignment=...)`、`chart.get_preview(source=..., ...)` |
| `set_selection(SheetSelection(...))` | `set_selection(active_row=..., active_col=..., ranges=...)` |
| `cache.set_worksheet_source(PivotWorksheetSource(...))` | `cache.set_worksheet_source(ref=..., sheet=..., name=...)`。`set_worksheet_source(None)` で消去 |
| `set_field_date_group(field, periods, calendar, ...)` の位置引数 | `field_index` より後の引数はキーワード専用 |
| `update_sparkline_group(...)` と `update_protected_range(...)` | 既定値が `UNCHANGED` のキーワード専用の部分更新。`ranges=()` は `InvalidArgument`、`ranges=UNCHANGED` は保存済みの範囲を残す |
| 矩形の引数をキーワードで渡すときの名前がまちまちだった | `range`（`get_values(range)`、`add_merge(range)`、`set_cell_format(range, ...)` など）か、`add_data_table(rect, ...)` のように JavaScript のフィールド名。壊れるのは、その引数をキーワードで渡している呼び出しだけ |
| `TableProperties.header_row_count`、`totals_row_count` | `header_row`、`totals_row`（真偽値） |
| `ChartDataSource.kind` が `"none"`、`"ref"`、`"literal"` | `IntEnum` の `ChartSourceKind` |
| `ProtectedRange` の文字列フィールド（`password`、`algorithm_name`、`hash_value`、`salt_value`、`security_descriptor`）は、ない場合 `None` だった | JavaScript と同じ `""` |
| `formulon.LIB` | パッケージ直下の名前空間から削除。パッケージの関数を使う |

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
| `Workbook.load` は `Uint8Array` を受け付けていた | `ArrayBuffer` と型付き配列のビューも受け付ける |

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
| 構文を解析できない数式は invalid-argument のエラーになるか、`#NAME?` に評価されていた | `FormulaSyntaxError`（`FormulonError` かつ `InvalidArgumentError`）。`parse_error_code`、`start`、`end`、`line`、`column` を持つ |
| `parse_reference` は不正な文字列に `None` を返していた | `FormulaSyntaxError` を送出する |
| `Workbook` のフォント・塗り・罫線・DXF・XF・パススルーのメソッドと、`Sheet` の XML 断片・XF インデックスのメソッド | 同じ名前を `wb.ooxml` と `ws.ooxml` に置く |
| `fg_argb`、`bg_argb`、`color_argb`、`CfColor`、`fill_rgb`、`line_rgb` | `fg`、`bg`、`color` は `Color` か `"#RRGGBB"` の文字列。図形は `fill_color` と `line_color` |
| `Cell`、`ExcelProfileId`、`get_excel_profile_id`、`set_excel_profile_id` | `RangeCell`、`ProfileId`、`get_profile_id`、`set_profile_id` |
| `wb.save("out.dat")` は XLSX を書いていた | `save` は `.xlsx` と `.xlsb` の拡張子で形式を決め、それ以外の拡張子は `format=` がなければ拒否する |
| Python 3.9 | Python 3.10 以降 |
| 壊れたパッケージと未対応のパッケージのエラーが同じクラス | ワークブックとして開けないパッケージは `InvalidFileError` |

### C とコマンドライン

| 変更前 | 現在 |
| --- | --- |
| 入出力のレコードにサイズのフィールドがなかった | すべてのレコードが `uint32_t struct_size` で始まる。C では `FM_STRUCT_INIT(T)`、C++ では `fm_struct_init<T>()` で設定する |
| `fm_cf_color_t`、グラフと図形のレコードの `*_argb` フィールド | `fm_color_spec_t`。図形のフィールドは `fill_color` と `line_color` |
| `fm_workbook_get_excel_profile_id`、`fm_workbook_set_excel_profile_id` | `fm_workbook_get_profile_id`、`fm_workbook_set_profile_id` |
| `fm_compare_text(a, b, profile_id, strength, out)` | `fm_compare_text(a, b, strength, profile_id, out)`。`fm_get_collation_classes` も同様に変わる |
| 数式の入力は汎用の invalid-argument ステータスで失敗していた | 解析のステータス（1000〜1014）。`fm_get_last_parse_error` が位置を返す |
| ステータス 7005〜7007 | 削除。コマンドラインの内部に移った |
| `formulon --version` は番号だけを出力していた | `formulon <version>` を出力する |
| `formulon eval` は構文エラーに `#NAME?` を出力していた | 終了ステータス 65。位置は標準エラーに出る |
| `recalc -o out.dat` は XLSX を書いていた | `.xlsx` か `.xlsb`。それ以外は `--format xlsx\|xlsb` が必要（終了ステータス 64） |

## 追加されたもの

- `FormulonOptions.wasm` は、モジュールのバイト列か `WebAssembly.Module` を受け取ります。Worker など、`formulon.wasm` の場所を指定できない環境向けです。
- `convertCivilToSerial` と `convertSerialToCivil`（Python は `convert_civil_to_serial` と `convert_serial_to_civil`）は、暦の日付時刻と Excel のシリアル値を、どちらの日付システムでも相互変換します。
- `Shape` に `rename`、`setZOrder`、`snapshot` が、`Slicer` に `setZOrder` が加わりました。
- `getCellRectPt` と `getWidthModel` は、省略可能な `mode` を取ります。既定は `GeometryMode.Display` です。
- dispose し忘れた WASM の `Workbook` は、ネイティブパッケージと同じく、ガベージコレクションで解放されることがあります。[API の規約](/ja/guides/api-conventions#lifetime) を参照してください。
- JavaScript の `getTypedValue`、`getDate`、`getUsedRange`、`iterRows`、`getTabColor`、`setTabColor`、`enumName`、`ExcelError` クラスと、Python の対応するメンバー。`Workbook` はシートを反復でき、`getMemoryUsage` はネイティブ版と同じく WebAssembly パッケージにもあります。
- `eval -` は標準入力から数式を読み、`eval --in FILE` はワークブックに対して評価し、`dump --range A1:B2` はダンプを範囲で絞り、`--local` はローカライズされた数式テキストを受け付けます。
