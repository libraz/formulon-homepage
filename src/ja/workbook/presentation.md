---
description: 描画側に必要なワークブックの状態を取得する方法です。表示テキストと表示形式、ポイント単位の行列サイズ、テーマ色、実効スタイル、改ページを扱います。
---

# 表示、ジオメトリ、ページ分割

Formulon はレンダラーが必要とするワークブックの表示状態を公開します。セルやページを描画する機能はありません。

<CellFeatureDemo feature="presentation" />

## できること

- 行や列を固定する、またはビューを分割する: [固定と分割](#固定と分割)
- ズームや目盛線の表示を含む、シートのビューを読み取り、変更する: [シートのビュー](#シートのビュー)
- 保存値や表示形式とは別に、セルが表示するテキストを読み取る: [表示テキスト](#表示テキスト)
- 行と列のサイズをポイント単位で取得する（非表示の行と列は 0 になる）: [矩形とサイズ](#矩形とサイズ)
- セルの有効なスタイルを読み取る: [有効なスタイル](#有効なスタイル)
- 印刷設定からシートをページに分割する: [ページ分割](#pagination)

## 表示状態 {#display-state}

座標は 0 始まりで、物理的な寸法はポイント単位で返します。

セルに保存された値、表示形式、表示用テキストは別の層です。たとえば保存値が `0.25`、表示形式が `0%` の場合、値は数値 `0.25` のままです。`ws.getDisplayText(row, col)` はレンダラーが描画する文字列 `25%` を返します。

| 層 | 例 | Formulon の API |
| --- | --- | --- |
| 保存値 | `0.25` | `ws.getValue()`（ネイティブ値。型付きは `getTypedValue()`） |
| 表示形式 | `0%` | `ws.getCellFormat()` が書式コードを読み、`ws.updateCellFormat()` が変更する |
| 表示用テキスト | `25%` | `ws.getDisplayText()` または `wb.formatValue()` |
| セルの描画 | UI 上の文字列、塗りつぶし、枠線、選択状態 | [formulon-cell](/ja/cell/) のようなホスト側のレンダラー |
| 条件付き書式 | 条件に合うセルの見た目を変えるルール | 条件付き書式 API で評価。基本スタイルとは別に扱う |

### 表示テキスト

`ws.getDisplayText(row, col)`（または `ws.getDisplayText('A1')`）は、セルの有効な表示形式を使って保存値を 1 つ表示用テキストに変換します。結果は `{ text, displayStatus }`（Python は `text` と `display_status` を持つ `DisplayText`）で、`displayStatus` は `DisplayStatus.Ok`、`Overflow`、`InvalidFormat` のいずれかです。

| ケース | 結果 |
| --- | --- |
| オーバーフロー（たとえば負の数に日付の表示形式を適用した場合） | テキストは `########` です |
| 不正な書式コード | 標準の表示になります |

`wb.formatValue(value, numberFormat)` はセルを読まず、指定した形式で値を変換します。

### シートのビュー

`ws.getView()` は `SheetView` レコード全体を返し、`ws.updateView(patch)` はそのフィールドの任意の部分集合を書き込みます。省略したキーは値を保ちます。Python ではフィールド名が snake_case（`zoom_pct`、`show_grid_lines`）になります。

| グループ | フィールド |
| --- | --- |
| ズームと表示モード | `zoomPct`、`viewMode`、`rightToLeft` |
| 固定と分割 | `freezeRows`、`freezeCols`、`splitXTwips`、`splitYTwips` |
| スクロール起点 | `topLeft` |
| ペイン起点 | `paneTopLeft` |
| 描画する要素 | `showGridLines`、`showRowColumnHeaders`、`showZeros`、`showFormulas`、`showOutlineSymbols` |
| タブ | `tabSelected`（タブの表示状態は `getVisibility()` で読みます） |

新しいワークブックでは、Excel で作ったワークブックと同じく最初のシートが選択されたタブです。そのシートの `getView().tabSelected` は `true` を返し、追加したシートでは `false` です。`ws.updateView({ tabSelected: false })` で選択を外せます。

### ビューを更新する

`ws.updateView({ zoomPct: 125, showGridLines: false })` はその 2 項目だけを変更します。`{}` は何も変更せず、キーに `null` を渡すと `TypeError` です。どのビューフィールドにも消去の形がないためです。Python では `ws.update_view(zoom_pct=125, show_grid_lines=False)` と書きます。

シート保護（`ws.getSheetProtection` / `ws.setSheetProtection`）はメタデータであり、計算エンジンはロックを強制しません。

#### グラフシートとその他のシート

| ケース | 結果 |
| --- | --- |
| グラフシートの `getView()` | ファイルに保存されたズームを返します |
| グラフシートの `getView().zoomToFit`（Python は `zoom_to_fit`） | 保存されたビューがグラフをウィンドウに合わせる設定のとき `true` です |
| ワークシートの `getView().zoomToFit` | 常に `false` です |
| パッチ内の `zoomToFit` | 読み取り専用です。取得したレコードを渡し直すと `updateView` はこの項目を無視します。Python の `update_view` には `zoom_to_fit` キーワードがなく、渡すと `TypeError` になります |
| グラフシートの `updateView` で `zoomPct` を変える | 新しいズームを書き込み、Excel と同じくウィンドウに合わせる設定を解除します |
| グラフシートの `updateView` で `tabSelected` を変える | 変更できます |
| グラフシートの `updateView` でそれ以外の項目を変える | `StatusCode.InvalidArgument` で失敗します |
| グラフシートの `updateView` で取得したビューと同じ値を渡すパッチ | 何も変更しません |
| ダイアログシート、マクロシート、その他のシートの `getView` と `updateView` | `StatusCode.InvalidArgument` で失敗します |

### スクロール起点とペイン

`topLeft` はスクロール起点を設定します。読み取りは `CellAddress`（`{ row, col }`）を返し、パッチは `CellAddress` か `'C5'` のような A1 形式のセルを受け取ります。

固定または分割されたビューでは、`paneTopLeft` が右下ペインの最初の表示セルを同じ形式で設定します。このセルは固定した行と列より後ろにある必要があり、ペインのないビューにこれを設定するパッチは `StatusCode.InvalidArgument` で拒否されます。

検査はマージ後の状態に対して行うため、ペインがまだないビューでも `updateView({ freezeRows: 1, paneTopLeft: 'A4' })` は受け付けられます。固定を変更すると、ペイン起点は固定されていない最初のセルに戻ります。

### 固定と分割

`splitXTwips` と `splitYTwips` は、ビューを固定せずに、各軸の twips 単位のオフセットで分割します。`0` はその軸を分割せず、`0, 0` は分割を解除します。

分割は固定を置き換え、固定は分割を置き換えます。どちらの変更でもペイン起点とアクティブペインはリセットされ、アクティブな選択は保持されます。ビューが固定されている間、`splitXTwips` と `splitYTwips` は `0` を返します。

| 条件 | 結果 |
| --- | --- |
| 0 でない固定と 0 でない分割を同時に指定するパッチ | `StatusCode.InvalidArgument` |
| 負の値や有限でない値 | `StatusCode.InvalidArgument` |
| 表示中の唯一のシートを非表示にする | `StatusCode.PreconditionFailed` |

パッチ全体は書き込む前に検査しますが、エンジンが途中で報告した失敗では、すでに適用したフィールドが残ります。

### 選択

`ws.getSelection()` はアクティブペインのアクティブセルと選択範囲を返し、`ws.setSelection({ active, ranges })` はそれらを置き換えます。

| キー | 受け取る値 |
| --- | --- |
| `active` | `CellAddress` か A1 形式のセル |
| `ranges` | `CellRect` か A1 形式の範囲のリスト（または A1 文字列 1 つ）。省略するとアクティブセルだけが選択されます |

`getSelection()` が返す選択はそのまま渡せます。固定または分割されたビューでは、他のペインがそれぞれの選択を保持し、保存時にはペインごとに 1 つの選択を書き出します。ビューにないペインの選択は保存時に破棄され、どの選択範囲にも入らないアクティブセルは先頭の範囲の左上セルに移ります。

Python では `get_selection()` と `set_selection(SheetSelectionInput(active=..., ranges=...))` を使います。

### 再保存で保持される属性

再保存では、モデルとして公開していないビュー属性も保持されます。対象は `windowProtection`、`showRuler`、`showWhiteSpace`、`defaultGridColor`、`colorId`、標準・ページレイアウト・シートレイアウトの 3 種類のズーム倍率、`activeCellId`、ビューの拡張リストです。

2 つ目以降の `<sheetView>` 要素（追加のブックウィンドウ）は、モデル化したビューの後ろに書き出され、1 つ目のビューと同じ方法で読み込まれます。`<pivotSelection>` は、Excel がどちらの形式にも保持しないため、読み込みも書き出しもしません。同じブックウィンドウを指すシートビューが 2 つあるときは後のものを残し、`view` が `pageBreakPreview` と `pageLayout` 以外なら標準ビューとして読み込みます。

## ジオメトリ {#geometry}

ジオメトリの単位は保存値と異なります。保存する列幅は余白を含む文字単位ですが、レンダラーは物理的な配置にポイント単位の寸法を使います。`ws.getColumnWidthPt()` と `ws.getCellRectPt()` はポイントを返します。

### 矩形とサイズ

| メンバー | 返す内容 |
| --- | --- |
| `ws.getCellRectPt(range, mode?)` | 両端を含む `CellRect`（`'A1:B2'` も可）を覆う矩形を、A1 の左上隅を原点としたポイント単位で返します |
| `ws.getColumnWidthPt(col, mode?)`、`ws.getRowHeightPt(row)` | 実際に使われる寸法です。非表示の行と列の寸法は 0 になります |
| `ws.getWidthModel(mode?)` | Normal フォントの補正値と文字単位からポイント単位への変換情報です |
| `ws.convertColumnCharsToPt(chars, mode?)`、`ws.convertColumnPtToChars(pt, mode?)` | 2 つの単位の相互変換です |

### ジオメトリのモード

| モード | モデル |
| --- | --- |
| `GeometryMode.Display` | 画面用の幅モデル |
| `GeometryMode.Print` | ページ分割に使うモデル。Windows のプロファイルでは DPI に依存しない印刷用のモデル、Mac のプロファイルでは画面用のモデル |

mode は最後の引数で、既定は `GeometryMode.Display` です。mode を先頭に置く呼び出しは `RangeError` になりますが、先頭の mode が `0` か `1` の場合は誤読され得ます（Python は `convert_column_chars_to_pt(chars, mode=GeometryMode.DISPLAY)`）。

### 列幅の単位

列幅は、`<col width>` が保持する Excel の保存幅です。列の余白を含めた文字数で表します。Normal フォントが Calibri 11 の場合、Excel が 8.43 文字と表示する列は 9.140625 として保存されます。

`ws.setColumnWidth`、`ws.listColumnOverrides`、`convertColumnCharsToPt`、`convertColumnPtToChars`、既定の列幅はすべてこの単位です。

画面表示では、`convertColumnCharsToPt` が幅を Normal フォントの最大数字幅のピクセル単位に丸め、`convertColumnPtToChars` は指定したポイント数に対応する保存幅を返します。フォント表が空のワークブックの印刷レイアウトは、Calibri 11 のモデルを使います。

### Mac のプロファイル

Mac のプロファイルでは、列の寸法は Mac の Excel に従います。`getWidthModel`、`convertColumnCharsToPt`、`getCellRectPt`、`CELL("width")`、描画のアンカーは、標準フォントの最大数字幅と余白に Mac の値を使い、保存されている幅をポイントの整数に合わせます。`<sheetFormatPr>` のないシートは、既定の保存幅を基本の幅 10 から求めます。

幅のモデルの `platform` は、Mac のプロファイルではどちらのモードでも `WidthPlatform.Mac` です。Mac の Excel は画面の幅のままページを分割するので、Mac のプロファイルの `Print` は `Display` と同じモデルです。

| 幅モデルのフィールド | 意味 |
| --- | --- |
| `calibrated` | 標準フォントがそのプラットフォームの実測済みのフォントでなく、代わりに Calibri 11 の値を使った場合に `false` になります |
| `normalFontName` | 寸法の取得に使ったフォント名です。Mac のプロファイルでテーマの本文フォントにリンクした標準フォントは、プロファイルのロケールに対してテーマが解決するフォント名を返します |

Mac の値は、よく使われる標準フォントとサイズについて Mac の Excel で実測したもので、英語のファミリー名の別名を経由して得たフォントの値は推定です。`win-*` のプロファイルでは Windows のモデルを使います。

### シートの既定値 {#sheet-defaults}

シートの既定値は `ws.getFormatDefaults()` で読み取ります。

| フィールド | 意味 |
| --- | --- |
| `effectiveDefaultColumnWidthChars` | シートのレイアウトに実際に使われる保存幅 |
| `effectiveDefaultRowHeightPt` | ポイント単位。シートが持つ既定の行の高さ、または既定値を持たないときは、プロファイルのホストでの Normal フォントの行の高さ（Windows のプロファイルで Calibri 11 なら 15）。`zeroHeight` で行が既定で非表示のときは 0 |
| `effectiveVisibleRowHeightPt` | 高さを持たない行が表示されたときの高さ（ポイント）。行が既定で非表示のシート以外では `effectiveDefaultRowHeightPt` と同じで、非表示のシートでは行を表示したときの値を保ちます |
| `defaultColumnWidthChars` | 明示されていない場合、列幅は `baseColumnWidthChars` と Normal フォントから導出され、Calibri 11 と既定の基準値 8 なら 9.140625 になります |
| `customHeight` | 既定の行高が Excel によって Normal フォントから再計算されない明示的な上書きであることを示します |

`updateFormatDefaults` で `defaultRowHeightPt` を設定すると `customHeight` も設定され、削除すると `customHeight` も解除されます。ユーザーが選んだ既定の行の高さを Excel が保存するときと同じです。同じ呼び出しで `customHeight` を指定すればそちらが優先されるので、`{ defaultRowHeightPt: 18, customHeight: false }` ならフラグは解除されたままです。このあとで保存したシートは `customHeight="1"` を持ちます。

`mac-*` のプロファイルでは、`customHeight` のない既定の行の高さは、Normal フォントが行の高さを実測済みのフォントであれば、画面上では Normal フォントの行の高さに置き換わります。Excel for Mac がそのシートをレイアウトするときと同じです。ほかの Normal フォントと、すべての `win-*` のプロファイルでは、指定された高さのままです。新しいブックの既定値はもともと Normal フォントの行の高さなので影響はなく、変わるのは、既定の行の高さが Normal フォントのものと異なる Mac プロファイルのブックを読み込んだときです。印刷レイアウトは指定された高さを使い、保存でもその値がそのまま書き込まれます。指定した高さを画面上でも保つには、フラグも設定する `updateFormatDefaults` で設定してください。

画面上のこの値は、高さを持たない行に対する `getRowHeightPt` の戻り値でもあり、セルの矩形と描画オブジェクトのアンカーもこの値を使います。既定の行の高さを持たないシートの印刷レイアウトは、引き続き `102/7` ポイント（約 14.57）です。保存によって画面上の値が既定値として書き込まれることがあります。`.xlsb` のライターは常にシートの既定の行の高さとして書き込み、`.xlsx` のライターは既定の列幅など別の理由で `<sheetFormatPr>` を書くときに書き込みます。そのファイルを読み込み直すと印刷レイアウトもこの値を使うため、改ページの位置が変わることがあります。保存して読み込み直しても改ページを変えたくないときは、保存の前に既定の行の高さを設定してください。

行が既定で非表示のシートでも、ファイルが `hidden` なしで列挙している行は Excel と同じく表示状態で読み込まれ、ファイルにない行だけが非表示の既定になります。

列ごとの上書きは `ws.listColumnOverrides()`、行ごとの上書きは `ws.listRowOverrides()` で読み取り、どちらもアウトラインの `collapsed` フラグを返します（[名前・結合・ハイパーリンク・アウトライン](/ja/workbook/names-links) を参照）。編集には `ws.updateFormatDefaults`、`setColumnWidth`、`resetColumnWidth`、`setRowHeight`、`resetRowHeight` を使います。

`resetColumnWidth` は指定した包含範囲の明示的な幅だけを削除し、非表示やアウトラインのメタデータを保持します。削除後の列は、その後にシートの既定値を変更した場合も現在の有効な既定値に従います。

表示テキストは列幅に依存しません。狭い列でも `####` にはならず、繰り返し塗りつぶしも幅に加算されません。

#### 既定値の上限

`updateFormatDefaults`（Python は `update_format_defaults`）は、次の値を `StatusCode.InvalidArgument` で拒否します。Excel はこうした値を持つブックを開かないためです。

- 255 を超える既定の列幅
- 409.6 ポイントを超える既定の行の高さ
- 小数または 255 を超える基準の列幅

読み込みは Excel がファイルを開くときと同じです。

| 読み込むもの | 読み込み結果 |
| --- | --- |
| `.xlsx` の既定の行の高さ | twip 単位に切り捨て、409.6 ポイントを上限とします |
| 小数の基準の列幅 | 整数部分として読みます |
| `.xlsb` で 409.5 ポイントを超える既定の行の高さ | 409.5 として読みます |

## テーマと有効なスタイル

### テーマの色とフォント

`wb.getThemeColors()` は 12 色のテーマカラーと、テーマパーツ、既定テーマ、解析不能なテーマのどれを使ったかを示す `ThemeSource` を返します。`wb.getThemeFonts()` は主要フォントと本文フォントを返します。

テーマパーツがない場合は、現在の Office 既定値になります。

| 項目 | 既定値 |
| --- | --- |
| アクセント 1 | `#156082` |
| 主要 Latin フォント | `Aptos Display` |
| 本文 Latin フォント | `Aptos Narrow` |
| 主要 East Asian フォント | `游ゴシック Light` |
| 本文 East Asian フォント | `游ゴシック` |

`wb.setThemeColors` と `wb.setThemeFonts` でワークブックのテーマを更新できます。`wb.resetTheme()` はカスタムテーマパーツとそのリレーションシップを削除して、次回の読み取りで既定テーマへ戻します。Excel が保存時に独自のテーマパーツを追加する場合があります。

### テーマの適用と保存

`wb.applyTheme(bytes)` は、Excel のテーマのメニューと同じくテーマファイル（`.thmx`）を適用します。`wb.saveTheme()` はワークブックのテーマを `.thmx` のバイト列で返します。このバイト列は、テーマ（ワークブックにテーマがなければ既定の Office テーマ）、テーママネージャーのパーツ、テーマの画像を含み、サムネイルは含みません。Python では `apply_theme(bytes)` と `save_theme()` です。

適用すると次のようになります。

- テーマのパーツをテーマが使う画像ごと置き換え、前のテーマの画像は除きます。
- 適用するのはファイルの既定のテーマだけで、バリエーションは無視します。
- 列幅、行の高さ、グラフは保ち、テーマの `defaultThemeVersion` は除きます。

テーマのフォントが変わると、テーマにリンクしたフォントはその時点で、プロファイルの文字体系に対する新しいテーマのフォント名になり（その文字体系のフォントがテーマになければ元のフォントのまま）、数式は再計算待ちになります。

| 条件 | 結果 |
| --- | --- |
| 空のバイト列 | `StatusCode.InvalidArgument` |
| ZIP パッケージでないバイト列 | `StatusCode.IoZipCorrupt` |
| テーマを含まないパッケージ | `StatusCode.IoRelationshipBroken` |
| 壊れたテーマの XML | `StatusCode.IoXmlParse` |
| 64 MiB を超えるアーカイブ | `StatusCode.SecurityResourceLimit` |
| ワークブックのテーマのパーツを解析できないときの `saveTheme()` | `StatusCode.IoXmlParse` |

失敗した適用では、ワークブックは変わりません。適用を取り消すには、適用前の `saveTheme()` の結果を残しておいて再び適用するか、テーマのパーツがなかったワークブックでは `resetTheme()` を呼びます。この挙動は Mac の Excel で実測したもので、Windows は実測していません。

### 色の解決

`wb.resolveColor(spec, context)` は RGB、テーマ、インデックス、自動色を ARGB に解決します。`ColorContext` によって、フォント、塗りつぶし、枠線での自動色の意味が決まります。

レコード内の色は `Color`（`kind`、`argb`、`theme`、`tint`、`indexed`）で、`argb` は `0xAARRGGBB` の数値です。テーマ色やインデックス色は `resolveColor` が描画色にするまで参照のまま保たれます。色を入力として受け取る箇所では、`'#RRGGBB'` または `'#AARRGGBB'` の文字列も使えます。

タブの色には専用の組があり、`ws.getTabColor()` は `Color` か `null` を返し、`ws.setTabColor(color)` は `null` で色を外します。Python では `get_tab_color()` と `set_tab_color()` です。

### テーマのスクリプトフォント

テーマはスクリプトごとのフォールバックフォントも主要・本文のフォントセットごとに持ちます。`wb.getThemeScriptFont({ scheme, script })` は 1 項目を読み取り（セットにそのスクリプトがなければ `null`）、`wb.setThemeScriptFont({ scheme, script, typeface })` は他の項目を保持したまま 1 項目を更新し、未知の 4 文字スクリプトは末尾に追加します。Python では `get_theme_script_font(scheme=..., script=...)` / `set_theme_script_font(ThemeScriptFont(scheme, script, typeface))` です。

East Asian フォントが明示されていない場合だけ、報告されるフォントは `Jpan` へフォールバックします。明示的な設定がある場合はそちらが優先されます。テーマパーツがないワークブックで最初に呼ぶと、既定の全リストを持つテーマを作成します。

| 入力 | 結果 |
| --- | --- |
| `scheme` が `FontScheme` の `Major`（見出し）か `Minor`（本文） | 受け付けます |
| `FontScheme.None` | `StatusCode.InvalidArgument` で拒否されます |
| 4 文字の ASCII 英字でないスクリプト | `StatusCode.InvalidArgument` が投げられます |
| 空の書体名 | `StatusCode.InvalidArgument` が投げられます |

### フォント、塗り、罫線のレコード

フォントレコードには `outline`、`shadow`、`condense`、`extend` の切り替えがあり、値は `boolean | null` です。`null` は要素がないことを表し、差分フォントでは設定を変更せず、`false` なら設定を解除します。

`wb.ooxml.addFont`、`addFill`、`addBorder`、`addDxf` が受け取る `FontInput`、`FillInput`、`BorderInput` は、フォントでは `name` だけが必須で、ほかは設定するキーだけを書きます。省略した、または `null` の切り替え、サイズ、ファミリー、文字セットは要素なしを表し、読み取りが返すレコードはそのまま渡せます。

塗りつぶしレコードは `gradient`（`GradientFill`）を持てます。

| キー | 意味 |
| --- | --- |
| `type` | 線形なら `0`、パスなら `1` |
| `angleDeg` | 線形の角度（度。Python は `angle_deg`） |
| `left`、`right`、`top`、`bottom` | 0〜1。パスグラデーションの焦点位置 |
| `stops` | 位置と色の一覧 |

`gradient` がある場合、パターンのフィールドは無視されます。塗りつぶしレコードと差分書式（`wb.ooxml.addFill`、`wb.ooxml.addDxf`）はどちらも読み書きできます。Python では `Font`、`Fill`、`GradientFill` のレコードが対応します。

### 有効なスタイル

`ws.ooxml.getEffectiveStyle(row, col)` はセル、行、列、既定値のいずれからスタイルを採用したかを解決し、`EffectiveStyleSource`、フォント・塗りつぶし・枠線のインデックス、解決済みカラー、保護フラグ、表示形式コードを返します。この結果に条件付き書式は含まれません。条件付き書式は専用 API で別に評価します。

## ワークシートの印刷設定を作成する {#author-worksheet-print-settings}

### 設定メソッド

`Sheet` ハンドルは、ページ設定、余白、印刷オプション、ヘッダー / フッター、印刷範囲、印刷タイトル、手動の行 / 列改ページを次の型付きの設定メソッドで設定できます。

- `updatePageSetup()`
- `updatePageMargins()`
- `updatePrintOptions()`
- `updateHeaderFooter()`
- `setPrintArea()`
- `setPrintTitles()`
- `setRowBreak()`
- `setColumnBreak()`

`setRowBreak(row, { first?, last?, manual? })` は行の前の改ページを設定し、`setRowBreak(row, null)` は削除します。`setColumnBreak` は列について同じように動きます。

`update*` メソッドはパッチを受け取ります。省略したキーは値を保ち、ヘッダーとフッターの文字列は `null` か `''` で消去します。ほかのキーには消去の形がなく、`differentOddEven` や `leftIn` のようなフラグや数値に `null` を渡すと `TypeError` です。

余白の単位はインチ（`leftIn`、`rightIn`、`topIn`、`bottomIn`、`headerIn`、`footerIn`）、印刷倍率は百分率（`scalePct`）です。`getPrintArea()` は、印刷範囲が未設定のとき `null` を返します。

Python は対応する `update_page_setup()`、`update_page_margins()`、`update_print_options()`、`update_header_footer()`、`set_print_area()`、`set_print_titles()`、`set_row_break()`、`set_column_break()` を公開します。

モデル化していない項目には `ws.ooxml.setPageSetupXml()` などの生の XML を設定するメソッドも使えますが、不正な断片は拒否します。ヘッダー / フッターのセクション文字列は Excel のデコード済み構文を受け取り、文字どおりのアンパサンドは `&&` と書きます。

### 読み取りメソッド

各セッターには設定を読み戻すゲッターがあります。`getPageSetup()`、`getPageMargins()`、`getPrintOptions()`、`getHeaderFooter()`、`getPrintTitles()`（未設定なら `null`）で、Python では `get_page_setup()`、`get_page_margins()`、`get_print_options()`、`get_header_footer()`、`get_print_titles()` です。

`ws.listRowBreaks()` と `ws.listColumnBreaks()` は改ページを `{ row, first, last, manual }` と `{ col, first, last, manual }` として列挙します（`first` と `last` は改ページが及ぶ範囲です）。`clearBreaks()` はすべてを削除します（Python は `list_row_breaks()`、`list_column_breaks()`、`clear_breaks()`）。

型付きセッターが扱うワークシート要素の生の XML には、`ws.ooxml` に対応する読み取りメソッド `getPageMarginsXml()`、`getPrintOptionsXml()`、`getHeaderFooterXml()`、`getSheetPrXml()` があり、要素がなければ `null` を返します。書き込みは `set…Xml()` です（Python は `get_page_margins_xml()` など）。

## ページ分割 {#pagination}

`ws.getPagination()` は、定義された印刷範囲、物理ページ数、用紙、余白（インチ単位、`leftIn` など）、印刷可能矩形、倍率（百分率の `scalePct`）、ページ順、印刷タイトル、各ページのレイアウト、各改ページが手動かどうかを返します。印刷範囲が定義されていない場合、`printArea` は空のままですが、ページ分割は使用範囲へフォールバックします。

入力は次のメンバーで設定します。

| メンバー | 設定する内容 |
| --- | --- |
| `ws.updatePageSetup`、`updatePageMargins` | ページ設定と余白 |
| `setPrintArea` | 印刷範囲。印刷範囲が未定義のとき、`ws.getPrintArea()` は `null` を返します |
| `setPrintTitles` | 印刷タイトル。`{ rows, columns }` の各軸は `{ first: 0, last: 1 }` のような範囲、`'1:2'` や `'A:B'` のような範囲文字列、繰り返さない場合の `null` のいずれかです（Python は `PrintTitlesInput`） |
| `setRowBreak`、`setColumnBreak` | 改ページ。`null` を渡すと改ページを削除し、`clearBreaks` はすべてを削除します |

設定は `getPageSetup`、`getPageMargins`、`getPrintOptions`、`getHeaderFooter`、`getPrintTitles`、`listRowBreaks`、`listColumnBreaks` で読み戻せます。詳しくは [ワークシートの印刷設定を作成する](#author-worksheet-print-settings) を参照してください。

C 層では `fm_sheet_paginate` と `fm_pagination_*` の読み取り関数が同じモデルを公開します。ジオメトリ、表示、テーマ、スタイルの関数は `src/c_api/formulon_c.h` の `fm_sheet_*`、`fm_workbook_get_theme_*`、`fm_workbook_reset_theme`、`fm_workbook_resolve_color`、`fm_sheet_get_effective_style` です。

::: code-group

```js run [JavaScript]
import createFormulon, { GeometryMode } from '@libraz/formulon'

const formulon = await createFormulon()
using wb = formulon.Workbook.createDefault()
const ws = wb.sheet(0)
ws.setNumber('A1', 123.45)
const text = ws.getDisplayText('A1')
const rect = ws.getCellRectPt({ firstRow: 0, firstCol: 0, lastRow: 0, lastCol: 0 }, GeometryMode.Display)
const theme = wb.getThemeColors()
const pages = ws.getPagination()
console.log(text.text, rect.widthPt, theme.colors.length, pages.pageCount) // 123.45 48 12 1
```

```python run [Python]
from formulon import CellRect, GeometryMode, Workbook

with Workbook.create_default() as wb:
    ws = wb[0]
    ws.set_number('A1', 123.45)
    text = ws.get_display_text('A1')
    rect = ws.get_cell_rect_pt(CellRect(0, 0, 0, 0), GeometryMode.DISPLAY)
    theme = wb.get_theme_colors()
    pages = ws.get_pagination()
    print(text.text, rect.width_pt, len(theme.colors), pages.page_count)  # 123.45 48.0 12 1
```

:::

Python の `Workbook` コンテキストマネージャーはハンドルを閉じ、ホスト側の失敗では `FormulonError` を送出します。JavaScript は `dispose()` か `using` 宣言でハンドルを解放し、失敗した呼び出しはすべて `FormulonError` を投げます。画像やグラフの描画は呼び出し側の責務です。

### ページ分割 {#pagination-result}

`ws.getPagination()` は、印刷範囲、自動改ページと手動改ページ、物理ページ数を求めます。

::: code-group

```js run [JavaScript]
import createFormulon from '@libraz/formulon'

const formulon = await createFormulon()
using wb = formulon.Workbook.createDefault()
const ws = wb.sheet(0)
ws.setValues('A1', [['Region', 'Sales'], ['East', 10]])
ws.setPrintArea('A1:B2')
const result = ws.getPagination()
console.log(result.pageCount, result.printArea.length, result.rowBreaks, result.columnBreaks) // 1 1 [] []
```

```python run [Python]
from formulon import Workbook

with Workbook.create_default() as wb:
    ws = wb[0]
    ws["A1:B2"] = [["Region", "Sales"], ["East", 10]]
    ws.set_print_area("A1:B2")
    result = ws.get_pagination()
    print(result.page_count, len(result.print_area), result.row_breaks, result.column_breaks)  # 1 1 [] []
```

```sh [CLI]
formulon paginate --sheet 0 input.xlsx
```

:::

結果の座標は 0 始まりで、印刷範囲は両端を含みます。結果には、用紙、余白、印刷可能領域、倍率、ページ順、印刷タイトル、ページごとのレイアウト、手動改ページのフラグも含まれます。単位とレイアウトの挙動は [ジオメトリ](#geometry) を参照してください。
