---
description: Excel の .xlsx・.xlsb に含まれるグラフを読み取り、セル範囲から作成・編集し、系列を現在のセル値に解決する方法です。描画は行いません。
---

# グラフ

グラフはシート上の描画オブジェクトです。Formulon は Excel が保存したワークブックからグラフを読み込み、セル範囲から新しいグラフを作成し、型付きのプロパティを編集し、現在のセル値に対して系列を解決できます。

<CellFeatureDemo feature="charts" />

上のシートでは、エンジンが保持するグラフを formulon-cell が描画します。エンジン自体はグラフを描画せず、ビューア、編集 UI、グラフが何をプロットしているかを知りたいスクリプトのために、データと構造を扱う API を提供します。このページではエンジンが扱うグラフのデータを説明します。ブラウザ上でグラフを描画・編集する場合は、[formulon-cell のグラフガイドとデモ](/ja/cell/charts) を参照してください。

## できること

- セル範囲から 1 回の呼び出しでグラフを作成する: [グラフの作成](#グラフの作成)
- グラフの種類、タイトル、軸、マーカー、系列の参照を変更する: [グラフの編集](#グラフの編集)
- 系列、データ要素、グラフ要素の塗りと線を設定する: [塗りと線](#paint)
- グラフが何をプロットしているかを、現在のセル値で解決して読み取る: [グラフの読み取り](#グラフの読み取り)
- ワークシートとグラフシート上のグラフを指定する: [グラフの指定方法](#グラフの指定方法)
- 構造の変更と保存にグラフの参照を追従させる: [保存と構造の変更](#保存と構造の変更)

## 例

小さな表を作り、縦棒グラフを挿入して書式を変え、解決済みのデータを読み戻します。

::: code-group

```js run [JavaScript]
import createFormulon, { ChartAxisKind, ChartBarDirection, ChartLegendPosition, ChartPlotType } from '@libraz/formulon'

const formulon = await createFormulon()
using wb = formulon.Workbook.createDefault()
const ws = wb.sheet(0)
const rows = [['Quarter', 'Sales'], ['Q1', 120], ['Q2', 150], ['Q3', 90], ['Q4', 180]]
ws.setValues('A1', rows)

const chart = ws.addChart({
  type: ChartPlotType.Bar,
  barDirection: ChartBarDirection.Column,
  range: 'A1:B5',
  title: 'Sales by quarter',
  legend: ChartLegendPosition.Right,
  anchor: { fromRow: 6, fromCol: 0 },
})

const props = chart.getProperties()
const seriesId = props.plots[0].series[0].seriesId
chart.updateSeries(0, seriesId, { fill: { color: '#2F6FED' } })
chart.updateAxis({ kind: ChartAxisKind.Value }, { title: 'Units', min: 0 })
chart.updatePlot(0, { gapWidthPct: 80 })

const data = chart.getData()
console.log(data.categories.labels, Array.from(data.series[0].values)) // [ 'Q1', 'Q2', 'Q3', 'Q4' ] [ 120, 150, 90, 180 ]
```

```python run [Python]
from formulon import ChartAxisKind, ChartBarDirection, ChartInput, ChartLegendPosition, ChartPlotType, DrawingAnchorInput, Workbook

rows = [['Quarter', 'Sales'], ['Q1', 120], ['Q2', 150], ['Q3', 90], ['Q4', 180]]
with Workbook.create_default() as wb:
    ws = wb[0]
    ws.set_values('A1', rows)

    chart = ws.add_chart(ChartInput(
        type=ChartPlotType.BAR, bar_direction=ChartBarDirection.COLUMN, range='A1:B5',
        title='Sales by quarter', legend=ChartLegendPosition.RIGHT,
        anchor=DrawingAnchorInput(from_row=6, from_col=0),
    ))

    props = chart.get_properties()
    series_id = props.plots[0].series[0].series_id
    chart.update_series(0, series_id, fill={'color': '#2F6FED'})
    chart.update_axis(ChartAxisKind.VALUE, title='Units', min=0)
    chart.update_plot(0, gap_width_pct=80)

    data = chart.get_data()
    print(data.categories.labels, data.series[0].values)  # ['Q1', 'Q2', 'Q3', 'Q4'] [120.0, 150.0, 90.0, 180.0]
```

:::

C の呼び出しは `fm_sheet_add_chart`、`fm_sheet_get_chart`、`fm_sheet_get_chart_data`、`fm_sheet_get_chart_preview`、`fm_sheet_set_chart_type`、`fm_sheet_set_chart_title`、`fm_sheet_set_chart_legend`、`fm_sheet_update_chart_legend`、`fm_sheet_update_chart_axis`、`fm_sheet_update_chart_display`、`fm_sheet_update_chart_series`、`fm_sheet_update_chart_point`、`fm_sheet_update_chart_plot`、`fm_sheet_set_chart_filter`、`fm_sheet_set_chart_source`、`fm_sheet_add_chart_series`、`fm_sheet_remove_chart_series` です。WASM と Native Node では `Chart` ハンドルのメソッド（`chart.setTitle`、`chart.getData`）として、Python では `Chart` クラスの snake_case のメソッドとして公開されています。

## グラフの指定方法

グラフは `Drawing` のサブクラスである `Chart` ハンドルです。`ws.addChart` が新しいグラフのハンドルを返し、`ws.chart(id)` は `objectId`（または `Drawing`）で既存のグラフを取得し、`ws.listCharts()` は一覧を返します。シートはオブジェクトごとにハンドルを 1 つだけ保持するので、同じグラフを何度引いても同じオブジェクトが返ります。`ws.listDrawings()` は画像を含むアンカー付きのオブジェクトをすべて返し、`kind` が `DrawingObjectKind.Chart` のものがグラフです。`ws.removeDrawing` でグラフを削除すると、ハンドルのメンバーのうち `sheet`、`objectId`、`kind` 以外はすべて `StatusCode.NotFound` を投げます。

グラフの移動、サイズ変更、重なり順の変更、スナップショットには、画像と共通のメンバー `chart.update({ name, description, hidden, anchor })`、`setZOrder`、`snapshot` を使います。シート側には `ws.restoreDrawing` と `ws.removeDrawing` があります。詳しくは [コメントと画像](/ja/workbook/comments-images#drawing-anchors) を参照してください。

### グラフシート

グラフシートは `ws.kind` が `SheetKind.Chartsheet` のシートです。`ws.getChart()`（Python は `get_chart()`）はそのグラフを、`ws.chart(objectId)` と同じハンドルで返します。ほかの種類のシートや、グラフのないグラフシートでは `null` です。

`SheetKind` にはほかに `Worksheet`、`Dialogsheet`、`Macrosheet`、`Other` があります。ワークシート以外のシートはセルを持たず、見出し、名前、表示状態と自身のパーツを保存で保ちます。

ただし `.xlsx` か `.xlsm` から読み込んだマクロシートは、数式から見ると例外です。それを参照するワークシートの数式はファイルに保存されている値を読みます。マクロシート自身の数式は読み込まず再計算もせず、3-D の範囲はマクロシートを含めません。

C では `fm_sheet_get_kind` と `fm_sheet_get_chartsheet_chart` です。

### グラフシートの Sheet メンバー

`Sheet` のメンバーの多くはワークシートを必要とします。ほかの種類のシートでは、シートの種類を示すメッセージとともに `StatusCode.InvalidArgument`（Python は `InvalidArgumentError`、C は `FM_STATUS_INVALID_ARGUMENT`）で失敗します。

`kind`、`getVisibility`、`setVisibility` はどのシートでも使えます。グラフシートは、自身のパーツが保存しているもの、つまりビュー、見出しの色、ページ設定、余白、ヘッダーとフッター、`getChart` で得られるグラフにも答えます。セル、結合、テーブルなどワークシートの内容の一覧は空で返ります。

パーツが保存しているものの setter は、グラフシートでは次のように働きます。

| setter | グラフシートでの動作 |
| --- | --- |
| [`updateView`](/ja/workbook/presentation#display-state)、`setTabColor` | 適用できます。`setTabColor` で設定した新しい色や色の解除は、保存時に `.xlsx` でも `.xlsb` でもグラフシートのパーツに書き込まれます |
| `ooxml.setSheetPrXml` | `<sheetPr>` の `published` 属性と `codeName` 属性、`<tabColor>` 子要素を適用し、どちらの形式でも保存されます。ほかの属性や子要素は、それを示して `StatusCode.InvalidArgument` を投げます |
| `updatePageMargins`、`updateHeaderFooter`、`updatePageSetup`、`ooxml.setPageMarginsXml`、`ooxml.setHeaderFooterXml`、`ooxml.setPageSetupXml` | 適用でき、値は `.xlsx` でも `.xlsb` でも保存後に残ります |
| `scalePct`、`fitToWidth`、`fitToHeight`、`fitToPage` を指定した `updatePageSetup`、`ooxml.setPageSetupXml` | `StatusCode.InvalidArgument` で拒否します。グラフシートが保存するのは用紙サイズと向きだけだからです。メッセージにはフィールド名が入ります（`Sheet.updatePageSetup patch.scalePct states the scale, which a chartsheet does not store`） |
| `updatePrintOptions`、`ooxml.setPrintOptionsXml` | `StatusCode.InvalidArgument` を投げます。印刷オプションはワークシート専用のままです |
| パーツが保存しているもののうち、ここに挙げていない setter | getter が返す値と同じ値を渡したときだけ成功します |

`orientation` を持たないグラフシートのページ設定は、`.xlsx` でも `.xlsb` でも縦向きとして保存されます。

### グラフシートの保護

`getChartsheetProtection()`（Python は `get_chartsheet_protection()`）は、`allowEditContent`、`allowEditObjects` と、保存されているパスワードの状態（`algorithmName`、`hashValue`、`saltValue`、`spinCount`、`legacyPasswordHash`）を返します。ワークシートと、パーツに保護の記述がないグラフシートでは `null` を返します。

`setChartsheetProtection(protection)`（Python は `set_chartsheet_protection()`、C は `fm_sheet_set_chartsheet_protection`）は、getter が返す形のレコードで保護を置き換えます。キーはすべて省略でき、`allowEditContent` と `allowEditObjects` を省略すると `false` です。

保護は解除できません。

| 呼び出し | 結果 |
| --- | --- |
| `null`、または何も保護しないレコード（ハッシュも旧形式のパスワードもなく、両方のフラグが `true`）を、保護のないグラフシートか、すでに同じ保護を持つグラフシートに渡す | 何もしません |
| 同じ呼び出しをそれ以外の保護されたグラフシートに行う | `StatusCode.InvalidArgument`（`Chartsheet protection cannot be removed`）を投げます |
| ワークシートへの `setChartsheetProtection` | `StatusCode.InvalidArgument` を投げます |

ワークシートの保護には `getSheetProtection` と `setSheetProtection` を使います。`getSheetProtection` は引き続きグラフシートを拒否します。

属性のない `sheetProtection` 要素を持つ `.xlsx` のグラフシートは両方のフラグが `true` として読めますが、`.xlsb` で保存すると同じシートは `null` になります。`.xlsb` は、設定されたフラグかパスワードのハッシュでしか保護を表さないためです。

### グラフシートの参照

グラフシートは参照先になりません。

| 参照 | 結果 |
| --- | --- |
| `=Chart1!A1` のように、セルや範囲の参照でグラフシートを指す数式の入力（セル、定義名、条件付き書式、データの入力規則のどれでも） | `StatusCode.ParserInvalidReference` |
| `INDIRECT` を通してグラフシートを指す参照や、ファイルから読み込んだ数式の中の参照 | `#REF!` と評価され、読み込んだ文字列はそのまま保たれます |
| 3D 参照の範囲に対する `SHEETS` | 両端の間にあるシートをグラフシートも含めてすべて数えます |
| 範囲に対するそのほかの関数 | 範囲の内側にあるグラフシートからはセルを読まず、エラーにもしません |

### グラフ内の指定

グラフの内部では、プロットグループを `plots` のインデックス、系列を `seriesId`（`c:idx` の値。編集しても変わりません）、軸を `id` で指定します。

## グラフの読み取り

### ファイルから読み込んだグラフ

Excel が保存した `.xlsx` と `.xlsb` のグラフは型付きで読み取り・編集できます。ワークブックを保存すると、グラフ定義を編集していなくても、系列キャッシュはその時点で保持しているセル値から更新されます。

`.xlsb` から読み込んだグラフは XLSX のグラフと同じように編集できます。リーダーが取り込めないシートの描画だけはバイト列のまま保持され、そのシートでは `ws.addChart` と、そのシートのグラフの各編集メソッドが `StatusCode.IoDrawingUnparseable` を投げます。拡張グラフ形式（`isExtended`）のグラフは読み取り専用で、ピボットグラフで編集できるのは、タイトルや書式など系列の構成を変えない操作に限られます。

| `chart` のメソッド | 戻り値 |
| --- | --- |
| `getProperties()` | 型付きの `ChartProperties` |
| `getData()` | `ChartData`。現在のセル値に対して解決した系列 |
| `getPreview(overrides)` | `ChartData`。`overrides` を適用したものとして解決した結果。ワークブックは変更されません |

`ws.chart(99)` は、シートにオブジェクト 99 がなければ `StatusCode.NotFound` の `FormulonError` を、オブジェクトがグラフでなければ `StatusCode.InvalidArgument` を投げます。

`ChartProperties` は次のフィールドを持ちます。

| フィールド | 意味 |
| --- | --- |
| 名前と表示 | 名前、説明、タイトル、凡例、`blanksAs`、`plotVisibleOnly`、`axes` |
| `chartArea`、`plotArea` | `ChartAreaPaint` レコード（`{ fill, line }`）。ファイルが指定していない側は `null` になり、グラフスタイルの塗りや線で描かれます |
| `plots` | 各プロットは種類、グループ化、系列ごとの参照、塗りつぶし、線、マーカー、データ要素、データラベルを持ちます |
| `filter` | グラフフィルターが隠す `{ hiddenSeries, hiddenCategories }`。フィルターがなければ 2 つの空リストです |
| `source` | `ChartSource`。すべての系列の元になった `range`（`SheetRect`）、方向、見出しのフラグを記録し、系列が共通の範囲を持たない場合は `null` です |

作成できる 6 種類以外のグラフ（レーダー、株価、サーフェスなど）も読み取れます。`ChartPlotType` はすべてのプロットグループを表し、`isExtended`、`isPivotChart`、`onChartsheet` で特殊な形式を判別できます。

`data` は Excel の規則で各系列を数値に解決したものです。

| フィールド | 意味 |
| --- | --- |
| `domain` | `ChartDomain`（`Category` または `Xy`） |
| `categories` | ラベル |
| `series` | `values` には要素ごとに `states`（`ChartPointState` の `Value`、`Gap`、`Connect`）が対応します。解決済み系列は x 値の数値書式 `xNumberFormat`（Python は `x_number_format`）も持ちます（XY ドメイン以外では `null`、Python では `None` です） |
| `unresolved` | 解決できなかった参照 |

`getPreview` は `range`、`direction`、`headerRow`、`headerColumn`、`blanksAs`、`plotVisibleOnly`、`naAsBlank` を受け取るので、エディターは別のソース範囲を確定する前に、何がプロットされるかを表示できます。

## グラフの作成

`ws.addChart(options)` は範囲からグラフを作り、新しい `Chart` を返します（Python は `ws.add_chart(ChartInput(...))`）。`type` は `ChartPlotType` の `Bar`、`Line`、`Area`、`Pie`、`Doughnut`、`Scatter` のいずれかで、それ以外のプロットの種類は `StatusCode.InvalidArgument` で失敗します。縦棒グラフは `Bar` に `barDirection: ChartBarDirection.Column`（既定値）を指定したものです。

| オプション | 意味 |
| --- | --- |
| `type`、`range` | 必須です。`range` は `SheetRect` か A1 形式の範囲で、シート名のない範囲は受け取るシートで解決されます。 |
| `barDirection` | `ChartBarDirection` の `Column` または `Bar`。`Bar` 型にだけ指定でき、ほかの種類に明示すると `TypeError` です。 |
| `grouping` | `Clustered`、`Stacked`、`PercentStacked`、`Standard`。棒、折れ線、面に適用されます。 |
| `direction` | `Columns`、`Rows`、`Auto`（Excel に従う）。 |
| `headerRow`、`headerColumn` | 省略すると Excel の見出し判定に従います。 |
| `title` | 省略すると Excel の自動タイトル、`null` ならタイトルなしです。空の文字列は `StatusCode.InvalidArgument` で拒否されます。 |
| `legend` | `ChartLegendPosition`。既定は `Bottom` で、`null`（Python は `None`）なら凡例を付けません。 |
| `name`、`description`、`hidden`、`anchor` | `addPicture` と同じ `DrawingPlacementInput` のキーで、オプションの最上位に指定します。オブジェクト名と代替テキスト、表示状態、配置です。`anchor.kind` を省略すると 2 セルアンカーで、`widthEmu` または `heightEmu` が 0 なら Excel の既定サイズになります。 |

新しいグラフの系列キャッシュは、参照先のセルの値で埋められます。

<ChartDemo />

## グラフの編集

編集メソッドはいずれも、失敗すると `FormulonError` を投げ、値は返しません。ただし `addSeries` は新しい系列の `seriesId` を返します。すべて `Chart` ハンドルのメソッドです。

| メソッド | 編集する内容 |
| --- | --- |
| `setType(plot, type, { barDirection?, grouping? })` | プロットグループの種類を置き換え、各系列の参照、index、順序を保ちます。`type` は上記の作成できる種類のいずれかで、`barDirection` は `Bar` にだけ、`grouping` は棒、折れ線、面に適用されます。`getProperties().plots[plot]` はそのまま `type`、`barDirection`、`grouping` として渡せます。系列の色、線、データ要素の書式は Excel の種類変更規則に従います。 |
| `setTitle(title)` | タイトル文字列、削除を表す `null`、またはタイトルオブジェクトを受け取ります。 |
| `updateLegend(patch)` | `patch` は `{ position, overlay, hiddenEntries }` です。`hiddenEntries` は隠す凡例項目の `c:idx` で、グラフフィルターが隠す系列とは独立しています。省略したキーは値を保つため、`{ position: ChartLegendPosition.Right }` は `overlay` を変えません。凡例のないグラフでは、パッチから凡例を作り、省略したキーは Excel の既定（`Right`、`false`、`[]`）になります。どのキーにも `null` は渡せません。Python は `chart.update_legend(position=..., overlay=..., hidden_entries=...)` です。 |
| `setLegend(legend)` | 凡例を `ChartLegend` レコード（`getProperties().legend` が返すものなど）で置き換え、`null` なら削除します。Python は `chart.set_legend(None)` です。 |
| `updateAxis(axis, patch)` | `axis` は軸の ID か `{ kind, plot? }`（`ChartAxisKind`、プロットは既定で 0）です。表示、タイトル、`min`、`max`、`majorUnit`、`minorUnit`、`numberFormat`、`sourceLinked`、`majorGridlines`、`minorGridlines`、`position`（`ChartAxisPosition`）、`reversed`、`logBase`、`crosses` と `crossesAt`、`tickLabelPosition`（`ChartTickLabelPosition`）。 |
| `updateDisplay(patch)` | `blanksAs`（`BlanksAs` の `Zero`、`Gap`、`Span`）、`plotVisibleOnly`、`naAsBlank`。空白セルの扱い、非表示セルを除外するかどうか、`#N/A` を空白として描くかどうか。さらに `style`（グラフスタイル 1 から 48）と、`chartArea` と `plotArea`。後の 2 つは `{ fill?, line? }` で、その領域に固有の塗りと線にマージされます（[塗りと線](#paint)を参照）。 |
| `updateSeries(plot, seriesId, patch)` | 系列の参照、塗りつぶし、線、マーカー、スムージング、データラベル。 |
| `updatePoint(plot, seriesId, pointIndex, patch)` | データ要素 1 点の塗りつぶし、線、マーカーを、既存の設定にマージします。空のパッチは何も変えず、設定が空になったデータ要素は設定を失います。 |
| `setPoint(plot, seriesId, pointIndex, point)` | 設定を `ChartPoint` レコードで置き換え、`null` なら削除します。 |
| `updatePlot(plot, patch)` | `gapWidthPct`、`overlapPct`、`firstSliceAngleDeg`、`varyColors`、`holeSizePct`。 |
| `setFilter({ hiddenSeries?, hiddenCategories? })` | グラフフィルターを置き換えます。省略したリストは何も隠しません。`getProperties()` の `filter` はそのまま渡せます。 |
| `setSource({ range, direction, headerRow?, headerColumn? })` | 新しい範囲（`SheetRect`、またはグラフのシート上の A1 形式の範囲）から全系列を作り直します。グラフの種類と系列ごとの書式は index で引き継がれ、フィルターは解除されます。 |
| `addSeries(plot, patch)` | 系列を末尾に追加します。パッチには `values`（散布図では `y`）が必要です。 |
| `removeSeries(plot, seriesId)` | 系列を削除します。 |

### パッチの規則

パッチでは、`undefined` のフィールドは変更なしで、`null` は削除の形があるフィールドだけが削除を表します。

| パッチ | `null` で削除できるキー |
| --- | --- |
| 軸 | `title`、`min`、`max`、`majorUnit`、`minorUnit`、`numberFormat`、`logBase`、`tickLabelPosition` |
| 系列 | `name`、`categories`、`x`、`fill`、`line`、`marker`、`labels` |
| `updateDisplay` | `blanksAs`、`plotVisibleOnly`、`naAsBlank`、`style` |

プロットの `varyColors` や凡例の `overlay` など、ほかのキーに `null` を渡すと `TypeError` で、空のパッチは何も変えません。

Python ではパッチのフィールドがキーワード専用引数（`chart.update_plot(0, gap_width_pct=80)`）で、既定値の `UNCHANGED` は変更なしです。`None` は `null` と同じキーだけを削除し、ほかのキーでは `TypeError` になります。削除できるキーを持たない `update_plot` は、どの引数でも `None` を受け付けません。`fill` のような入れ子のフィールドは `TypedDict` で、同じ規則に従います。

`chartArea` と `plotArea` 自体は `null` を受け付けず、その `fill` や `line` に `null` を渡すとその塗りや線を削除します。プロットの種類にないフィールドは拒否されます。`holeSizePct`（10 から 90）はドーナツのプロットにだけ指定できます。

軸については次のとおりです。

- 範囲の端を `null` にすると自動になります。
- `logBase` を `null` にすると線形軸に戻ります。
- `crosses: ChartAxisCrosses.At` のときに `crossesAt` が読まれます。
- `tickLabelPosition` は `ChartTickLabelPosition`（`NextTo`、`High`、`Low`、`None`）で、`null` で既定に戻ります。

軸、タイトル、ラベルの色は、入力では `'#RRGGBB'` 文字列か `Color` オブジェクトで、読み戻すと `Color` オブジェクト（`argb` は `0xAARRGGBB`）になり、色がなければ `null` です。塗りと線の色は[塗りと線](#paint)で説明します。

### タイトルとマーカー

`setTitle` は文字列、`null`、`{ kind, text?, formula? }`（Python は `ChartTitle`）を受け取ります。`ChartTitleKind.Auto` を指定すると Excel の自動タイトルに戻ります。`updateAxis` の `title` パッチにも同じタイトルオブジェクトを指定できます。マーカー記号には `x`、`star`、`plus`、`dot`、`dash` があります。`picture` マーカーは読み取れますが、マーカーパッチから設定できません。

### 系列の参照

系列の `name`、`categories`、`x` に `null` を渡すと、その参照を削除します。空の文字列は、どの系列の参照でも `StatusCode.InvalidArgument` で拒否されます。

## 塗りと線 {#paint}

塗りは `ChartFill`（`color`、`transparencyPct`、`none`、`other`）、線は `ChartLine` で、線はさらに `widthPt`、`dash`、`headEnd`、`tailEnd` を持ちます。系列、データ要素、マーカー、グラフエリアとプロットエリア、[図形](/ja/workbook/shapes-sparklines#drawing-shapes)は、この 2 つのレコードを共通で使います。`none` は明示的な塗りなし・線なしです。`other` はグラデーション、パターン、画像など、レコードで表現できない塗りを示し、読み取り専用で、保存しても保たれます。

`color` は `DrawingColor` として読みます。

| フィールド | 意味 |
| --- | --- |
| `base` | ファイルが指定する色。種類が `Rgb` か `Theme` の `Color` です。 |
| `transforms` | DrawingML の色変換を文書の順に並べたもので、それぞれ `{ name, value }` です。`lumMod`、`lumOff`、`shade`、`tint`、`satMod`、`alpha` などがあり、`value` は要素ごとの単位（多くは 1000 分の 1 パーセント）で、値を持たない要素では `null` です。 |
| `resolved` | 変換を適用したあと Excel が描く不透明な色です。エンジンが扱わない変換や、値を持たない変換があるときは `null` です。 |
| `resolvedTransparencyPct` | Excel が描く透明度（パーセント）です。`alpha`、`alphaMod`、`alphaOff` の変換を書かれた順に適用します。`alpha` は不透明度を設定し、`alphaMod` は掛け、`alphaOff` は足し、それぞれ不透明から完全な透明までの範囲に収めます。これらの変換がなければ `0` で、`null` になるのは `resolved` が `null` のときだけです。透明度の変換は `resolved` を変えません。 |

入力の `color` には次を渡せます。

- `'#RRGGBB'` か `'#AARRGGBB'` の文字列
- `Rgb` または `Theme` の `Color`
- `{ base, transforms? }`（`transforms` は `{ name, value? }` の配列）

インデックス色と自動色は拒否されます。読み戻した `DrawingColor` もそのまま入力に渡せ、`resolved` の 2 つのフィールドは無視されます。

`tint` が 0 でない `Theme` の色は `lumMod` と `lumOff` の変換の省略形で、読み戻すとその 2 つの変換になり、ほかの変換と一緒には指定できません。`transparencyPct` と並べて `alpha` 変換を書く場合は同じ不透明度でなければならず、違えば `StatusCode.InvalidArgument` で失敗します。

1 つの色に指定できる変換は 64 個までで、超えると `StatusCode.SecurityResourceLimit` です。変換の名前は英字で始まり英数字が続く 32 文字以内です。

`dash` は `ChartLineDash` で、`Solid`、`Dash`、`Dot`、`DashDot`、`SysDot`、`SysDash`、`LgDash`、`LgDashDot`、`LgDashDotDot`、`SysDashDot`、`SysDashDotDot` があり、ユーザー定義の破線は読み取り時に `Other` になります。

`headEnd` と `tailEnd` は線の始点と終点の飾りで、それぞれ `{ type, width, length }` です。`type` は `ChartLineEndType`（`None`、`Triangle`、`Stealth`、`Diamond`、`Oval`、`Arrow`）、`width` と `length` は `ChartLineEndSize`（`Small`、`Medium`、`Large`）で、指定がなければ `null` になり、Excel は中サイズで描きます。パッチは端の飾りを丸ごと置き換えるので、省略したサイズは残りません。`null` を渡すと飾りを削除します。Excel が端の飾りを描くのは、線、コネクタ、円弧のような開いた図形だけです。

Python ではフィールド名が `transparency_pct`、`width_pt`、`head_end`、`tail_end`、`resolved_transparency_pct` になり、変換付きの色は `DrawingColorInput(base, transforms)` と `ColorTransform(name, value)` で渡します。C では色は `fm_chart_fill_t` と `fm_chart_line_t` の中の `fm_drawing_color_t` です。

## 保存と構造の変更

保存時には、系列キャッシュがその時点で保持しているセル値から更新されます。保存で再計算が行われることはないため、手動計算のブックには、現在キャッシュしている値が書き込まれます。

行や列の挿入・削除、シート名の変更、シートの削除では、数式と同様にグラフ内の参照も書き換えられます。
