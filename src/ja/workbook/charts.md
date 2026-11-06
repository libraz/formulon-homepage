---
description: Excel の .xlsx・.xlsb に含まれるグラフを読み取り、セル範囲から作成・編集し、系列を現在のセル値に解決する方法です。描画は行いません。
---

# グラフ

このページではエンジンが扱うグラフのデータを説明します。ブラウザ上でグラフを描画・編集する場合は、[formulon-cell のグラフガイドとデモ](/ja/cell/charts) を参照してください。

グラフはシート上の描画オブジェクトです。Formulon は Excel が保存したワークブックからグラフを読み込み、セル範囲から新しいグラフを作成し、型付きのプロパティを編集し、現在のセル値に対して系列を解決できます。グラフの描画は行いません。ビューア、編集 UI、グラフが何をプロットしているかを知りたいスクリプトのために、データと構造を扱う API を提供します。

Excel が保存した `.xlsx` と `.xlsb` のグラフは型付きで読み取れます。XLSX のグラフは編集にも対応します。ワークブックを保存すると、グラフ定義を編集していなくても、系列キャッシュはその時点で保持しているセル値から更新されます。

`.xlsb` から読み込んだワークブックでは、グラフの読み取りはできますが編集はできません。`addChart` と各編集メソッドは `StatusCode.IoDrawingUnparseable` を投げます。XLSB から保持された画像の描画と同じ扱いです。拡張グラフ形式（`isChartex`）のグラフは読み取り専用で、ピボットグラフで編集できるのは、タイトルや書式など系列の構成を変えない操作に限られます。

## グラフの指定方法

グラフは、それを持つ `Sheet` ハンドル上の `objectId` で指定します。`ws.listDrawingObjects()` はアンカー付きのオブジェクトをすべて返し、種別が `DrawingObjectKind.Chart` のものがグラフです。その `objectId` を各グラフメソッドに渡します。`ws.addChart` は新しいグラフの ID を返します。

グラフの移動、サイズ変更、重なり順の変更、スナップショット、削除には、画像と共通の描画メソッド `setDrawingAnchor`、`setDrawingZOrder`、`snapshotDrawing`、`restoreDrawing`、`removeDrawingObject` を使います。詳しくは[コメントと画像](/ja/workbook/comments-images#drawing-anchors)を参照してください。

グラフの内部では、プロットグループを `plots` のインデックス、系列を `index`（`c:idx` の値。編集しても変わりません）、軸を `id` で指定します。

## グラフの読み取り

| メソッド | 戻り値 |
| --- | --- |
| `ws.getChart(objectId)` | 型付きの `Chart`。そのグラフがなければ `null` |
| `ws.getChartData(objectId)` | `ChartData`。現在のセル値に対して解決した系列。存在しないグラフでは `StatusCode.NotFound` の `FormulonError` を投げます。`getChartPreview` と `removeDrawingObject` も、存在しない id で同じです |
| `ws.getChartPreview(objectId, overrides)` | `ChartData`。`overrides` を適用したものとして解決した結果。ワークブックは変更されません |

`chart` には、名前、説明、タイトル、凡例、`blanksAs`、`plotVisibleOnly`、`plots`、`axes`、非表示のカテゴリ、`source` が含まれます。`source` はすべての系列の元になった範囲、方向、見出しのフラグを記録し、系列が共通の範囲を持たない場合は `null` です。各プロットは種類、グループ化、系列ごとの参照、塗りつぶし、線、マーカー、データ要素、データラベルを持ちます。作成できる 7 種類以外のグラフ（レーダー、株価、サーフェスなど）も読み取れます。`ChartPlotType` はすべてのプロットグループを表し、`isChartex`、`isPivotChart`、`onChartsheet` で特殊な形式を判別できます。

`data` は Excel の規則で各系列を数値に解決したものです。`domain` は `category` または `xy` です。`categories` にラベルが入り、`series` の `values` には要素ごとに `states`（`ChartPointState` の `Value`、`Gap`、`Connect`）が対応します。解決できなかった参照は `unresolved` に並びます。解決済み系列は x 値の数値書式 `xFormatCode`（Python は `x_format_code`）も持ちます。`getChartPreview` は `source`、`direction`、`headerRow`、`headerColumn`、`blanksAs`、`plotVisibleOnly`、`naAsBlank` を受け取るので、エディターは別のソース範囲を確定する前に、何がプロットされるかを表示できます。

## グラフの作成

`ws.addChart(options)` は A1 形式の矩形からグラフを作り、新しい `objectId` を返します（Python は `ws.add_chart(kind, source, ...)`）。作成できる種類は `ChartInsertKind` の 7 つ、`Column`、`Bar`、`Line`、`Area`、`Pie`、`Scatter`、`Doughnut` です。

| オプション | 意味 |
| --- | --- |
| `kind`、`source` | 必須です。`source` はシート名付きでも、`sheet` 上の範囲でも構いません。 |
| `grouping` | `Clustered`、`Stacked`、`PercentStacked`、`Standard`。縦棒、横棒、折れ線、面に適用されます。 |
| `direction` | `Columns`、`Rows`、`Auto`（Excel に従う）。 |
| `headerRow`、`headerColumn` | 省略すると Excel の見出し判定に従います。 |
| `title` | 省略すると Excel の自動タイトルになります。空文字列ならタイトルなしです。 |
| `legend` | `ChartLegendPosition`。既定は `Bottom` で、`None` なら凡例を付けません。 |
| `placement` | `addImage` と同じ `ImageInsertInput` で、`name`、`description`（オブジェクト名と代替テキスト）、`anchor` を持ちます。既定は 2 セルアンカーで、`widthEmu` または `heightEmu` が 0 なら Excel の既定サイズになります。 |

新しいグラフの系列キャッシュは、参照先のセルの値で埋められます。

## グラフの編集

編集メソッドはいずれも、失敗すると `FormulonError` を投げ、値は返しません。ただし `addChartSeries` は新しい系列の `index` を返します。すべて `Sheet` ハンドルのメソッドです。

| メソッド | 編集する内容 |
| --- | --- |
| `setChartType(objectId, plot, kind, grouping?)` | プロットグループの種類を置き換え、各系列の参照、index、順序を保ちます。系列の色、線、データ要素の書式は Excel の種類変更規則に従います。 |
| `setChartTitle(objectId, title)` | タイトル文字列、削除を表す `null`、またはタイトルオブジェクトを受け取ります。 |
| `setChartLegend(objectId, patch)` | `patch` は `{ position, overlay, hiddenSeries }` です。省略したキーは値を保つため、`{ position: ChartLegendPosition.Right }` は `overlay` を変えません。`null` で凡例を削除します。凡例のないグラフでは、パッチから凡例を作り、省略したキーは Excel の既定（`Right`、`false`、`[]`）になります。`position` と `hiddenSeries` に `null` は渡せません。Python は `set_chart_legend(object_id, position=..., overlay=...)` と `set_chart_legend(object_id, None)` です。 |
| `setChartAxis(objectId, axisId, patch)` | 表示、タイトル、`min`、`max`、`majorUnit`、`numberFormat`、`majorGridlines`、`reversed`、`logBase`、`crosses` と `crossesAt`、`tickLabelPosition`。 |
| `setChartDisplay(objectId, patch)` | `blanksAs`、`plotVisibleOnly`、`naAsBlank`。空白セルの扱い、非表示セルを除外するかどうか、`#N/A` を空白として描くかどうか。 |
| `setChartSeries(objectId, plot, seriesIndex, patch)` | 系列の参照、塗りつぶし、線、マーカー、スムージング、データラベル。 |
| `setChartPoint(objectId, plot, seriesIndex, pointIndex, patch)` | データ要素 1 点の塗りつぶし、線、マーカー。`null` で書式を消します。 |
| `setChartPlot(objectId, plot, patch)` | `gapWidth`、`overlap`、`firstSliceAngle`、`varyColors`、`holeSize`。 |
| `setChartFilter(objectId, hiddenSeries, hiddenCategories)` | グラフフィルターを置き換えます。 |
| `setChartSource(objectId, { source, direction, headerRow?, headerColumn? })` | 新しい範囲から全系列を作り直します。グラフの種類と系列ごとの書式は index で引き継がれ、フィルターは解除されます。 |
| `addChartSeries(objectId, plot, patch)` | 系列を末尾に追加します。パッチには `values`（散布図では `y`）が必要です。 |
| `removeChartSeries(objectId, plot, seriesIndex)` | 系列を削除します。 |

パッチでは、`undefined` のフィールドは変更なし、`null` は削除を表します。Python ではパッチのフィールドがキーワード専用引数（`ws.set_chart_plot(object_id, 0, gap_width=80)`）で、既定値の `UNCHANGED` は変更なし、`None` は削除です。`fill` のような入れ子のフィールドは `TypedDict` で、同じ規則に従います。プロットの種類にないフィールドは拒否されます。`holeSize`（10 から 90）はドーナツのプロットにだけ指定できます。軸では、`logBase` を `null` にすると線形軸に戻り、`crosses: ChartAxisCrosses.At` のときに `crossesAt` が読まれます。`tickLabelPosition` は `nextTo`、`low`、`high`、`none` のいずれかで、`null` で既定に戻ります。色は ARGB の整数（`0xAARRGGBB`）です。

`setChartTitle` は文字列、`null`、`{ kind, text?, formula? }`（Python は `ChartTitle`）を受け取ります。`ChartTitleKind.Auto` を指定すると Excel の自動タイトルに戻ります。`setChartAxis` の `title` パッチにも同じタイトルオブジェクトを指定できます。マーカー記号には `x`、`star`、`plus`、`dot`、`dash` があります。`picture` マーカーは読み取れますが、マーカーパッチから設定できません。

系列の `name`、`categories`、`x` に空文字列を渡すとその参照を削除します。`values`、`y`、`size` に空文字列を渡すと拒否されます。

## 保存と構造の変更

保存時には、系列キャッシュがその時点で保持しているセル値から更新されます。保存で再計算が行われることはないため、手動計算のブックには、現在キャッシュしている値が書き込まれます。

行や列の挿入・削除、シート名の変更、シートの削除では、数式と同様にグラフ内の参照も書き換えられます。

## 例

小さな表を作り、縦棒グラフを挿入して書式を変え、解決済みのデータを読み戻します。

::: code-group

```js [JavaScript]
import createFormulon, { ChartInsertKind, ChartLegendPosition } from '@libraz/formulon'

const formulon = await createFormulon()
using wb = formulon.Workbook.createDefault()
const ws = wb.sheet(0)
const rows = [['Quarter', 'Sales'], ['Q1', 120], ['Q2', 150], ['Q3', 90], ['Q4', 180]]
ws.setValues('A1', rows)

const objectId = ws.addChart({
  kind: ChartInsertKind.Column,
  source: 'A1:B5',
  title: 'Sales by quarter',
  legend: ChartLegendPosition.Right,
  placement: { anchor: { row: 6, col: 0 } },
})

const chart = ws.getChart(objectId)
const seriesIdx = chart.plots[0].series[0].index
ws.setChartSeries(objectId, 0, seriesIdx, { fill: { color: 0xff2f6fed } })
ws.setChartAxis(objectId, chart.axes[1].id, { title: 'Units', min: 0 })
ws.setChartPlot(objectId, 0, { gapWidth: 80 })

const data = ws.getChartData(objectId)
console.log(data.categories.labels, Array.from(data.series[0].values)) // [ 'Q1', 'Q2', 'Q3', 'Q4' ] [ 120, 150, 90, 180 ]
```

```python [Python]
from formulon import ChartInsertKind, ChartLegendPosition, Workbook

rows = [['Quarter', 'Sales'], ['Q1', 120], ['Q2', 150], ['Q3', 90], ['Q4', 180]]
with Workbook.create_default() as wb:
    ws = wb[0]
    ws.set_values('A1', rows)

    object_id = ws.add_chart(
        ChartInsertKind.COLUMN, 'A1:B5',
        title='Sales by quarter', legend=ChartLegendPosition.RIGHT, row=6, col=0,
    )

    chart = ws.get_chart(object_id)
    series_idx = chart.plots[0].series[0].index
    ws.set_chart_series(object_id, 0, series_idx, fill={'color': 0xFF2F6FED})
    ws.set_chart_axis(object_id, chart.axes[1].id, title='Units', min=0)
    ws.set_chart_plot(object_id, 0, gap_width=80)

    data = ws.get_chart_data(object_id)
    print(data.categories.labels, data.series[0].values)  # ['Q1', 'Q2', 'Q3', 'Q4'] [120.0, 150.0, 90.0, 180.0]
```

:::

C の呼び出しは `fm_sheet_add_chart`、`fm_sheet_get_chart`、`fm_sheet_get_chart_data`、`fm_sheet_get_chart_preview`、`fm_sheet_set_chart_type`、`fm_sheet_set_chart_title`、`fm_sheet_set_chart_legend`、`fm_sheet_set_chart_axis`、`fm_sheet_set_chart_display`、`fm_sheet_set_chart_series`、`fm_sheet_set_chart_point`、`fm_sheet_set_chart_plot`、`fm_sheet_set_chart_filter`、`fm_sheet_set_chart_source`、`fm_sheet_add_chart_series`、`fm_sheet_remove_chart_series` です。WASM と Native Node は対応する camelCase、Python は snake_case のメソッドを使います。
