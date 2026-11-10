---
description: エンジンの API から独自の UI にシートを描画する手順です。表示文字列、有効な書式、列幅と行の高さ、セルの結合、ウィンドウ枠の固定、描画アンカーを扱います。
---

# 独自の UI でシートを描画する

キャンバス、テーブル、ターミナルなどにグリッドを自分で描画し、Excel と同じ文字列、書式、配置が必要なときの手順です。ここで使う呼び出しはすべてワークブックを読むだけで、何も変更しません。これらの呼び出しの上に作ったグリッドコンポーネントとして [formulon-cell](/ja/cell/) があります。モデルの説明は [表示、ジオメトリ、ページ分割](/ja/workbook/presentation) に、呼び出しは WASM API の [表示テキスト](/ja/api/wasm#display)、[スタイル](/ja/api/wasm#styles)、[行、列、ジオメトリ](/ja/api/wasm#rows-columns)、[セルの結合](/ja/api/wasm#merges)、[シートの表示と保護](/ja/api/wasm#view) にあります。

## 表示範囲のセルを読む

`getCellsInRange(range, { limit })` は、範囲内の値があるセルを 1 ページずつ返します。そのため表示範囲の処理量は、面積ではなく空でないセルの数で決まります。`nextCursor` が `null` になるまで、`cursor: nextCursor` を渡して次のページを読みます。`getDisplayText(cell)` は、セルの表示形式とワークブックのプロファイルのもとで Excel が表示する文字列を返し、`displayStatus`（`DisplayStatus`）は表示形式で表せない値を報告します。

::: code-group

```js run [JavaScript]
import createFormulon from '@libraz/formulon'

const formulon = await createFormulon()
const wb = formulon.Workbook.createDefault()
try {
  const ws = wb.sheet(0)
  ws.setValues('A1', [['Region', 'Q1', 'Q2'], ['East', 1200.5, -300], ['West', 980, 450]])
  ws.updateCellFormat('B2:C3', { numberFormat: '#,##0.00;[Red](#,##0.00)' })

  const texts = []
  let cursor
  do {
    const page = ws.getCellsInRange('A1:C3', { cursor, limit: 4 })
    for (const cell of page.cells) texts.push(ws.getDisplayText(cell.row, cell.col).text)
    cursor = page.nextCursor ?? undefined
  } while (cursor !== undefined)

  console.log(texts.join(' | ')) // Region | Q1 | Q2 | East | 1,200.50 | (300.00) | West | 980.00 | 450.00
} finally {
  wb.dispose()
}
```

```python run [Python]
from formulon import Workbook

with Workbook.create_default() as wb:
    ws = wb[0]
    ws.set_values("A1", [["Region", "Q1", "Q2"], ["East", 1200.5, -300], ["West", 980, 450]])
    ws.update_cell_format("B2:C3", number_format="#,##0.00;[Red](#,##0.00)")

    texts = []
    cursor = None
    while True:
        page = ws.get_cells_in_range("A1:C3", cursor=cursor, limit=4)
        texts += [ws.get_display_text(c.row, c.col).text for c in page.cells]
        cursor = page.next_cursor
        if cursor is None:
            break

    print(" | ".join(texts))  # Region | Q1 | Q2 | East | 1,200.50 | (300.00) | West | 980.00 | 450.00
```

:::

表示文字列には色が含まれません。上の表示形式の `[Red]` は結果に何も反映されないので、負の数に色を付けるグリッドは表示形式から色を読み取る必要があります。また、表示文字列は列幅によって変わりません。列幅に収まらない数値を Excel が `####` と表示する処理は、描画する側で行います。

## 有効な書式を求める

セルは、自身の XF の書式を表示し、それがなければ行、列、シートの既定の順で書式を引き継ぎます。`getCellFormat(cell)` はこの有効な書式を、表示形式、フォント、塗りつぶし、罫線、配置、保護とともに返し、`source`（`EffectiveStyleSource`）はどの層から来たかを示します。`ws.ooxml.getEffectiveStyle(cell)` は、同じセルの色をテーマと濃淡を適用した ARGB で返します。描画にはこちらが必要です。

::: code-group

```js run [JavaScript]
import createFormulon, { EffectiveStyleSource, enumName } from '@libraz/formulon'

const formulon = await createFormulon()
const wb = formulon.Workbook.createDefault()
try {
  const ws = wb.sheet(0)
  ws.setValues('A1', [['Region', 'Q1'], ['East', 1200]])
  ws.updateCellFormat('A1:B1', { font: { bold: true, color: '#FFFFFF' }, fill: { foreground: '#2F6FED' } })
  ws.updateCellFormat('2:2', { fill: { foreground: '#FFF2CC' } })

  const header = ws.getCellFormat('A1')
  console.log(enumName(EffectiveStyleSource, header.source), header.font.bold) // Cell true
  console.log(enumName(EffectiveStyleSource, ws.getCellFormat('D2').source)) // Row

  const hex = (argb) => (argb & 0xffffff).toString(16).padStart(6, '0')
  const style = ws.ooxml.getEffectiveStyle('A1')
  console.log(hex(style.fontColor.argb), hex(style.fillForeground.argb)) // ffffff 2f6fed
  console.log(hex(ws.ooxml.getEffectiveStyle('D2').fillForeground.argb)) // fff2cc
} finally {
  wb.dispose()
}
```

```python run [Python]
from formulon import Workbook

with Workbook.create_default() as wb:
    ws = wb[0]
    ws.set_values("A1", [["Region", "Q1"], ["East", 1200]])
    ws.update_cell_format("A1:B1", font={"bold": True, "color": "#FFFFFF"}, fill={"foreground": "#2F6FED"})
    ws.update_cell_format("2:2", fill={"foreground": "#FFF2CC"})

    header = ws.get_cell_format("A1")
    print(header.source.name, header.font.bold)  # CELL True
    print(ws.get_cell_format("D2").source.name)  # ROW

    style = ws.ooxml.get_effective_style("A1")
    print(format(style.font_color.argb & 0xFFFFFF, "06x"), format(style.fill_foreground.argb & 0xFFFFFF, "06x"))  # ffffff 2f6fed
    print(format(ws.ooxml.get_effective_style("D2").fill_foreground.argb & 0xFFFFFF, "06x"))  # fff2cc
```

:::

条件付き書式は有効な書式に含まれません。表示範囲について `evaluateCfRange` で評価し、一致した結果をセルに重ねてください。手順は [条件付き書式を追加する](/ja/tasks/conditional-formats) にあります。

## 列と行を配置する

`getColumnWidthPt(col)` と `getRowHeightPt(row)` はポイント単位の大きさを返し、非表示の列や行では `0` です。`getCellRectPt(range)` は、セルや範囲の矩形をシートの左上からのポイント単位で返すので、大きさを自分で足し合わせなくてもセルを配置できます。列幅は、ワークブックの既定のフォントとプラットフォームに対する Excel の列幅モデルに従います。`GeometryMode.Print` を指定すると、画面の幅ではなくページ分割で使う幅を返します。

::: code-group

```js run [JavaScript]
import createFormulon from '@libraz/formulon'

const formulon = await createFormulon()
const wb = formulon.Workbook.createDefault()
try {
  const ws = wb.sheet(0)
  ws.setColumnWidth('A', 14)
  ws.setRowHeight('1', 24)
  ws.setColumnHidden('C', true)

  console.log(ws.getColumnWidthPt('A'), ws.getColumnWidthPt('B'), ws.getColumnWidthPt('C')) // 73.5 48 0
  console.log(ws.getRowHeightPt('1'), ws.getRowHeightPt('2').toFixed(2)) // 24 14.57
  console.log(JSON.stringify(ws.getCellRectPt('B2'))) // {"x":73.5,"y":24,"widthPt":48,"heightPt":14.571428571428571}
} finally {
  wb.dispose()
}
```

```python run [Python]
from formulon import Workbook

with Workbook.create_default() as wb:
    ws = wb[0]
    ws.set_column_width("A", 14)
    ws.set_row_height("1", 24)
    ws.set_column_hidden("C", True)

    print(ws.get_column_width_pt("A"), ws.get_column_width_pt("B"), ws.get_column_width_pt("C"))  # 73.5 48.0 0.0
    print(ws.get_row_height_pt("1"), f"{ws.get_row_height_pt('2'):.2f}")  # 24.0 14.57
    print(ws.get_cell_rect_pt("B2"))  # RectPt(x=73.5, y=24.0, width_pt=48.0, height_pt=14.571428571428571)
```

:::

`listColumnOverrides()` と `listRowOverrides()` は既定と異なる列と行だけを返すので、大きさの索引を自前で持つ描画処理に向いています。

## 結合したセルを描画する

結合範囲には、左上のセルの値と書式が範囲全体に表示されます。`getMergesInRange(range)` は、表示範囲にかかる結合を、範囲の外から始まるものも含めて返します。`getCellRectPt(merge)` で描画する矩形が得られます。

::: code-group

```js run [JavaScript]
import createFormulon from '@libraz/formulon'

const formulon = await createFormulon()
const wb = formulon.Workbook.createDefault()
try {
  const ws = wb.sheet(0)
  ws.setValue('A5', 'Total')
  ws.addMerge('A5:C5')

  const [merge] = ws.getMergesInRange('B1:D10')
  console.log(JSON.stringify(merge)) // {"firstRow":4,"firstCol":0,"lastRow":4,"lastCol":2}
  console.log(ws.getDisplayText(merge.firstRow, merge.firstCol).text) // Total
  console.log(ws.getCellRectPt(merge).widthPt) // 144
} finally {
  wb.dispose()
}
```

```python run [Python]
from formulon import Workbook

with Workbook.create_default() as wb:
    ws = wb[0]
    ws["A5"] = "Total"
    ws.add_merge("A5:C5")

    merge = ws.get_merges_in_range("B1:D10")[0]
    print(merge)  # CellRect(first_row=4, first_col=0, last_row=4, last_col=2)
    print(ws.get_display_text(merge.first_row, merge.first_col).text)  # Total
    print(ws.get_cell_rect_pt(merge).width_pt)  # 144.0
```

:::

## ウィンドウ枠の固定とそのほかの表示設定

`getView()` はシートの表示設定を返します。`freezeRows` と `freezeCols` は上端と左端で固定する行と列の数、`paneTopLeft` はスクロールする領域の最初のセルです。`showGridLines`、`showRowColumnHeaders`、`showZeros`、`zoomPct`、`rightToLeft` は、グリッドが従う表示の切り替えです。

::: code-group

```js run [JavaScript]
import createFormulon from '@libraz/formulon'

const formulon = await createFormulon()
const wb = formulon.Workbook.createDefault()
try {
  const ws = wb.sheet(0)
  ws.updateView({ freezeRows: 1, freezeCols: 1, showGridLines: false })

  const view = ws.getView()
  console.log(view.freezeRows, view.freezeCols) // 1 1
  console.log(JSON.stringify(view.paneTopLeft)) // {"row":1,"col":1}
  console.log(view.showGridLines, view.zoomPct, view.rightToLeft) // false 100 false
} finally {
  wb.dispose()
}
```

```python run [Python]
from formulon import Workbook

with Workbook.create_default() as wb:
    ws = wb[0]
    ws.update_view(freeze_rows=1, freeze_cols=1, show_grid_lines=False)

    view = ws.get_view()
    print(view.freeze_rows, view.freeze_cols)  # 1 1
    print(view.pane_top_left)  # CellAddress(row=1, col=1)
    print(view.show_grid_lines, view.zoom_pct, view.right_to_left)  # False 100 False
```

:::

## 画像、グラフ、図形を配置する

`listDrawings()` はシート上のすべての描画オブジェクトを、奥にあるものから重なり順に返します。各オブジェクトの `getDrawingProperties().anchor` は、セルを基準に位置を決めます。2 セルアンカーは `fromRow` / `fromCol` から `toRow` / `toCol` までで、それぞれ EMU 単位のオフセットを持ちます（1 ポイントは 12,700 EMU）。`getCellRectPt` でポイントに変換すると、オブジェクトはアンカーの行と列に合わせて移動し、伸び縮みします。

::: code-group

```js run [JavaScript]
import createFormulon, { AnchorKind, ChartPlotType } from '@libraz/formulon'

const formulon = await createFormulon()
const wb = formulon.Workbook.createDefault()
try {
  const ws = wb.sheet(0)
  ws.setValues('A1', [['Region', 'Q1'], ['East', 1200], ['West', 980]])
  ws.addChart({ type: ChartPlotType.Bar, range: 'A1:B3', anchor: { fromRow: 4, fromCol: 1, toRow: 14, toCol: 5 } })

  const EMU_PER_PT = 12700
  for (const drawing of ws.listDrawings()) {
    const a = drawing.getDrawingProperties().anchor
    if (a.kind !== AnchorKind.TwoCell) continue
    const from = ws.getCellRectPt({ firstRow: a.fromRow, firstCol: a.fromCol, lastRow: a.fromRow, lastCol: a.fromCol })
    const to = ws.getCellRectPt({ firstRow: a.toRow, firstCol: a.toCol, lastRow: a.toRow, lastCol: a.toCol })
    const left = from.x + a.fromColOffsetEmu / EMU_PER_PT
    const top = from.y + a.fromRowOffsetEmu / EMU_PER_PT
    const right = to.x + a.toColOffsetEmu / EMU_PER_PT
    const bottom = to.y + a.toRowOffsetEmu / EMU_PER_PT
    console.log(drawing.name, left, top.toFixed(1), right - left, (bottom - top).toFixed(1)) // Chart 1 48 58.3 192 145.7
  }
} finally {
  wb.dispose()
}
```

```python run [Python]
from formulon import AnchorKind, CellRect, ChartInput, ChartPlotType, DrawingAnchorInput, Workbook

EMU_PER_PT = 12700

with Workbook.create_default() as wb:
    ws = wb[0]
    ws.set_values("A1", [["Region", "Q1"], ["East", 1200], ["West", 980]])
    ws.add_chart(ChartInput(
        type=ChartPlotType.BAR, range="A1:B3",
        anchor=DrawingAnchorInput(from_row=4, from_col=1, to_row=14, to_col=5),
    ))

    drawing = ws.list_drawings()[0]
    a = drawing.get_drawing_properties().anchor
    assert a.kind == AnchorKind.TWO_CELL
    start = ws.get_cell_rect_pt(CellRect(a.from_row, a.from_col, a.from_row, a.from_col))
    end = ws.get_cell_rect_pt(CellRect(a.to_row, a.to_col, a.to_row, a.to_col))
    left = start.x + a.from_col_offset_emu / EMU_PER_PT
    top = start.y + a.from_row_offset_emu / EMU_PER_PT
    right = end.x + a.to_col_offset_emu / EMU_PER_PT
    bottom = end.y + a.to_row_offset_emu / EMU_PER_PT
    print(drawing.name, left, f"{top:.1f}", right - left, f"{bottom - top:.1f}")  # Chart 1 48.0 58.3 192.0 145.7
```

:::

1 セルアンカー（`AnchorKind.OneCell`）は `from` の角と固定の `widthEmu` / `heightEmu` を持ち、絶対アンカーは位置と大きさが固定です。グラフの内容は `chart.getData()`（[グラフを作成して編集する](/ja/tasks/charts)）から、画像のバイト列は `picture.getProperties()` から取得します。
