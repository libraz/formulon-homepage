import { getEngine } from '../engine'
import type { SheetFigure } from './types'

const figure: SheetFigure = {
  height: 150,
  seed: async (wb) => {
    const { PivotAggregation, PivotAxis } = (await getEngine()).formulon
    const ws = wb.sheet(0)
    ws.setValues('A1', [
      ['Region', 'Sales'],
      ['East', 10],
      ['West', 30]
    ])
    ws.setColumnWidth('D:E', 16)
    const cache = wb.addPivotCache()
    cache.setWorksheetSource({ range: 'Sheet1!A1:B3' })
    cache.refresh()
    const pivot = ws.addPivot({ name: 'SalesSummary', cacheId: cache.cacheId, anchor: 'D1' })
    pivot.setFieldAxis('Region', PivotAxis.Row)
    pivot.setFieldAxis('Sales', PivotAxis.Value)
    pivot.addDataField({
      name: 'Sum of Sales',
      fieldIndex: 'Sales',
      aggregation: PivotAggregation.Sum
    })
    wb.recalc()
  },
  copy: {
    en: {
      title: 'The areas of a projected pivot report',
      body: 'A1:B3 is the source. The pivot anchored at D1 covers D1:E4. Row 1 holds the Header cells (Row Labels and the data-field caption), D2:D3 the RowLabel cells, E2:E3 the Data cells, and row 4 the GrandTotal cells. Each area is a PivotCellKind, and every cell here has a null expansion: the row labels are innermost-field labels, so no expand button is drawn.'
    },
    ja: {
      title: '投影されたピボットレポートの領域',
      body: 'A1:B3 が元データです。D1 を起点とするピボットは D1:E4 に及びます。1 行目は Header のセル（行ラベルとデータフィールドの見出し）、D2:D3 は RowLabel、E2:E3 は Data、4 行目は GrandTotal のセルです。各領域は PivotCellKind の値で、この図のセルはすべて expansion が null です。行ラベルは最も内側のフィールドのラベルなので、展開ボタンは描かれません。'
    }
  }
}

export default figure
