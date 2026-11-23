import { getEngine } from '../engine'
import type { CellFeatureScenario } from './types'

const PIVOT = 'SalesSummary'

const scenario: CellFeatureScenario = {
  tab: 'insert',
  height: 420,
  seed: (wb) => {
    const ws = wb.sheet(0)
    ws.setValues('A1', [
      ['Region', 'Product', 'Sales'],
      ['East', 'Widget', 120],
      ['East', 'Gadget', 80],
      ['West', 'Widget', 150],
      ['West', 'Gadget', 95],
      ['North', 'Widget', 60],
      ['North', 'Gadget', 110]
    ])
    wb.recalc()
  },
  play: [
    {
      control: 'pivotTableInsert',
      range: 'A1:C7',
      run: async ({ instance, wb }) => {
        const { PivotAggregation, PivotAxis } = (await getEngine()).formulon
        const cache = wb.addPivotCache()
        cache.setWorksheetSource({ range: 'Sheet1!A1:C7' })
        cache.refresh()
        const report = wb.addSheet('Sheet2')
        const pivot = report.addPivot({ name: PIVOT, cacheId: cache.cacheId, anchor: 'A3' })
        pivot.setFieldAxis('Region', PivotAxis.Row)
        pivot.setFieldAxis('Sales', PivotAxis.Value)
        pivot.addDataField({
          name: 'Sum of Sales',
          fieldIndex: 'Sales',
          aggregation: PivotAggregation.Sum
        })
        instance.selection.set('Sheet2!A3')
      }
    },
    {
      run: async ({ wb }) => {
        const { PivotAxis } = (await getEngine()).formulon
        wb.sheet('Sheet2').pivot(PIVOT).setFieldAxis('Product', PivotAxis.Row)
      }
    },
    {
      run: ({ wb }) => {
        wb.sheet('Sheet2').pivot(PIVOT).setFieldAxis('Region', null)
      }
    }
  ],
  copy: {
    en: {
      title: 'Insert a PivotTable',
      body: 'A1:C7 holds sales by region and product. A PivotTable summarises it by the fields you choose.',
      steps: [
        'Select A1:C7, then choose Insert > PivotTable and press OK. The report appears with Region in Rows and Sales in Values.',
        'In the PivotTable Fields pane, tick Product to break the totals down.',
        'Clear Region to see the totals by product only.'
      ]
    },
    ja: {
      title: 'ピボットテーブルを挿入する',
      body: 'A1:C7 に地域と商品ごとの売上があります。ピボットテーブルは、選んだフィールドでこの表を集計します。',
      steps: [
        'A1:C7 を選択し、挿入 → ピボットテーブルを選んで OK を押します。Region が行、Sales が値に入ったレポートが現れます。',
        'ピボットテーブルのフィールドで Product にチェックを入れると、合計が内訳に分かれます。',
        'Region のチェックを外すと、Product ごとの合計だけになります。'
      ]
    }
  }
}

export default scenario
