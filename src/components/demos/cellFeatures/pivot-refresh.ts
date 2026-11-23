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
      run: ({ wb }) => {
        wb.sheet('Sheet1').setValue('C2', 500)
        wb.recalc()
      }
    },
    {
      control: 'pivotRefresh',
      range: 'Sheet2!A3',
      run: ({ wb }) => {
        wb.listPivotCaches()[0]?.refresh()
        wb.recalc()
      }
    }
  ],
  copy: {
    en: {
      title: 'Refresh a PivotTable after the source changes',
      body: 'A1:C7 holds sales by region and product. A PivotTable reads a copy of that range, the pivot cache, so editing the source does not change the report until the cache is refreshed.',
      steps: [
        'Select A1:C7, then choose Insert > PivotTable and press OK. The report lists the total sales for each region.',
        'On Sheet1, change C2 from 120 to 500. The PivotTable still shows the old East total, because the cache has not been read again.',
        'Select a cell in the PivotTable and choose PivotTable Analyze > Refresh. The cache is rebuilt from A1:C7 and East now totals 580.'
      ]
    },
    ja: {
      title: '元データの変更後にピボットテーブルを更新する',
      body: 'A1:C7 に地域と商品ごとの売上があります。ピボットテーブルはこの範囲のコピーであるピボットキャッシュを読むため、元データを編集しても、キャッシュを更新するまでレポートは変わりません。',
      steps: [
        'A1:C7 を選択し、挿入 → ピボットテーブルを選んで OK を押します。地域ごとの売上合計がレポートに並びます。',
        'Sheet1 の C2 を 120 から 500 に書き換えます。キャッシュはまだ読み直されていないため、ピボットテーブルの East の合計は変わりません。',
        'ピボットテーブルのセルを選択し、ピボットテーブル分析 → 更新を選びます。キャッシュが A1:C7 から作り直され、East の合計は 580 になります。'
      ]
    }
  }
}

export default scenario
