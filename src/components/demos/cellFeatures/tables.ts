import { getEngine } from '../engine'
import type { CellFeatureScenario } from './types'

const TABLE = 'SalesTable'
const RANGE = 'A1:C6'

const scenario: CellFeatureScenario = {
  tab: 'insert',
  height: 300,
  seed: (wb) => {
    const ws = wb.sheet(0)
    ws.setValues('A1', [
      ['Region', 'Product', 'Sales'],
      ['East', 'Widget', 120],
      ['East', 'Gadget', 80],
      ['West', 'Widget', 150],
      ['West', 'Gadget', 95],
      ['North', 'Widget', 60]
    ])
    wb.recalc()
  },
  play: [
    {
      control: 'formatTableInsert',
      range: RANGE,
      run: ({ instance, wb }) => {
        wb.sheet(0).addTable({ range: RANGE, name: TABLE })
        instance.selection.set('A1')
      }
    },
    {
      run: async ({ wb }) => {
        const { FilterKind } = (await getEngine()).formulon
        const table = wb.table(TABLE)
        table.setAutoFilter({
          range: RANGE,
          columns: [{ columnOffset: 0, kind: FilterKind.Values, values: ['West', 'North'] }]
        })
        table.applyAutoFilter()
        wb.recalc()
      }
    },
    {
      run: ({ wb }) => {
        wb.table(TABLE).update({ totalsRow: true })
      }
    }
  ],
  copy: {
    en: {
      title: 'Turn a range into a table',
      body: 'A1:C6 is a plain range of sales rows. A table adds filter buttons, banded rows and an optional total row.',
      steps: [
        'Select A1:C6, then choose Insert > Table and confirm the range.',
        'Open the filter button on Region and keep only West and North.',
        'On Table Design, turn on Total Row.'
      ]
    },
    ja: {
      title: '範囲をテーブルにする',
      body: 'A1:C6 は売上の行が並んだ通常の範囲です。テーブルにすると、フィルターボタン、縞模様の行、集計行を使えます。',
      steps: [
        'A1:C6 を選択し、挿入 → テーブルを選んで範囲を確認します。',
        'Region のフィルターボタンを開き、West と North だけを残します。',
        'テーブル デザインで集計行をオンにします。'
      ]
    }
  }
}

export default scenario
