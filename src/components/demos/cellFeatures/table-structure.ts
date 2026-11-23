import { getEngine } from '../engine'
import type { CellFeatureScenario } from './types'

const TABLE = 'Sales'

const scenario: CellFeatureScenario = {
  tab: 'insert',
  height: 300,
  seed: (wb) => {
    const ws = wb.sheet(0)
    ws.setValues('A1', [
      ['Region', 'Sales'],
      ['East', 120],
      ['West', 90],
      ['North', 75]
    ])
    // Wide enough for the header text next to its filter button.
    ws.setColumnWidth('A:B', 14)
    ws.setColumnWidth('D:D', 18)
    ws.addTable({ range: 'A1:B4', name: TABLE })
    ws.setValue('D1', 'Sum of Sales')
    ws.setFormula('D2', `=SUM(${TABLE}[Sales])`)
    wb.recalc()
  },
  play: [
    {
      range: 'A1',
      run: ({ wb }) => {
        wb.table(TABLE).update({ totalsRow: true })
        wb.recalc()
      }
    },
    {
      range: 'A3:B3',
      run: async ({ wb }) => {
        const { CellShift } = (await getEngine()).formulon
        wb.sheet(0).insertCells('A3:B3', CellShift.Down)
        wb.recalc()
      }
    },
    {
      range: 'A3',
      run: ({ instance }) => {
        instance.applyChanges(
          [
            { at: 'A3', input: 'South' },
            { at: 'B3', input: '200' }
          ],
          { history: 'record' }
        )
      }
    },
    {
      range: 'A1',
      run: ({ wb }) => {
        wb.table(TABLE).update({ totalsRow: false })
        wb.recalc()
      }
    }
  ],
  copy: {
    en: {
      title: 'Change a table row by row',
      body: 'A1:B4 is the table Sales, and D2 sums it with =SUM(Sales[Sales]). The reference follows the table as rows come and go.',
      steps: [
        'On Table Design, turn on Total Row. The table grows by one row.',
        'Select a data row such as row 3 and choose Insert Table Row Above.',
        'Type a region and a sales figure in the new row. D2 includes it.',
        'Turn Total Row off again. D2 keeps summing the data rows.'
      ]
    },
    ja: {
      title: 'テーブルの行を増減する',
      body: 'A1:B4 はテーブル Sales で、D2 が =SUM(Sales[Sales]) で合計しています。行が増減しても、参照はテーブルに追従します。',
      steps: [
        'テーブル デザインで集計行をオンにします。テーブルが 1 行広がります。',
        '3 行目などのデータ行を選び、テーブルの行を上に挿入します。',
        '新しい行に地域と売上を入力します。D2 の合計に加わります。',
        '集計行をもう一度オフにします。D2 はデータ行の合計を保ちます。'
      ]
    }
  }
}

export default scenario
