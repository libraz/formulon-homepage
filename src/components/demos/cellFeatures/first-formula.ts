import type { CellFeatureScenario } from './types'

const scenario: CellFeatureScenario = {
  tab: 'formulas',
  height: 320,
  seed: (wb) => {
    const ws = wb.sheet(0)
    ws.setColumnWidth('A', 24)
    ws.setValues('A1', [
      ['Q1 sales', 120],
      ['Q2 sales', 150],
      ['Q3 sales', 90],
      ['Product', 'formulon'],
      ['Q1 + Q2', null],
      ['Year to date', null],
      ['Product in capitals', null],
      ['Days in February 2026', null]
    ])
    wb.recalc()
  },
  copy: {
    en: {
      title: 'Type your first formulas',
      body: 'A1:B4 holds three quarterly figures and a product name. Type a formula into column B and the cell shows its value, while the formula bar keeps the formula.',
      steps: [
        'Select B5, type =B1+B2 and press Enter. The cell shows 270.',
        'Select B6, type =SUM(B1:B3) and press Enter. The cell shows 360.',
        'Select B7, type =UPPER(B4) and press Enter. The cell shows FORMULON.',
        'Select B8, type =DAY(EOMONTH(DATE(2026,2,1),0)) and press Enter. The cell shows 28, the last day of February.',
        'Select B6 again. The cell shows 360, and the formula bar shows =SUM(B1:B3).'
      ]
    },
    ja: {
      title: '最初の数式を入力する',
      body: 'A1:B4 に 3 つの四半期の数値と製品名があります。B 列に数式を入力すると、セルには計算結果が、数式バーには数式が表示されます。',
      steps: [
        'B5 を選択して =B1+B2 と入力し、Enter を押します。セルには 270 が表示されます。',
        'B6 を選択して =SUM(B1:B3) と入力し、Enter を押します。セルには 360 が表示されます。',
        'B7 を選択して =UPPER(B4) と入力し、Enter を押します。セルには FORMULON が表示されます。',
        'B8 を選択して =DAY(EOMONTH(DATE(2026,2,1),0)) と入力し、Enter を押します。セルには 2 月の末日である 28 が表示されます。',
        'もう一度 B6 を選択します。セルには 360 が、数式バーには =SUM(B1:B3) が表示されます。'
      ]
    }
  },
  play: [
    {
      range: 'B5',
      run: ({ instance }) => {
        instance.applyChanges([{ at: 'B5', input: '=B1+B2' }], { history: 'record' })
      }
    },
    {
      range: 'B6',
      run: ({ instance }) => {
        instance.applyChanges([{ at: 'B6', input: '=SUM(B1:B3)' }], { history: 'record' })
      }
    },
    {
      range: 'B7',
      run: ({ instance }) => {
        instance.applyChanges([{ at: 'B7', input: '=UPPER(B4)' }], { history: 'record' })
      }
    },
    {
      range: 'B8',
      run: ({ instance }) => {
        instance.applyChanges([{ at: 'B8', input: '=DAY(EOMONTH(DATE(2026,2,1),0))' }], {
          history: 'record'
        })
      }
    },
    {
      range: 'B6',
      run: ({ instance }) => {
        instance.selection.set('B6')
      }
    }
  ]
}

export default scenario
