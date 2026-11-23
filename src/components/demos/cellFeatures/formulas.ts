import type { CellFeatureScenario } from './types'

const scenario: CellFeatureScenario = {
  tab: 'formulas',
  height: 300,
  seed: (wb) => {
    const ws = wb.sheet(0)
    ws.setValues('A1', [
      ['Item', 'Price', 'Qty', 'Total'],
      ['Pen', 120, 10, null],
      ['Notebook', 340, 0, null],
      ['Ruler', 90, 25, null]
    ])
    ws.setFormula('D2', '=B2*C2')
    ws.setFormula('D3', '=B3*C3')
    ws.setFormula('D4', '=B4*C4')
    wb.recalc()
  },
  copy: {
    en: {
      title: 'Type formulas and read errors',
      body: 'A1:D4 holds prices and quantities with a total per row. Formulas are typed into cells, and an error value shows which calculation could not be completed.',
      steps: [
        'Select D5, type =SUM(D2:D4) and press Enter. The column total appears.',
        'Select E3, type =B3/C3 and press Enter. C3 holds 0, so the cell shows #DIV/0!.',
        'With E3 selected, choose Formulas > Trace Precedents. Arrows point to B3 and C3, the cells the formula reads.'
      ]
    },
    ja: {
      title: '数式を入力してエラーを読む',
      body: 'A1:D4 に単価と数量があり、行ごとの合計を数式で求めています。数式はセルに直接入力し、エラー値を見ると、どの計算が完了しなかったかがわかります。',
      steps: [
        'D5 を選択して =SUM(D2:D4) と入力し、Enter を押します。列の合計が表示されます。',
        'E3 を選択して =B3/C3 と入力し、Enter を押します。C3 は 0 なので、セルには #DIV/0! が表示されます。',
        'E3 を選択したまま、数式 → 参照元を選びます。数式が読んでいる B3 と C3 に矢印が付きます。'
      ]
    }
  },
  play: [
    {
      range: 'D5',
      run: ({ instance }) => {
        instance.applyChanges([{ at: 'D5', input: '=SUM(D2:D4)' }], { history: 'record' })
      }
    },
    {
      range: 'E3',
      run: ({ instance }) => {
        instance.applyChanges([{ at: 'E3', input: '=B3/C3' }], { history: 'record' })
      }
    },
    {
      control: 'precedents',
      range: 'E3',
      run: ({ instance }) => {
        instance.commands.execute('precedents')
      }
    }
  ]
}

export default scenario
