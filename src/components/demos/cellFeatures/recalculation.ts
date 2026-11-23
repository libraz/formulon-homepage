import type { CellFeatureScenario } from './types'

const scenario: CellFeatureScenario = {
  tab: 'formulas',
  height: 300,
  seed: (wb) => {
    const ws = wb.sheet(0)
    ws.setValues('A1', [
      ['Price', 'Qty', 'Subtotal', 'Total with tax'],
      [120, 10, null, null]
    ])
    ws.setFormula('C2', '=A2*B2')
    ws.setFormula('D2', '=C2*1.1')
    wb.recalc()
  },
  copy: {
    en: {
      title: 'Edit an input and watch dependents update',
      body: 'D2 depends on C2, which depends on A2 and B2. Changing an input recalculates the cells that depend on it.',
      steps: [
        'Select A2, type 150 and press Enter. C2 and D2 follow.',
        'Select B2, type 20 and press Enter. C2 and D2 follow again.',
        'Select D2 and choose Formulas > Trace Precedents. An arrow points to C2, the cell D2 reads.'
      ]
    },
    ja: {
      title: '入力値を変えて再計算を確認する',
      body: 'D2 は C2 に、C2 は A2 と B2 に依存しています。入力値を変えると、それに依存するセルが再計算されます。',
      steps: [
        'A2 を選択して 150 と入力し、Enter を押します。C2 と D2 が追従します。',
        'B2 を選択して 20 と入力し、Enter を押します。C2 と D2 がもう一度追従します。',
        'D2 を選択して、数式 → 参照元を選びます。D2 が読んでいる C2 に矢印が付きます。'
      ]
    }
  },
  play: [
    {
      range: 'A2',
      run: ({ instance }) => {
        instance.applyChanges([{ at: 'A2', input: '150' }], { history: 'record' })
      }
    },
    {
      range: 'B2',
      run: ({ instance }) => {
        instance.applyChanges([{ at: 'B2', input: '20' }], { history: 'record' })
      }
    },
    {
      control: 'precedents',
      range: 'D2',
      run: ({ instance }) => {
        instance.commands.execute('precedents')
      }
    }
  ]
}

export default scenario
