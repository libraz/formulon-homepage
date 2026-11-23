import type { CellFeatureScenario } from './types'

const scenario: CellFeatureScenario = {
  tab: 'formulas',
  height: 300,
  seed: (wb) => {
    const ws = wb.sheet(0)
    ws.setValues('A1', [
      ['Price', 'With tax', 'Less discount', 'Total'],
      [120, null, null, null]
    ])
    ws.setFormula('B2', '=A2*1.1')
    ws.setFormula('C2', '=B2-5')
    ws.setFormula('D2', '=C2*2')
    ws.setColumnWidth('A:D', 14)
    wb.recalc()
  },
  play: [
    {
      control: 'precedents',
      range: 'D2',
      run: ({ instance }) => {
        instance.commands.execute('precedents')
      }
    },
    {
      control: 'precedents',
      range: 'C2',
      run: ({ instance }) => {
        instance.commands.execute('precedents')
      }
    },
    {
      control: 'dependents',
      range: 'A2',
      run: ({ instance }) => {
        instance.commands.execute('dependents')
      }
    },
    {
      control: 'clearArrows',
      run: ({ instance }) => {
        instance.commands.execute('clearArrows')
      }
    }
  ],
  copy: {
    en: {
      title: 'Trace a chain of formulas',
      body: 'A2 feeds B2, B2 feeds C2 and C2 feeds D2. The trace arrows show which cell reads which.',
      steps: [
        'Select D2 and choose Formulas > Trace Precedents. An arrow points to C2.',
        'Select C2 and trace precedents again to go one level deeper, to B2.',
        'Select A2 and choose Trace Dependents. An arrow points to B2, the cell that reads it.',
        'Choose Remove Arrows to clear them all.'
      ]
    },
    ja: {
      title: '数式の連鎖をトレースする',
      body: 'A2 は B2 に、B2 は C2 に、C2 は D2 に使われています。トレースの矢印で、どのセルがどのセルを読んでいるかを確認できます。',
      steps: [
        'D2 を選択して、数式 → 参照元のトレースを選びます。C2 に矢印が付きます。',
        'C2 を選択してもう一度参照元をトレースすると、一段深い B2 まで辿れます。',
        'A2 を選択して、参照先のトレースを選びます。A2 を読んでいる B2 に矢印が付きます。',
        '矢印の削除を選んで、すべての矢印を消します。'
      ]
    }
  }
}

export default scenario
