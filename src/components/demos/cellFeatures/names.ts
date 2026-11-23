import type { CellFeatureScenario } from './types'

const scenario: CellFeatureScenario = {
  tab: 'formulas',
  height: 260,
  seed: (wb) => {
    const ws = wb.sheet(0)
    ws.setValues('A1', [['Sales'], [10], [20], [30]])
    ws.setValue('C1', 'Total')
    wb.recalc()
  },
  play: [
    {
      control: 'namedRanges',
      range: 'A2:A4',
      run: ({ wb }) => {
        wb.setDefinedName({ name: 'Sales', formula: 'Sheet1!$A$2:$A$4' })
      }
    },
    {
      range: 'C2',
      run: ({ wb }) => {
        wb.sheet(0).setFormula('C2', '=SUM(Sales)')
        wb.recalc()
      }
    },
    {
      run: ({ wb }) => {
        wb.sheet(0).setValue('A2', 40)
        wb.recalc()
      }
    }
  ],
  copy: {
    en: {
      title: 'Define a name and use it',
      body: 'A2:A4 holds three sales figures. A defined name gives that range a label you can use in formulas.',
      steps: [
        'Select A2:A4, then choose Formulas > Define Name and call it Sales.',
        'In C2, type =SUM(Sales).',
        'Change a value in A2:A4 and watch C2 follow.'
      ]
    },
    ja: {
      title: '名前を定義して使う',
      body: 'A2:A4 に 3 つの売上があります。名前を定義すると、この範囲に数式で使えるラベルを付けられます。',
      steps: [
        'A2:A4 を選択し、数式 → 名前の定義で Sales という名前を付けます。',
        'C2 に =SUM(Sales) と入力します。',
        'A2:A4 の値を変えると、C2 が追従します。'
      ]
    }
  }
}

export default scenario
