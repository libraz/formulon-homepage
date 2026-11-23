import type { CellFeatureScenario } from './types'

const scenario: CellFeatureScenario = {
  tab: 'formulas',
  height: 300,
  seed: (wb) => {
    const ws = wb.sheet(0)
    ws.setValues('A1', [
      ['Name', 'Score'],
      ['Ana', 72],
      ['Bo', 95],
      ['Chen', 58],
      ['Dara', 88],
      ['Eli', 81]
    ])
    wb.recalc()
  },
  copy: {
    en: {
      title: 'Spill a formula into neighbouring cells',
      body: 'A1:B6 holds scores. One formula typed into a single cell fills the cells next to it with its result.',
      steps: [
        'Select D2, type =SORT(A2:B6,2,-1) and press Enter. The scores are listed from highest to lowest across D2:E6.',
        'Select G2, type =SEQUENCE(5) and press Enter. Five rows fill below it.',
        'Select D4, inside the first spill range, and type x. The formula in D2 now shows #SPILL!.'
      ]
    },
    ja: {
      title: '数式の結果を隣のセルに展開する',
      body: 'A1:B6 に点数があります。1 つのセルに入力した数式が、結果を隣のセルへ展開します。',
      steps: [
        'D2 を選択して =SORT(A2:B6,2,-1) と入力し、Enter を押します。D2:E6 に点数の高い順で並びます。',
        'G2 を選択して =SEQUENCE(5) と入力し、Enter を押します。下に 5 行が展開されます。',
        '最初の展開範囲の中にある D4 を選択して x と入力します。D2 に #スピル! が表示されます。'
      ]
    }
  },
  play: [
    {
      range: 'D2',
      run: ({ instance }) => {
        instance.applyChanges([{ at: 'D2', input: '=SORT(A2:B6,2,-1)' }], { history: 'record' })
      }
    },
    {
      range: 'G2',
      run: ({ instance }) => {
        instance.applyChanges([{ at: 'G2', input: '=SEQUENCE(5)' }], { history: 'record' })
      }
    },
    {
      range: 'D4',
      run: ({ instance }) => {
        instance.applyChanges([{ at: 'D4', input: 'x' }], { history: 'record' })
      }
    }
  ]
}

export default scenario
