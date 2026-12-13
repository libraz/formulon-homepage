import { getEngine } from '../engine'
import type { CellFeatureScenario } from './types'

const scenario: CellFeatureScenario = {
  tab: 'formulas',
  height: 300,
  seed: (wb) => {
    const ws = wb.sheet(0)
    ws.setColumnWidth('A', 23)
    ws.setValues('A1', [
      ['Item', 'Amount'],
      ['Revenue', 1000],
      ['Cost', 700],
      ['Bonus (10% of profit)', null],
      ['Profit after bonus', null]
    ])
    ws.setFormula('B4', '=0.1*B5')
    ws.setFormula('B5', '=B2-B3-B4')
    wb.recalc()
  },
  copy: {
    en: {
      title: 'Resolve a circular reference with iteration',
      body: 'B4 is 10% of the profit in B5, and B5 subtracts B4, so the two cells read each other. With iteration off the two cells keep the values they had; with it on, the engine repeats the calculation until the change is small.',
      steps: [
        'Select B4. Iterative calculation is off, so the two cells in the loop keep their earlier values, 0 here.',
        'Choose Formulas > Calculation Options > Calculation Options... and turn on Enable iterative calculation. B4 settles near 27.27 and B5 near 272.73.',
        'Select B2, type 2000 and press Enter. The loop converges again: B4 is about 118.18 and B5 about 1181.82.',
        'Choose Formulas > Calculation Options > Manual, then select B3, type 1000 and press Enter. B4 and B5 keep their values until you choose Formulas > Calculate Now.'
      ]
    },
    ja: {
      title: '反復計算で循環参照を解決する',
      body: 'B4 は B5 の利益の 10%、B5 は B4 を差し引くため、2 つのセルが互いを参照しています。反復計算が無効だと 2 つのセルはそれまでの値を保ち、有効にすると変化が小さくなるまで再計算が繰り返されます。',
      steps: [
        'B4 を選択します。反復計算が無効なので、循環している 2 つのセルは以前の値のまま、ここでは 0 です。',
        '数式 → 計算方法の設定 → 計算方法の設定... を選び、反復計算を有効にします。B4 は約 27.27、B5 は約 272.73 に収束します。',
        'B2 を選択して 2000 と入力し、Enter を押します。ループが再び収束し、B4 は約 118.18、B5 は約 1181.82 になります。',
        '数式 → 計算方法の設定 → 手動を選び、B3 を選択して 1000 と入力し、Enter を押します。数式 → 再計算実行を選ぶまで、B4 と B5 は値を保ちます。'
      ]
    }
  },
  play: [
    {
      range: 'B4',
      run: ({ instance }) => {
        instance.selection.set('B4')
      }
    },
    {
      control: 'calcOptions',
      run: ({ wb }) => {
        wb.updateIterative({ enabled: true })
      }
    },
    {
      range: 'B2',
      run: ({ instance }) => {
        instance.applyChanges([{ at: 'B2', input: '2000' }], { history: 'record' })
      }
    },
    {
      control: 'calcOptions',
      run: async ({ instance, wb }) => {
        const { CalcMode } = (await getEngine()).formulon
        wb.setCalcMode(CalcMode.Manual)
        instance.applyChanges([{ at: 'B3', input: '1000' }], { history: 'record' })
      }
    }
  ]
}

export default scenario
