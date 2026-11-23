import { getEngine } from '../engine'
import type { CellFeatureScenario } from './types'

const scenario: CellFeatureScenario = {
  tab: 'formulas',
  height: 340,
  seed: (wb) => {
    const ws = wb.sheet(0)
    ws.setValues('A1', [
      ['Item', 'Price', 'Qty', 'Line total'],
      ['Pen', 120, 10, null],
      ['Notebook', 340, 2, null],
      ['Ruler', 90, 5, null],
      ['Subtotal', null, null, null],
      ['Tax (10%)', null, null, null],
      ['Total', null, null, null]
    ])
    ws.setFormula('D2', '=B2*C2')
    ws.setFormula('D3', '=B3*C3')
    ws.setFormula('D4', '=B4*C4')
    ws.setFormula('D5', '=SUM(D2:D4)')
    ws.setFormula('D6', '=D5*0.1')
    ws.setFormula('D7', '=D5+D6')
    wb.recalc()
  },
  copy: {
    en: {
      title: 'Recalculate an invoice',
      body: 'Line totals, subtotal, tax and total all depend on the prices and quantities. Edit an input under Auto calculation, then switch to Manual and recalculate yourself.',
      steps: [
        'Select C2, type 20 and press Enter. The line total, subtotal, tax and total all follow, and Total becomes 3883.',
        'On Formulas, choose Calculation Options > Manual.',
        'Select B3, type 400 and press Enter. The Notebook line total, subtotal, tax and total keep their old values, and Total is still 3883.',
        'Choose Formulas > Calculate Now (F9). The waiting cells are computed: the Notebook line becomes 800 and Total becomes 4015.'
      ]
    },
    ja: {
      title: '請求書を再計算する',
      body: '行合計、小計、税、合計はすべて単価と数量に依存しています。Auto の計算で入力を変更し、次に Manual に切り替えて自分で再計算します。',
      steps: [
        'C2 を選択して 20 と入力し、Enter を押します。行合計、小計、税、合計がすべて追従し、合計は 3883 になります。',
        '数式タブで、計算方法の設定 → 手動を選びます。',
        'B3 を選択して 400 と入力し、Enter を押します。Notebook の行合計、小計、税、合計は古い値のままで、合計は 3883 のままです。',
        '数式 → 再計算実行 (F9) を選びます。再計算待ちのセルが計算され、Notebook の行合計は 800、合計は 4015 になります。'
      ]
    }
  },
  play: [
    {
      range: 'C2',
      run: ({ instance }) => {
        instance.applyChanges([{ at: 'C2', input: '20' }], { history: 'record' })
      }
    },
    {
      control: 'calcOptions',
      run: async ({ wb }) => {
        const { CalcMode } = (await getEngine()).formulon
        wb.setCalcMode(CalcMode.Manual)
      }
    },
    {
      range: 'B3',
      run: ({ instance }) => {
        instance.applyChanges([{ at: 'B3', input: '400' }], { history: 'record' })
      }
    },
    {
      control: 'recalcNow',
      run: ({ instance }) => {
        instance.commands.execute('recalcNow')
      }
    }
  ]
}

export default scenario
