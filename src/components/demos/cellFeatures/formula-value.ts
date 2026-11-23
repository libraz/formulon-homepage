import { getEngine } from '../engine'
import type { CellFeatureScenario } from './types'

const scenario: CellFeatureScenario = {
  tab: 'formulas',
  height: 150,
  seed: (wb) => {
    const ws = wb.sheet(0)
    ws.setValue('A1', 100)
    ws.setFormula('B1', '=A1*2')
    wb.recalc()
  },
  copy: {
    en: {
      title: 'A formula, its value, and recalculation',
      body: 'A1 holds 100 and B1 holds =A1*2. Look at what B1 stores and what it shows, then change A1 under Auto and Manual calculation.',
      steps: [
        'Select B1. The formula bar shows the formula =A1*2, while the cell shows its value, 200.',
        'Select A1, type 150 and press Enter. In Auto mode B1 shows 300 at once.',
        'On Formulas, choose Calculation Options > Manual.',
        'Select A1, type 200 and press Enter. In Manual mode B1 still shows the cached 300.',
        'Choose Formulas > Calculate Now. B1 computes the dirty cell and shows 400.'
      ]
    },
    ja: {
      title: '数式・計算結果・再計算',
      body: 'A1 に 100、B1 に =A1*2 が入っています。B1 が保持しているものと表示しているものを見比べ、Auto と Manual の計算モードで A1 を変更します。',
      steps: [
        'B1 を選択します。数式バーには数式 =A1*2 が、セルにはその計算結果 200 が表示されます。',
        'A1 を選択して 150 と入力し、Enter を押します。Auto では B1 がすぐ 300 になります。',
        '数式タブで、計算方法の設定 → 手動を選びます。',
        'A1 を選択して 200 と入力し、Enter を押します。Manual では B1 はキャッシュされた 300 のままです。',
        '数式 → 再計算実行を選びます。再計算待ちのセルが計算され、B1 は 400 になります。'
      ]
    }
  },
  play: [
    {
      range: 'B1',
      run: ({ instance }) => {
        instance.selection.set('B1')
      }
    },
    {
      range: 'A1',
      run: ({ instance }) => {
        instance.applyChanges([{ at: 'A1', input: '150' }], { history: 'record' })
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
      range: 'A1',
      run: ({ instance }) => {
        instance.applyChanges([{ at: 'A1', input: '200' }], { history: 'record' })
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
