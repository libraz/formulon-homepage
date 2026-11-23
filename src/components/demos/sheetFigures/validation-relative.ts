import { getEngine } from '../engine'
import type { SheetFigure } from './types'

const figure: SheetFigure = {
  height: 140,
  seed: async (wb) => {
    const { ValidationType } = (await getEngine()).formulon
    const ws = wb.sheet(0)
    ws.setValues('B1', [
      ['Estimate', 'Actual'],
      [5, 30],
      [8, 120],
      [20, 150]
    ])
    ws.setColumnWidth('B:C', 12)
    ws.addValidation({ ranges: 'C2:C4', type: ValidationType.Custom, formula1: 'C2<=B2*10' })
    wb.recalc()
  },
  copy: {
    en: {
      title: 'A custom rule with a relative reference',
      body: 'C2:C4 carries the rule C2<=B2*10, written for C2. C3 is checked as C3<=B3*10, so each row compares its own C with its own B. 30 and 150 pass; 120 exceeds 8 × 10 = 80 and would be refused.'
    },
    ja: {
      title: '相対参照を使うカスタムの入力規則',
      body: 'C2:C4 には、C2 を基準に書かれた C2<=B2*10 の規則があります。C3 は C3<=B3*10 として判定されるので、各行が自分の C 列を自分の B 列と比べます。30 と 150 は通り、120 は 8 × 10 = 80 を超えるため拒否されます。'
    }
  }
}

export default figure
