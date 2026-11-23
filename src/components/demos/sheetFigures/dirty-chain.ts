import type { SheetFigure } from './types'

const figure: SheetFigure = {
  height: 100,
  seed: (wb) => {
    const ws = wb.sheet(0)
    ws.setValue('A1', 10)
    ws.setFormula('B1', '=A1*2')
    ws.setFormula('C1', '=B1+1')
    wb.recalc()
  },
  copy: {
    en: {
      title: 'A three-cell dependency chain',
      body: 'A1 holds 10, B1 holds =A1*2 and C1 holds =B1+1, so the row reads 10, 20 and 21. Changing A1 makes both B1 and C1 dirty; select B1 or C1 to see the formula behind each value.'
    },
    ja: {
      title: '3 つのセルが連なる依存関係',
      body: 'A1 は 10、B1 は =A1*2、C1 は =B1+1 で、行は 10、20、21 と読めます。A1 を変更すると B1 と C1 が再計算待ちになります。B1 や C1 を選ぶと、値の元になっている数式が見えます。'
    }
  }
}

export default figure
