import type { SheetFigure } from './types'

const figure: SheetFigure = {
  height: 100,
  seed: (wb) => {
    const ws = wb.sheet(0)
    ws.setFormula('A1', '=B1+1')
    ws.setFormula('B1', '=A1+1')
    wb.recalc()
  },
  copy: {
    en: {
      title: 'A two-cell cycle with iteration off',
      body: 'A1 holds =B1+1 and B1 holds =A1+1. Formulon shows #REF! in every member of the cycle; Excel shows 1 and 0, or 0 and 1, depending on the order the cells were entered.'
    },
    ja: {
      title: '反復計算なしの 2 セル循環',
      body: 'A1 は =B1+1、B1 は =A1+1 です。Formulon は循環するすべてのセルに #REF! を表示します。Excel は、セルを入力した順序によって 1 と 0、または 0 と 1 を表示します。'
    }
  }
}

export default figure
