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
      body: 'A1 holds =B1+1 and B1 holds =A1+1, entered in that order. A1 was calculated before the cycle closed and keeps 1; B1, whose entry closed the cycle, reads 0. Entered the other way round, the two values swap, as in Excel.'
    },
    ja: {
      title: '反復計算なしの 2 セル循環',
      body: 'A1 に =B1+1、B1 に =A1+1 をこの順に入力しています。A1 は循環ができる前に計算されたので 1 のままで、入力によって循環を作った B1 は 0 です。逆の順で入力すると、Excel と同じく 2 つの値が入れ替わります。'
    }
  }
}

export default figure
