import type { SheetFigure } from './types'

const figure: SheetFigure = {
  height: 200,
  seed: (wb) => {
    const ws = wb.sheet(0)
    ws.setColumnWidth('D', 18)
    ws.setText('A1', 'x')
    ws.setFormula('B1', '=1/0')
    ws.setFormula('D1', '=GCD(A1:B1)')
    ws.setText('E1', 'GCD(A1:B1)')
    ws.setFormula('A3', '=1/0')
    ws.setText('B3', 'x')
    ws.setFormula('D3', '=GCD(A3:B3)')
    ws.setText('E3', 'GCD(A3:B3)')
    ws.setFormula('A5', '=1/0')
    ws.setFormula('A6', '=NA()')
    ws.setValue('A7', 5)
    ws.setFormula('D5', '=VALUETOTEXT(A5)')
    ws.setText('E5', 'VALUETOTEXT(A5)')
    ws.setFormula('D6', '=ARRAYTOTEXT(A5:A7)')
    ws.setText('E6', 'ARRAYTOTEXT(A5:A7)')
    wb.recalc()
  },
  copy: {
    en: {
      title: 'Which error wins',
      body: 'GCD reads cell by cell in position order: with "x" before 1/0 in row 1 it returns #VALUE!, and with the two swapped in row 3 it returns #DIV/0!. In A5:A7, VALUETOTEXT(A5) returns the error #DIV/0!, while ARRAYTOTEXT writes all three as text.'
    },
    ja: {
      title: 'どのエラーが勝つか',
      body: 'GCD はセルを位置順に 1 つずつ読みます。1 行目は "x" が 1/0 より前なので #VALUE!、3 行目は 2 つを入れ替えてあるので #DIV/0! になります。A5:A7 では、VALUETOTEXT(A5) はエラー #DIV/0! を返し、ARRAYTOTEXT は 3 つすべてを文字列として書き出します。'
    }
  }
}

export default figure
