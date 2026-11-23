import type { SheetFigure } from './types'

const figure: SheetFigure = {
  height: 230,
  seed: (wb) => {
    const ws = wb.sheet(0)
    ws.setValues(
      'A1',
      [11, 22, 33, 44, 55, 66, 77, 88].map((n) => [n])
    )
    ws.setFormula('C1', '=@A1:A5')
    ws.setFormula('E1', '=@A3:A8')
    wb.recalc()
  },
  copy: {
    en: {
      title: 'Implicit intersection in row 1',
      body: "Select C1 to see =@A1:A5, which returns A1 because the formula's own row picks the cell. Select E1 to see =@A3:A8, which is #VALUE! because that range has no cell in row 1."
    },
    ja: {
      title: '1 行目での暗黙の積集合',
      body: '数式と同じ行がセルを決めます。C1 を選ぶと =@A1:A5 が見え、A1 の値を返します。E1 を選ぶと =@A3:A8 が見え、その範囲には 1 行目のセルがないため #VALUE! になります。'
    }
  }
}

export default figure
