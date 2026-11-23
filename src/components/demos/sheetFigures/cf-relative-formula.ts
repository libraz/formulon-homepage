import { getEngine } from '../engine'
import type { SheetFigure } from './types'

const figure: SheetFigure = {
  height: 140,
  seed: async (wb) => {
    const { CfRuleType, FillPattern } = (await getEngine()).formulon
    const ws = wb.sheet(0)
    ws.setValues('A1', [
      [10, 50, 7],
      [20, 150, 8],
      [30, 80, 9],
      [40, 200, 6]
    ])
    ws.addCfRule({
      type: CfRuleType.Expression,
      ranges: 'A1:C4',
      formula1: '$B1>100',
      format: { fill: { pattern: FillPattern.Solid, foreground: '#FFE699' } }
    })
    wb.recalc()
  },
  copy: {
    en: {
      title: 'An expression rule that shifts by row',
      body: 'The rule $B1>100 is written for A1, the top-left cell of A1:C4. Column B is fixed and the row is relative, so each row tests its own B: rows 2 and 4 hold 150 and 200, and all three of their cells are filled.'
    },
    ja: {
      title: '行ごとにずれる数式ルール',
      body: 'ルールの $B1>100 は、A1:C4 の左上にあたる A1 を基準に書かれています。B 列は固定、行は相対なので、各行が自分の B 列を判定します。2 行目と 4 行目は 150 と 200 なので、その行の 3 セルすべてが塗られます。'
    }
  }
}

export default figure
