import { getEngine } from '../engine'
import type { SheetFigure } from './types'

const figure: SheetFigure = {
  height: 250,
  seed: async (wb) => {
    const { CellShift, CfRuleType, FillPattern } = (await getEngine()).formulon
    const ws = wb.sheet(0)
    ws.setValues('A1', [
      ['', 'B', 'C', 'D', 'E'],
      ['a', 1, 2, 3, 'x'],
      ['b', 4, 5, 6, 'x'],
      ['c', 7, 8, 9, 'x'],
      ['d', 'y', 'y', 'y', 'y']
    ])
    ws.addCfRule({
      type: CfRuleType.Expression,
      ranges: 'B2:D4',
      formula1: 'TRUE',
      format: { fill: { pattern: FillPattern.Solid, foreground: '#FFE699' } }
    })
    ws.insertCells('C3', CellShift.Right)
    wb.recalc()
  },
  copy: {
    en: {
      title: 'Rule after an insert with Right',
      body: 'A rule on B2:D4 fills every cell in it. C3 was then inserted with Right, so row 3 moved one column to the right and the fill follows as B2:D2, B3:E3 and B4:D4.'
    },
    ja: {
      title: 'Right で挿入した後のルール',
      body: 'B2:D4 のルールが、その範囲のすべてのセルを塗っています。そのあと C3 を Right で挿入したため、3 行目が 1 列右へ動き、塗りも B2:D2、B3:E3、B4:D4 に分かれます。'
    }
  }
}

export default figure
