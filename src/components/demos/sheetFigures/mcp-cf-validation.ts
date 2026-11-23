import { getEngine } from '../engine'
import type { SheetFigure } from './types'

const figure: SheetFigure = {
  height: 170,
  seed: async (wb) => {
    const { CfRuleType, ComparisonOperator, FillPattern, ValidationType } = (await getEngine())
      .formulon
    const ws = wb.sheet(0)
    ws.setValues('B1', [
      ['Amount', 'Status'],
      [1200, 'Draft'],
      [850, 'Approved'],
      [2050, 'Paid'],
      [500, 'Draft']
    ])
    ws.addCfRule({
      type: CfRuleType.CellIs,
      ranges: 'B2:B5',
      operator: ComparisonOperator.GreaterThan,
      formula1: '1000',
      format: {
        font: { color: '#9C0006' },
        fill: { pattern: FillPattern.Solid, foreground: '#FFC7CE', background: '#FFC7CE' }
      }
    })
    ws.addValidation({
      ranges: 'C2:C21',
      type: ValidationType.List,
      formula1: '"Draft,Approved,Paid"',
      errorTitle: 'Unknown status',
      errorMessage: 'Pick Draft, Approved, or Paid.'
    })
    wb.recalc()
  },
  copy: {
    en: {
      title: 'The sheet the prompt produces',
      body: 'Amounts over 1000 in B2:B5 (B2 and B4) have a light red fill and dark red text. Select a cell in C2:C21 to see the Draft, Approved or Paid dropdown.'
    },
    ja: {
      title: 'プロンプトが作るシート',
      body: 'B2:B5 のうち 1000 を超える金額（B2 と B4）は、薄い赤の塗りつぶしと濃い赤の文字になります。C2:C21 のセルを選ぶと、Draft、Approved、Paid のドロップダウンが現れます。'
    }
  }
}

export default figure
