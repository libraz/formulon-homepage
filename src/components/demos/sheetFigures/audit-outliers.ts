import type { SheetFigure } from './types'

const figure: SheetFigure = {
  height: 300,
  seed: (wb, lang) => {
    const ws = wb.sheet(0)
    ws.setValues('B1', [
      [
        lang === 'ja' ? '数量' : 'Qty',
        lang === 'ja' ? '係数' : 'Factor',
        lang === 'ja' ? '積' : 'Product'
      ]
    ])
    for (let r = 2; r <= 12; r++) {
      ws.setValue(`B${r}`, r)
      ws.setValue(`C${r}`, 2)
      ws.setFormula(`D${r}`, `=B${r}*C${r}`)
    }
    ws.setValue('D5', 99)
    ws.setValue('D7', null)
    ws.setFormula('D9', '=B9+C9')
    ws.setFormula('D11', '=1/0')
    wb.recalc()
  },
  copy: {
    en: {
      title: 'A formula column with four outliers',
      body: 'D2:D12 repeats =B*C down the column, except D5 (the constant 99), D7 (blank), D9 (=B9+C9, a different pattern) and D11 (=1/0, an error). These are the four cells the audit reports.'
    },
    ja: {
      title: '4 つの外れ値がある数式の列',
      body: 'D2:D12 は =B*C の繰り返しですが、D5（定数 99）、D7（空白）、D9（=B9+C9、別のパターン）、D11（=1/0、エラー）だけが外れています。監査が報告するのはこの 4 つのセルです。'
    }
  }
}

export default figure
