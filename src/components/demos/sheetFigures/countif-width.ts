import type { SheetFigure } from './types'

const figure: SheetFigure = {
  height: 160,
  seed: (wb) => {
    const ws = wb.sheet(0)
    ws.setText('A1', 'ＡＢＣ')
    ws.setText('A2', 'ABC')
    ws.setText('A4', '１２３')
    ws.setText('A5', '123')
    ws.setFormula('C1', '=COUNTIF(A1:A2,"ＡＢＣ")')
    ws.setText('D1', 'COUNTIF(A1:A2,"ＡＢＣ")')
    ws.setFormula('C4', '=COUNTIF(A4:A5,"１２３")')
    ws.setText('D4', 'COUNTIF(A4:A5,"１２３")')
    wb.recalc()
  },
  copy: {
    en: {
      title: 'COUNTIF and full-width characters',
      body: 'A1:A2 holds full-width ＡＢＣ and half-width ABC; A4:A5 holds full-width １２３ and half-width 123. Formulon counts 1 for the letters, which criteria compare as distinct, and 2 for the digits, which criteria fold first. Excel counts 2 for both.'
    },
    ja: {
      title: 'COUNTIF と全角文字',
      body: 'A1:A2 は全角の ＡＢＣ と半角の ABC、A4:A5 は全角の １２３ と半角の 123 です。Formulon の結果は、条件が別の文字として比べる英字では 1、条件が先に畳み込む数字では 2 です。Excel はどちらも 2 を返します。'
    }
  }
}

export default figure
