import type { SheetFigure } from './types'

const figure: SheetFigure = {
  height: 140,
  seed: (wb, lang) => {
    const ws = wb.sheet(0)
    ws.setColumnWidth('B', 24)
    ws.setColumnWidth('C:D', 15)
    const ja = lang === 'ja'
    ws.setText('B1', ja ? '種類' : 'Kind')
    ws.setText('C1', 'COUNTIF(,"")')
    ws.setText('D1', 'COUNTIF(,"=")')
    ws.setText('B2', ja ? '書き込んだことがない' : 'Never written')
    ws.setText('B3', ja ? '長さ 0 の文字列定数' : 'Zero-length text constant')
    ws.setText('B4', ja ? '="" を返す数式' : 'Formula returning ""')
    ws.setText('A3', '')
    ws.setFormula('A4', '=""')
    for (const r of [2, 3, 4]) {
      ws.setFormula(`C${r}`, `=COUNTIF(A${r},"")`)
      ws.setFormula(`D${r}`, `=COUNTIF(A${r},"=")`)
    }
    wb.recalc()
  },
  copy: {
    en: {
      title: 'Three kinds of nothing',
      body: 'A2 was never written, A3 holds a zero-length text constant and A4 holds ="". Columns C and D count each cell with "" and with "=": all three match "", but only the never-written cell matches "=".'
    },
    ja: {
      title: '3 種類の「空」',
      body: 'A2 は書き込んだことがなく、A3 は長さ 0 の文字列定数、A4 は ="" です。C 列と D 列は各セルを "" と "=" で数えています。"" には 3 つとも一致しますが、"=" に一致するのは書き込んだことがないセルだけです。'
    }
  }
}

export default figure
