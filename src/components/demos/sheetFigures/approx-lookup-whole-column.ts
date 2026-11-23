import type { SheetFigure } from './types'

const rows: [string, string][] = [
  ['=MATCH(15,C1:C4,1)', 'MATCH(15,C1:C4,1)'],
  ['=MATCH(15,C:C,1)', 'MATCH(15,C:C,1)'],
  ['=LOOKUP(15,C1:C4,D1:D4)', 'LOOKUP(15,C1:C4,D1:D4)'],
  ['=LOOKUP(15,C:C,D:D)', 'LOOKUP(15,C:C,D:D)'],
  ['=VLOOKUP(15,C1:D4,2,TRUE)', 'VLOOKUP(15,C1:D4,2,TRUE)'],
  ['=VLOOKUP(15,C:D,2,TRUE)', 'VLOOKUP(15,C:D,2,TRUE)'],
  ['=MATCH(15,A1:A3,1)', 'MATCH(15,A1:A3,1)']
]

const figure: SheetFigure = {
  height: 220,
  seed: (wb) => {
    const ws = wb.sheet(0)
    ws.setColumnWidth('B', 3)
    ws.setColumnWidth('E', 3)
    ws.setColumnWidth('G', 34)
    ws.setValues('A1', [[30], [10], [20]])
    ws.setValues('C1', [
      [10, 100],
      [20, 200],
      [30, 300],
      [1, 400]
    ])
    rows.forEach(([formula, label], i) => {
      ws.setFormula(`F${i + 1}`, formula)
      ws.setText(`G${i + 1}`, label)
    })
    wb.recalc()
  },
  copy: {
    en: {
      title: 'The same lookup, bounded and whole-column',
      body: 'C1:C4 holds 10, 20, 30, 1 and D1:D4 holds 100 to 400. Column F shows each result and column G the formula. The bounded range stops at C4 and gives 1 and 100; the whole column also reads the blank cells past the data and gives 4 and 400. A1:A3 (30, 10, 20) gives 2.'
    },
    ja: {
      title: '同じ検索を、範囲指定と列全体で比べる',
      body: 'C1:C4 は 10、20、30、1、D1:D4 は 100 から 400 です。F 列が各式の結果、G 列がその式です。範囲指定は C4 までで止まり 1 と 100 を返します。列全体の参照はデータの後ろの空白セルまで読むため、4 と 400 になります。A1:A3（30、10、20）の結果は 2 です。'
    }
  }
}

export default figure
