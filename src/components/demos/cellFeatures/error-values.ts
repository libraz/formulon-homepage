import type { CellFeatureScenario } from './types'

const scenario: CellFeatureScenario = {
  tab: 'formulas',
  height: 300,
  seed: (wb) => {
    const ws = wb.sheet(0)
    ws.setValues('A1', [
      ['Item', 'Sales', 'Units', 'Per unit', 'Eraser row'],
      ['Pen', 120, 0, null, null],
      ['Notebook', 340, 20, null, null],
      ['Ruler', 'n/a', 25, null, null],
      [null, null, null, null, null],
      ['Total', null, null, null, null]
    ])
    ws.setFormula('D2', '=B2/C2')
    ws.setFormula('D3', '=B3/C3')
    ws.setFormula('D4', '=B4/C4')
    ws.setFormula('E2', '=MATCH("Eraser",A2:A4,0)')
    wb.recalc()
  },
  copy: {
    en: {
      title: 'Read error values and contain them',
      body: 'D2:D4 divide sales by units and E2 looks up a name that is not in the list. Each failure shows a different error value, and a formula that reads an error returns it too.',
      steps: [
        'Read D2, D4 and E2. D2 divides by 0 and shows #DIV/0!, D4 divides text and shows #VALUE!, and E2 finds no match and shows #N/A.',
        'Select D6, type =SUM(D2:D4) and press Enter. The total shows #DIV/0!, the first error among the cells it reads.',
        'Select D2, type =IFERROR(B2/C2,0) and press Enter. D2 shows 0, and the total now shows #VALUE! from D4.',
        'Select B4, type 200 and press Enter. D4 becomes 8 and the total becomes 25.',
        'Select E2, type =IFNA(MATCH("Eraser",A2:A4,0),"not listed") and press Enter. E2 shows not listed.'
      ]
    },
    ja: {
      title: 'エラー値を読み、影響を閉じ込める',
      body: 'D2:D4 は売上を数量で割り、E2 は一覧にない名前を検索します。失敗ごとに異なるエラー値が表示され、エラーを参照する数式も同じエラーを返します。',
      steps: [
        'D2、D4、E2 を見ます。D2 は 0 で割るため #DIV/0!、D4 は文字列を割るため #VALUE!、E2 は一致がないため #N/A になります。',
        'D6 を選択して =SUM(D2:D4) と入力し、Enter を押します。合計は、参照するセルのうち最初のエラーである #DIV/0! になります。',
        'D2 を選択して =IFERROR(B2/C2,0) と入力し、Enter を押します。D2 は 0 になり、合計は D4 の #VALUE! に変わります。',
        'B4 を選択して 200 と入力し、Enter を押します。D4 は 8、合計は 25 になります。',
        'E2 を選択して =IFNA(MATCH("Eraser",A2:A4,0),"not listed") と入力し、Enter を押します。E2 は not listed になります。'
      ]
    }
  },
  play: [
    {
      range: 'D2',
      run: ({ instance }) => {
        instance.selection.set('D2')
      }
    },
    {
      range: 'D6',
      run: ({ wb }) => {
        wb.sheet(0).setFormula('D6', '=SUM(D2:D4)')
        wb.recalc()
      }
    },
    {
      range: 'D2',
      run: ({ wb }) => {
        wb.sheet(0).setFormula('D2', '=IFERROR(B2/C2,0)')
        wb.recalc()
      }
    },
    {
      range: 'B4',
      run: ({ wb }) => {
        wb.sheet(0).setValue('B4', 200)
        wb.recalc()
      }
    },
    {
      range: 'E2',
      run: ({ wb }) => {
        wb.sheet(0).setFormula('E2', '=IFNA(MATCH("Eraser",A2:A4,0),"not listed")')
        wb.recalc()
      }
    }
  ]
}

export default scenario
