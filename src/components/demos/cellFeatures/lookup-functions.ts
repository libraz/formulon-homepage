import type { CellFeatureScenario } from './types'

const scenario: CellFeatureScenario = {
  tab: 'formulas',
  height: 340,
  seed: (wb) => {
    const ws = wb.sheet(0)
    ws.setColumnWidth('A', 14)
    ws.setValues('A1', [
      ['Code', 'Item', 'Price'],
      ['P100', 'Pen', 120],
      ['P200', 'Notebook', 340],
      ['P300', 'Ruler', 90],
      [null, null, null],
      ['Key', 'P200', null],
      ['XLOOKUP', null, null],
      ['VLOOKUP', null, null],
      ['INDEX/MATCH', null, null]
    ])
    wb.recalc()
  },
  copy: {
    en: {
      title: 'Look up a price three ways',
      body: 'A1:C4 is a price table keyed by code, and B6 holds the key to find. Three lookup formulas return the same price, and all of them follow the key.',
      steps: [
        'Select B7, type =XLOOKUP(B6,A2:A4,C2:C4) and press Enter. B7 shows 340.',
        'Select B8, type =VLOOKUP(B6,A2:C4,3,FALSE) and press Enter. B8 shows 340.',
        'Select B9, type =INDEX(C2:C4,MATCH(B6,A2:A4,0)) and press Enter. B9 shows 340.',
        'Select B6, type P300 and press Enter. All three results become 90.',
        'Select B6, type P900 and press Enter. The code is not in the table, so all three results show #N/A.'
      ]
    },
    ja: {
      title: '3 通りの方法で価格を検索する',
      body: 'A1:C4 はコードをキーにした価格表で、B6 に検索するキーがあります。3 つの検索式は同じ価格を返し、いずれもキーの変更に追従します。',
      steps: [
        'B7 を選択して =XLOOKUP(B6,A2:A4,C2:C4) と入力し、Enter を押します。B7 は 340 になります。',
        'B8 を選択して =VLOOKUP(B6,A2:C4,3,FALSE) と入力し、Enter を押します。B8 は 340 になります。',
        'B9 を選択して =INDEX(C2:C4,MATCH(B6,A2:A4,0)) と入力し、Enter を押します。B9 は 340 になります。',
        'B6 を選択して P300 と入力し、Enter を押します。3 つの結果はすべて 90 になります。',
        'B6 を選択して P900 と入力し、Enter を押します。表にないコードなので、3 つの結果はすべて #N/A になります。'
      ]
    }
  },
  play: [
    {
      range: 'B7',
      run: ({ wb }) => {
        wb.sheet(0).setFormula('B7', '=XLOOKUP(B6,A2:A4,C2:C4)')
        wb.recalc()
      }
    },
    {
      range: 'B8',
      run: ({ wb }) => {
        wb.sheet(0).setFormula('B8', '=VLOOKUP(B6,A2:C4,3,FALSE)')
        wb.recalc()
      }
    },
    {
      range: 'B9',
      run: ({ wb }) => {
        wb.sheet(0).setFormula('B9', '=INDEX(C2:C4,MATCH(B6,A2:A4,0))')
        wb.recalc()
      }
    },
    {
      range: 'B6',
      run: ({ instance }) => {
        instance.applyChanges([{ at: 'B6', input: 'P300' }], { history: 'record' })
      }
    },
    {
      range: 'B6',
      run: ({ instance }) => {
        instance.applyChanges([{ at: 'B6', input: 'P900' }], { history: 'record' })
      }
    }
  ]
}

export default scenario
