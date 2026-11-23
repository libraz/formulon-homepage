import { getEngine } from '../engine'
import type { CellFeatureScenario } from './types'

const scenario: CellFeatureScenario = {
  tab: 'home',
  height: 280,
  seed: (wb) => {
    const ws = wb.sheet(0)
    ws.setValues('A1', [
      ['Item', 'Price', 'Rate'],
      ['Notebook', 128, 0.08],
      ['Pen', 34, 0.1],
      ['Stapler', 96, 0.1],
      ['Total', 258, 0.09]
    ])
    wb.recalc()
  },
  play: [
    {
      control: 'bold',
      range: 'A1:C1',
      run: async ({ instance, wb }) => {
        const { FillPattern } = (await getEngine()).formulon
        instance.commands.execute('bold')
        wb.sheet(0).updateCellFormat('A1:C1', {
          fill: { pattern: FillPattern.Solid, foreground: '#FFE699' }
        })
      }
    },
    {
      control: 'currency',
      range: 'B2:B5',
      run: ({ instance }) => {
        instance.commands.execute('currency')
        instance.selection.set('C2:C5')
        instance.commands.execute('percent')
      }
    },
    {
      control: 'borders',
      range: 'A1:C5',
      run: async ({ wb }) => {
        const { BorderStyle } = (await getEngine()).formulon
        const side = { style: BorderStyle.Thin, color: '#000000' }
        wb.sheet(0).updateCellFormat('A1:C5', {
          border: { left: side, right: side, top: side, bottom: side }
        })
      }
    }
  ],
  copy: {
    en: {
      title: 'Format a small table',
      body: 'A1:C5 holds a price list. Fonts, fills, borders and number formats are set from the Home tab and change how a cell displays, not what it stores.',
      steps: [
        'Select A1:C1, then use Home to make the header bold and pick a fill colour from the Fill Color palette.',
        'Select B2:B5 and pick Accounting Number Format; select C2:C5 and pick Percent Style.',
        'Select A1:C5 and choose Borders > All Borders.'
      ]
    },
    ja: {
      title: '小さな表に書式を設定する',
      body: 'A1:C5 に価格表があります。フォント、塗りつぶし、罫線、表示形式はホームタブで設定でき、セルの見え方だけが変わり、保存される値は変わりません。',
      steps: [
        'A1:C1 を選択し、ホームで太字にし、塗りつぶしの色のパレットから色を選びます。',
        'B2:B5 を選択して通貨表示形式を、C2:C5 を選択してパーセント スタイルを選びます。',
        'A1:C5 を選択し、罫線 → 格子を選びます。'
      ]
    }
  }
}

export default scenario
