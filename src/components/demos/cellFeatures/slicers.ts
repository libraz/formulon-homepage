import type { CellFeatureScenario } from './types'

const TABLE = 'SalesTable'

/** Clicks a slicer item as the reader would; `additive` is a Ctrl-click. */
const clickItem = (host: HTMLElement, value: string, additive = false) => {
  const chip = host.querySelector<HTMLElement>(
    `.fc-slicer__chip[data-fc-value="${CSS.escape(value)}"]`
  )
  if (!chip) throw new Error(`Slicer item not found: ${value}`)
  chip.dispatchEvent(new MouseEvent('click', { bubbles: true, ctrlKey: additive }))
}

const scenario: CellFeatureScenario = {
  tab: 'tableDesign',
  height: 320,
  seed: (wb) => {
    const ws = wb.sheet(0)
    ws.setValues('A1', [
      ['Region', 'Product', 'Sales'],
      ['East', 'Widget', 120],
      ['East', 'Gadget', 80],
      ['West', 'Widget', 150],
      ['West', 'Gadget', 95],
      ['North', 'Widget', 60],
      ['North', 'Gadget', 110]
    ])
    ws.setColumnWidth('A:C', 12)
    ws.addTable({ range: 'A1:C7', name: TABLE })
    wb.recalc()
  },
  play: [
    {
      control: 'tableInsertSlicer',
      range: 'A1',
      run: ({ wb }) => {
        wb.sheet(0).addSlicer(TABLE, 'Region', {
          anchor: { fromRow: 0, fromCol: 4, toRow: 9, toCol: 7 }
        })
      }
    },
    {
      run: ({ instance }) => {
        clickItem(instance.host, 'West')
      }
    },
    {
      run: ({ instance }) => {
        clickItem(instance.host, 'North', true)
      }
    }
  ],
  copy: {
    en: {
      title: 'Filter a table with a slicer',
      body: 'A1:C7 is a table of sales rows. A slicer is a panel of buttons, one per value in a column, that filters the table.',
      steps: [
        'With a cell of the table selected, choose Table Design > Insert Slicer and pick Region. A slicer panel lists East, North and West.',
        'In the slicer, click West. The table shows only the West rows.',
        'Hold Ctrl and click North. The table shows the West and North rows.'
      ]
    },
    ja: {
      title: 'スライサーでテーブルを絞り込む',
      body: 'A1:C7 は売上の行が並んだテーブルです。スライサーは、列の値ごとにボタンが並ぶパネルで、テーブルを絞り込みます。',
      steps: [
        'テーブル内のセルを選択した状態で、テーブル デザイン → スライサーの挿入を選び、Region を選びます。East、North、West が並ぶスライサーが現れます。',
        'スライサーで West をクリックします。テーブルには West の行だけが残ります。',
        'Ctrl を押しながら North をクリックします。テーブルには West と North の行が残ります。'
      ]
    }
  }
}

export default scenario
