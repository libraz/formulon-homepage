import { getEngine } from '../engine'
import type { CellFeatureScenario } from './types'

const scenario: CellFeatureScenario = {
  tab: 'insert',
  height: 300,
  seed: (wb) => {
    const ws = wb.sheet(0)
    ws.setValue('G1', 'Trend')
    ws.setValues('A1', [
      ['Product', 'Jan', 'Feb', 'Mar', 'Apr', 'May'],
      ['Alpha', 12, 15, 11, 18, 21],
      ['Beta', 30, 28, 25, 27, 22],
      ['Gamma', 8, 9, 14, 13, 19]
    ])
    wb.recalc()
  },
  play: [
    {
      run: async ({ instance, wb }) => {
        const { SparklineType } = (await getEngine()).formulon
        wb.sheet(0).addSparklineGroup({
          type: SparklineType.Line,
          sparklines: [2, 3, 4].map((row) => ({ location: `G${row}`, source: `B${row}:F${row}` }))
        })
        instance.selection.set('I2')
      }
    },
    {
      run: ({ wb }) => {
        wb.sheet(0).setValue('F2', 4)
        wb.recalc()
      }
    },
    {
      control: 'shapesInsert',
      run: ({ wb }) => {
        wb.sheet(0).addShape({
          anchor: { fromRow: 5, fromCol: 1, toRow: 9, toCol: 4 },
          presetGeometry: 'roundRect',
          fill: { color: '#FFF2CC' }
        })
      }
    }
  ],
  copy: {
    en: {
      title: 'Insert shapes and sparklines',
      body: 'B2:F4 holds monthly figures per product, with G2:G4 left for trend lines. Shapes float over the grid; sparklines live inside a cell.',
      steps: [
        'Add a line sparkline group in G2:G4 that plots each product row of B2:F4.',
        'Change a value in B2:F4 and watch the sparkline redraw.',
        'Choose Insert > Shapes, pick a shape and drag it over the grid.'
      ]
    },
    ja: {
      title: '図形とスパークラインを挿入する',
      body: 'B2:F4 に製品ごとの月次データがあり、G2:G4 は推移を示す欄です。図形はグリッドの上に配置され、スパークラインはセルの中に描かれます。',
      steps: [
        'G2:G4 に、B2:F4 の各製品の行をプロットする折れ線スパークライングループを追加します。',
        'B2:F4 の値を書き換えると、スパークラインが描き直されます。',
        '挿入 → 図形から図形を選び、グリッド上でドラッグします。'
      ]
    }
  }
}

export default scenario
