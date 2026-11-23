import { getEngine } from '../engine'
import type { CellFeatureScenario } from './types'

const GROUP = 0

const scenario: CellFeatureScenario = {
  tab: 'insert',
  height: 300,
  seed: (wb) => {
    const ws = wb.sheet(0)
    ws.setValues('A1', [['Region', 'Jan', 'Feb', 'Mar', 'Apr', 'May', 'Jun', 'Trend']])
    ws.setValues('A2', [
      ['North', 12, 18, -6, 24, 9, 30],
      ['South', 20, -4, 15, 8, -10, 22],
      ['East', 5, 9, 14, 11, 19, 25]
    ])
    ws.setColumnWidth('B:G', 6)
    ws.setColumnWidth('H:H', 16)
    wb.recalc()
  },
  play: [
    {
      range: 'H2:H4',
      run: async ({ wb }) => {
        const { SparklineType } = (await getEngine()).formulon
        wb.sheet(0).addSparklineGroup({
          type: SparklineType.Line,
          sparklines: [2, 3, 4].map((row) => ({ location: `H${row}`, source: `B${row}:G${row}` }))
        })
      }
    },
    {
      range: 'H2:H4',
      run: async ({ wb }) => {
        const { SparklineType } = (await getEngine()).formulon
        wb.sheet(0).updateSparklineGroup(GROUP, { type: SparklineType.Column })
      }
    },
    {
      range: 'H2:H4',
      run: async ({ wb }) => {
        const { SparklineType } = (await getEngine()).formulon
        wb.sheet(0).updateSparklineGroup(GROUP, { type: SparklineType.Stacked })
      }
    },
    {
      control: 'shapesInsert',
      run: ({ wb }) => {
        wb.sheet(0).addShape({
          anchor: { fromRow: 5, fromCol: 1, toRow: 9, toCol: 4 },
          presetGeometry: 'roundRect',
          fill: { color: '#4472C4' }
        })
      }
    },
    {
      run: ({ wb }) => {
        wb.sheet(0).listShapes()[0].update({ presetGeometry: 'ellipse' })
      }
    },
    {
      run: ({ wb }) => {
        wb.sheet(0).listShapes()[0].update({ text: 'Approved' })
      }
    }
  ],
  copy: {
    en: {
      title: 'Change a sparkline type and a shape in place',
      body: 'H2:H4 will hold one sparkline per region over B2:G4. An existing sparkline group or shape can be edited without being drawn again.',
      steps: [
        'Add a line sparkline group in H2:H4 that plots each row of B2:G4.',
        'Change the group type to Column. The same cells now draw bars.',
        'Change the group type to Win/Loss. Each point shows only whether it is above or below zero.',
        'Choose Insert > Shapes and add a rounded rectangle below the data.',
        'Change the shape to an ellipse. Its position and fill stay as they were.',
        'Type Approved into the shape.'
      ]
    },
    ja: {
      title: 'スパークラインの種類と図形をその場で変える',
      body: 'H2:H4 には B2:G4 の各行に対応するスパークラインが入ります。作成済みのスパークライングループや図形は、描き直さずに編集できます。',
      steps: [
        'H2:H4 に、B2:G4 の各行をプロットする折れ線スパークライングループを追加します。',
        'グループの種類を縦棒に変えます。同じセルが棒グラフで描かれます。',
        'グループの種類を勝敗に変えます。各点は 0 より上か下かだけを示します。',
        '挿入 → 図形で、データの下に角丸四角形を追加します。',
        '図形を楕円に変えます。位置と塗りつぶしはそのままです。',
        '図形に Approved と入力します。'
      ]
    }
  }
}

export default scenario
