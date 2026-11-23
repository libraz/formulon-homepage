import { getEngine } from '../engine'
import type { CellFeatureScenario } from './types'

const scenario: CellFeatureScenario = {
  tab: 'insert',
  height: 400,
  seed: (wb) => {
    const ws = wb.sheet(0)
    ws.setValues('A1', [
      ['Quarter', 'Sales', 'Cost'],
      ['Q1', 120, 80],
      ['Q2', 150, 95],
      ['Q3', 90, 70],
      ['Q4', 180, 110]
    ])
    wb.recalc()
  },
  play: [
    {
      control: 'chartInsert',
      range: 'A1:C5',
      run: ({ instance }) => {
        instance.commands.execute('chartInsert')
      }
    },
    {
      run: ({ wb }) => {
        wb.sheet(0).setValue('B3', 240)
        wb.recalc()
      }
    },
    {
      run: async ({ wb }) => {
        const { ChartPlotType } = (await getEngine()).formulon
        wb.sheet(0).listCharts()[0]?.setType(0, ChartPlotType.Line)
      }
    }
  ],
  copy: {
    en: {
      title: 'Insert and edit a chart',
      body: 'A1:C5 holds quarterly sales and cost. Charts are created and edited from the ribbon, and redraw when a cell they read changes.',
      steps: [
        'Select A1:C5, then choose Insert > Chart and pick a column or line chart.',
        'Change a value in column B and watch the chart redraw.',
        'Select the chart and use Chart Design to change the type or layout.'
      ]
    },
    ja: {
      title: 'グラフを挿入して編集する',
      body: 'A1:C5 に四半期の売上と原価があります。グラフはリボンから作成・編集でき、参照しているセルが変わると描き直されます。',
      steps: [
        'A1:C5 を選択し、挿入 → グラフから縦棒か折れ線を選びます。',
        'B 列の値を書き換えると、グラフが描き直されます。',
        'グラフを選択し、グラフのデザインで種類やレイアウトを変えます。'
      ]
    }
  }
}

export default scenario
