import { getEngine } from '../engine'
import type { CellFeatureScenario } from './types'

const scenario: CellFeatureScenario = {
  tab: 'home',
  height: 280,
  seed: (wb) => {
    const ws = wb.sheet(0)
    ws.setValues('A1', [
      ['Region', 'Sales'],
      ['North', 42],
      ['South', 88],
      ['East', 65],
      ['West', 91],
      ['Central', 54]
    ])
    wb.recalc()
  },
  play: [
    {
      control: 'conditional',
      range: 'B2:B6',
      run: async ({ instance, wb }) => {
        const { CfRuleType, ComparisonOperator, FillPattern } = (await getEngine()).formulon
        wb.sheet(0).addCfRule({
          type: CfRuleType.CellIs,
          ranges: 'B2:B6',
          operator: ComparisonOperator.GreaterThan,
          formula1: '70',
          format: { fill: { pattern: FillPattern.Solid, foreground: '#FFC7CE' } }
        })
        instance.selection.set('D2')
      }
    },
    {
      control: 'conditional',
      range: 'B2:B6',
      run: async ({ instance, wb }) => {
        const { CfRuleType, CfValueObjectType } = (await getEngine()).formulon
        wb.sheet(0).addCfRule({
          type: CfRuleType.DataBar,
          ranges: 'B2:B6',
          dataBar: {
            min: { type: CfValueObjectType.Min },
            max: { type: CfValueObjectType.Max },
            fill: '#638EC6'
          }
        })
        instance.selection.set('D2')
      }
    },
    {
      run: ({ wb }) => {
        wb.sheet(0).setValue('B3', 20)
        wb.recalc()
      }
    }
  ],
  copy: {
    en: {
      title: 'Highlight cells with a rule',
      body: 'B2:B6 holds sales per region. Conditional formatting rules are added from Home and decide how a cell is drawn without changing its value.',
      steps: [
        'Select B2:B6, then choose Home > Conditional Formatting > Highlight Cells Rules > Greater Than and enter 70.',
        'Select B2:B6 again and choose Conditional Formatting > Data Bars and pick a bar.',
        'Change a value in column B and watch the highlight and the bar follow.'
      ]
    },
    ja: {
      title: 'ルールでセルを強調する',
      body: 'B2:B6 に地域ごとの売上があります。条件付き書式のルールはホームから追加でき、値を変えずにセルの見え方を決めます。',
      steps: [
        'B2:B6 を選択し、ホーム → 条件付き書式 → セルの強調表示ルール → 指定の値より大きい…を選んで 70 を入力します。',
        'もう一度 B2:B6 を選択し、条件付き書式 → データ バーから好きなバーを選びます。',
        'B 列の値を書き換えると、強調表示とバーが追従します。'
      ]
    }
  }
}

export default scenario
