import { getEngine } from '../engine'
import type { CellFeatureScenario } from './types'

const scenario: CellFeatureScenario = {
  tab: 'data',
  height: 300,
  seed: (wb) => {
    const ws = wb.sheet(0)
    ws.setValues('A1', [
      ['Order', 'Status', 'Amount'],
      ['1001', 'Open', 120],
      ['1002', 'Shipped', 80],
      ['1003', 'Open', 150],
      ['1004', 'Closed', 95]
    ])
    wb.recalc()
  },
  play: [
    {
      control: 'dataValidation',
      range: 'B2:B5',
      run: async ({ instance, wb }) => {
        const { ValidationType } = (await getEngine()).formulon
        wb.sheet(0).addValidation({
          ranges: 'B2:B5',
          type: ValidationType.List,
          formula1: '"Open,Shipped,Closed"',
          showInCellDropdown: true
        })
        instance.selection.set('B2')
      }
    },
    {
      run: ({ wb }) => {
        wb.sheet(0).setValue('B2', 'Shipped')
      }
    },
    {
      control: 'filter',
      range: 'A1:C5',
      run: async ({ wb }) => {
        const { FilterKind } = (await getEngine()).formulon
        const ws = wb.sheet(0)
        ws.setAutoFilter({
          range: 'A1:C5',
          columns: [{ columnOffset: 1, kind: FilterKind.Values, values: ['Shipped'] }]
        })
        ws.applyAutoFilter()
      }
    }
  ],
  copy: {
    en: {
      title: 'Validate input and filter rows',
      body: 'B2:B5 holds order statuses. A list rule restricts what a cell accepts, and AutoFilter hides the rows you do not want.',
      steps: [
        'Select B2:B5, then choose Data > Data Validation and allow a list of Open, Shipped, Closed.',
        'Open the list in B2 and pick Shipped.',
        'Select A1:C5, choose Data > Filter, then keep only Shipped in the Status column.'
      ]
    },
    ja: {
      title: '入力を検証し、行を絞り込む',
      body: 'B2:B5 に注文の状態があります。リストの規則でセルが受け付ける値を制限し、オートフィルターで不要な行を隠せます。',
      steps: [
        'B2:B5 を選択し、データ → データの入力規則で Open, Shipped, Closed のリストを許可します。',
        'B2 のリストを開き、Shipped を選びます。',
        'A1:C5 を選択し、データ → フィルターを選んで、Status 列で Shipped だけを残します。'
      ]
    }
  }
}

export default scenario
