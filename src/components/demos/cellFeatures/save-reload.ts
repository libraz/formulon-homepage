import { getEngine } from '../engine'
import type { CellFeatureScenario } from './types'

const scenario: CellFeatureScenario = {
  tab: 'formulas',
  height: 260,
  seed: (wb) => {
    const ws = wb.sheet(0)
    ws.setValues('A1', [
      ['Item', 'Price', 'Qty', 'Line total'],
      ['Pen', 120, 10, null],
      ['Notebook', 340, 2, null],
      ['Total', null, null, null]
    ])
    ws.setFormula('D2', '=B2*C2')
    ws.setFormula('D3', '=B3*C3')
    ws.setFormula('D4', '=SUM(D2:D3)')
    wb.recalc()
  },
  copy: {
    en: {
      title: 'Save a workbook and open it again',
      body: 'Saving writes the workbook to bytes, and opening those bytes gives a separate workbook that carries the saved values. Column F shows what that reloaded copy holds.',
      steps: [
        'Select C2, type 20 and press Enter. D2 becomes 2400 and the total becomes 3080.',
        'Save the workbook to bytes and open them as a new workbook. Column F lists the values the reloaded copy carries: 2400, 680 and 3080.',
        'Select C3, type 5 and press Enter. D3 and the total change here, while column F keeps the saved values.'
      ]
    },
    ja: {
      title: 'ワークブックを保存して開き直す',
      body: '保存するとワークブックがバイト列になり、そのバイト列を開くと、保存時の値を持つ別のワークブックになります。F 列には、開き直したワークブックが持つ値が表示されます。',
      steps: [
        'C2 を選択して 20 と入力し、Enter を押します。D2 は 2400、合計は 3080 になります。',
        'ワークブックをバイト列に保存し、それを新しいワークブックとして開きます。F 列には、開き直したワークブックが持つ 2400、680、3080 が並びます。',
        'C3 を選択して 5 と入力し、Enter を押します。D3 と合計はここで変わりますが、F 列は保存時の値のままです。'
      ]
    }
  },
  play: [
    {
      range: 'C2',
      run: ({ instance }) => {
        instance.applyChanges([{ at: 'C2', input: '20' }], { history: 'record' })
      }
    },
    {
      range: 'F1:F4',
      run: async ({ instance, wb }) => {
        const { formulon } = await getEngine()
        const bytes = wb.save().bytes
        const reloaded = formulon.Workbook.load(bytes)
        try {
          // Manual mode reads the values the file carries instead of recomputing them.
          reloaded.setCalcMode(formulon.CalcMode.Manual)
          const ws = reloaded.sheet(0)
          instance.applyChanges(
            [
              { at: 'F1', input: 'Reloaded copy' },
              { at: 'F2', input: String(ws.getValue('D2')) },
              { at: 'F3', input: String(ws.getValue('D3')) },
              { at: 'F4', input: String(ws.getValue('D4')) }
            ],
            { history: 'record' }
          )
        } finally {
          reloaded.dispose()
        }
      }
    },
    {
      range: 'C3',
      run: ({ instance }) => {
        instance.applyChanges([{ at: 'C3', input: '5' }], { history: 'record' })
      }
    }
  ]
}

export default scenario
