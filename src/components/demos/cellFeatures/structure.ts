import type { CellFeatureScenario } from './types'

const scenario: CellFeatureScenario = {
  tab: 'home',
  height: 300,
  seed: (wb) => {
    const ws = wb.sheet(0)
    ws.setValues('A1', [
      ['Item', 'Q1', 'Q2', 'Total'],
      ['North', 120, 150, null],
      ['South', 90, 110, null],
      ['East', 70, 95, null],
      ['Sum', null, null, null]
    ])
    ws.setFormula('D2', '=B2+C2')
    ws.setFormula('D3', '=B3+C3')
    ws.setFormula('D4', '=B4+C4')
    ws.setFormula('B5', '=SUM(B2:B4)')
    ws.setFormula('C5', '=SUM(C2:C4)')
    ws.setFormula('D5', '=SUM(D2:D4)')
    wb.recalc()
  },
  copy: {
    en: {
      title: 'Insert and delete rows and columns',
      body: 'A1:D5 holds regional figures with row and column totals. Rows and columns are inserted and deleted from the ribbon or the context menu, and the formulas that point at them follow.',
      steps: [
        'Select row 3 and choose Home > Insert > Insert Sheet Rows. A blank row opens, and the sum in B6 now reads =SUM(B2:B5).',
        'Select C2 and choose Home > Insert > Insert Sheet Columns. The Total column moves right, and the sum in E6 follows it.',
        'Select row 2 and choose Home > Delete > Delete Sheet Rows. The row is gone and the sums are recalculated without it.',
        'Select column D, the Q2 figures, and choose Home > Delete > Delete Sheet Columns. The Total formulas read the deleted cells, so D3 now shows #REF! and its formula reads =B3+#REF!.'
      ]
    },
    ja: {
      title: '行と列を挿入・削除する',
      body: 'A1:D5 に地域別の数値と、行・列の合計があります。行と列はリボンやコンテキストメニューから挿入・削除でき、それを参照する数式も追従します。',
      steps: [
        '行 3 を選択し、ホーム → 挿入 → シートの行を挿入を選びます。空白の行ができ、B6 の合計は =SUM(B2:B5) になります。',
        'C2 を選択し、ホーム → 挿入 → シートの列を挿入を選びます。Total の列が右へ動き、E6 の合計も追従します。',
        '行 2 を選択し、ホーム → 削除 → シートの行を削除を選びます。行が消え、合計はその行を除いて再計算されます。',
        'Q2 の数値がある D 列を選択し、ホーム → 削除 → シートの列を削除を選びます。Total の数式は削除されたセルを参照していたため、D3 は #REF! になり、数式は =B3+#REF! と読めます。'
      ]
    }
  },
  play: [
    {
      control: 'insertRows',
      range: 'A3:D3',
      run: ({ instance }) => {
        instance.commands.execute('insertRows')
        instance.selection.set('B6')
      }
    },
    {
      control: 'insertRows',
      range: 'C2',
      run: ({ instance, wb }) => {
        wb.sheet(0).insertColumns(2, 2)
        instance.selection.set('E6')
      }
    },
    {
      control: 'deleteRows',
      range: 'A2:E2',
      run: ({ instance }) => {
        instance.commands.execute('deleteRows')
        instance.selection.set('B5')
      }
    },
    {
      control: 'deleteRows',
      range: 'D1:D5',
      run: ({ instance, wb }) => {
        wb.sheet(0).deleteColumns(3, 3)
        instance.selection.set('D3')
      }
    }
  ]
}

export default scenario
