import type { CellFeatureScenario } from './types'

const scenario: CellFeatureScenario = {
  tab: 'view',
  height: 300,
  seed: (wb) => {
    const ws = wb.sheet(0)
    const rows: (string | number)[][] = [['Month', 'Visits', 'Orders', 'Revenue']]
    for (let i = 1; i <= 24; i++) rows.push([`M${i}`, 1000 + i * 37, 40 + i, 2000 + i * 115])
    ws.setValues('A1', rows)
    wb.recalc()
  },
  play: [
    {
      control: 'freeze',
      range: 'A2',
      run: ({ wb }) => {
        wb.sheet(0).updateView({ freezeRows: 1 })
      }
    },
    {
      control: 'viewGridlines',
      run: async ({ wb }) => {
        const ws = wb.sheet(0)
        ws.updateView({ showGridLines: false })
        await new Promise((resolve) => setTimeout(resolve, 600))
        ws.updateView({ showGridLines: true, zoomPct: 125 })
      }
    },
    {
      range: '4:6',
      run: ({ wb }) => {
        wb.sheet(0).setRowHidden('4:6', true)
      }
    }
  ],
  copy: {
    en: {
      title: 'Control how the sheet is shown',
      body: 'A1:D25 holds two years of monthly figures. The View tab changes how the sheet is displayed; the stored values stay the same.',
      steps: [
        'Select A2, then choose View > Freeze > Freeze Panes: the header row stays in view when you scroll down.',
        'Turn Gridlines off and on, and set the zoom to 125%.',
        'Select rows 4 to 6, right-click a row header and choose Hide row.'
      ]
    },
    ja: {
      title: 'シートの表示を調整する',
      body: 'A1:D25 に 2 年分の月次データがあります。表示タブはシートの見せ方だけを変え、保存される値は変わりません。',
      steps: [
        'A2 を選択し、表示 → ウィンドウ枠 → ウィンドウ枠を固定を選ぶと、下へスクロールしても見出し行が表示されたままになります。',
        '目盛線のオンとオフを切り替え、ズームを 125% にします。',
        '4 行目から 6 行目を選択し、行の見出しを右クリックして行を非表示を選びます。'
      ]
    }
  }
}

export default scenario
