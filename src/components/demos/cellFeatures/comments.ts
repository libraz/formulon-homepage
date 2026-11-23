import type { CellFeatureScenario } from './types'

const scenario: CellFeatureScenario = {
  tab: 'review',
  height: 260,
  seed: (wb) => {
    const ws = wb.sheet(0)
    ws.setValues('A1', [
      ['Item', 'Amount'],
      ['Freight', 1280],
      ['Handling', 340],
      ['Insurance', 210]
    ])
    wb.recalc()
  },
  play: [
    {
      control: 'notesReview',
      range: 'B2',
      run: ({ wb }) => {
        wb.sheet(0).setComment('B2', { text: 'Includes customs fees' })
      }
    },
    {
      control: 'notesReview',
      run: ({ wb }) => {
        wb.sheet(0).setCommentVisible(1, 1, true)
      }
    }
  ],
  copy: {
    en: {
      title: 'Add a note to a cell',
      body: 'A1:B4 holds a small expense list. Notes attach text to a cell without changing its value.',
      steps: [
        'Select B2, then choose Review > Notes > New Note and type a note.',
        'Choose Review > Notes > Show/Hide Note to keep the note open without hovering.'
      ]
    },
    ja: {
      title: 'セルにメモを付ける',
      body: 'A1:B4 に小さな経費の一覧があります。メモは値を変えずにセルへ文章を添えます。',
      steps: [
        'B2 を選択し、校閲 → メモ → メモを挿入を選んでメモを入力します。',
        '校閲 → メモ → メモの表示/非表示を選ぶと、ポインターを合わせなくてもメモが開いたままになります。'
      ]
    }
  }
}

export default scenario
