import type { SheetFigure } from './types'

const figure: SheetFigure = {
  height: 230,
  seed: (wb, lang) => {
    const ws = wb.sheet(0)
    ws.setValue('D1', lang === 'ja' ? '空いている' : 'Free')
    ws.setValue('F1', lang === 'ja' ? 'F4 が埋まっている' : 'F4 occupied')
    ws.setFormula('D2', '=SEQUENCE(5)')
    ws.setFormula('F2', '=SEQUENCE(5)')
    ws.setValue('F4', 42)
    wb.recalc()
  },
  copy: {
    en: {
      title: 'A spill and a blocked spill',
      body: 'D2 holds =SEQUENCE(5), and 1 to 5 fill D2:D6. F2 holds the same formula, but F4 already holds 42, so F2 shows #SPILL! and nothing is spilled: the anchor owns the whole spill range or none of it.'
    },
    ja: {
      title: '展開できる場合と、ふさがれた場合',
      body: 'D2 の =SEQUENCE(5) は、D2:D6 に 1 から 5 を展開します。F2 も同じ式ですが、F4 にすでに 42 があるため #スピル!（英語表記では #SPILL!）になり、何も展開されません。アンカーは展開範囲の全体を持つか、まったく持たないかのどちらかです。'
    }
  }
}

export default figure
