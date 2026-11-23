import type { Workbook } from '@libraz/formulon-cell'

/** The public scenario names used by the cell documentation pages. */
export type CellEmbedScenario =
  | 'viewer'
  | 'form'
  | 'profiles'
  | 'host-sync'
  | 'theme-locale'
  | 'overlay'

export const CELL_EMBED_LOCALES = ['en', 'ja', 'de', 'fr', 'zh', 'ko', 'th'] as const

export type CellEmbedLocale = (typeof CELL_EMBED_LOCALES)[number]

/** Every embedded sheet is deliberately small enough to stay a reading aid (A1:D6). */
export const CELL_EMBED_VIEWPORT = 'A1:D6'

/** The editable input range of the fixed form, as the A1 range fixedFormPolicy() takes. */
export const CELL_EMBED_FORM_RANGE = 'B2:C4'

const reportRows: Record<'en' | 'ja', readonly (readonly [string, number, number])[]> = {
  en: [
    ['North', 42, 1280],
    ['Central', 31, 945],
    ['South', 26, 780]
  ],
  ja: [
    ['北部', 42, 1280],
    ['中央', 31, 945],
    ['南部', 26, 780]
  ]
} as const

const formRows: Record<'en' | 'ja', readonly (readonly [string, number, number])[]> = {
  en: [
    ['Seats', 2, 120],
    ['Support', 1, 300],
    ['Training', 3, 80]
  ],
  ja: [
    ['席数', 2, 120],
    ['サポート', 1, 300],
    ['研修', 3, 80]
  ]
} as const

/** Seed one compact workbook that can be used by every embedding example. */
export function seedCellEmbedWorkbook(
  wb: Workbook,
  scenario: CellEmbedScenario,
  locale: CellEmbedLocale
): void {
  // The workbook content is intentionally bilingual; other locales are used
  // to exercise the live UI/profile switch and keep the same seed content.
  const seedLocale: 'en' | 'ja' = locale === 'ja' ? 'ja' : 'en'
  if (scenario === 'form') {
    seedForm(wb, seedLocale)
    return
  }
  seedReport(wb, seedLocale)
}

function seedReport(wb: Workbook, locale: 'en' | 'ja'): void {
  const ws = wb.sheet(0)
  const labels =
    locale === 'ja' ? ['区分', '件数', '売上', '平均'] : ['Region', 'Orders', 'Revenue', 'Average']
  ws.setValues('A1', [labels])

  reportRows[locale].forEach(([name, orders, revenue], index) => {
    const row = index + 2
    ws.setValues(`A${row}`, [[name, orders, revenue]])
    ws.setFormula(`D${row}`, `=ROUND(C${row}/B${row},2)`)
  })

  ws.setValue('A5', locale === 'ja' ? '合計' : 'Total')
  ws.setFormula('B5', '=SUM(B2:B4)')
  ws.setFormula('C5', '=SUM(C2:C4)')
  ws.setFormula('D5', '=ROUND(C5/B5,2)')

  ws.setValues('A6', [
    [locale === 'ja' ? '更新' : 'Updated', locale === 'ja' ? 'ブラウザ内' : 'In browser']
  ])
  wb.recalc()
}

function seedForm(wb: Workbook, locale: 'en' | 'ja'): void {
  const ws = wb.sheet(0)
  const labels =
    locale === 'ja' ? ['項目', '数量', '単価', '小計'] : ['Item', 'Qty', 'Price', 'Total']
  ws.setValues('A1', [labels])

  formRows[locale].forEach(([name, quantity, price], index) => {
    const row = index + 2
    ws.setValues(`A${row}`, [[name, quantity, price]])
    ws.setFormula(`D${row}`, `=B${row}*C${row}`)
  })

  ws.setValue('A5', locale === 'ja' ? '合計' : 'Total')
  ws.setFormula('B5', '=SUM(B2:B4)')
  ws.setFormula('D5', '=SUM(D2:D4)')
  ws.setValues('A6', [[locale === 'ja' ? '入力範囲' : 'Editable range', 'B2:C4']])
  wb.recalc()
}
