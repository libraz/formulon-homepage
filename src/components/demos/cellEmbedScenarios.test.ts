import type { Workbook } from '@libraz/formulon-cell'
import { afterEach, describe, expect, it } from 'vitest'
import { CELL_EMBED_FORM_RANGE, seedCellEmbedWorkbook } from './cellEmbedScenarios'
import { getCellApi } from './engine'

const valueAt = (workbook: Workbook, a1: string): number => {
  const value = workbook.sheet(0).getValue(a1)
  if (typeof value !== 'number') throw new Error(`Expected a number at ${a1}`)
  return value
}

describe('cell embedding workbook seeds', () => {
  let workbook: Workbook | null = null

  afterEach(() => {
    workbook?.dispose()
    workbook = null
  })

  it.each([
    ['en', 'Region', 'North', 'Total', 'In browser'],
    ['ja', '区分', '北部', '合計', 'ブラウザ内']
  ] as const)(
    'keeps the report seed and formulas in sync for %s',
    async (locale, header, firstRow, total, updated) => {
      const api = await getCellApi()
      workbook = await api.Workbook.createDefault()
      seedCellEmbedWorkbook(workbook, 'viewer', locale)

      expect(workbook.sheet(0).getValue('A1')).toBe(header)
      expect(workbook.sheet(0).getValue('A2')).toBe(firstRow)
      expect(workbook.sheet(0).getValue('A5')).toBe(total)
      expect(workbook.sheet(0).getValue('B6')).toBe(updated)
      expect(workbook.sheet(0).getFormula('D2')).toBe('=ROUND(C2/B2,2)')
      expect(workbook.sheet(0).getFormula('D5')).toBe('=ROUND(C5/B5,2)')
      expect(valueAt(workbook, 'D2')).toBe(30.48)
      expect(valueAt(workbook, 'B5')).toBe(99)
      expect(valueAt(workbook, 'C5')).toBe(3005)
      expect(valueAt(workbook, 'D5')).toBe(30.35)
    }
  )

  it.each([
    ['en', 'Item', 'Seats'],
    ['ja', '項目', '席数']
  ] as const)(
    'keeps the fixed form seed editable only inside B2:C4 for %s',
    async (locale, header, firstRow) => {
      const api = await getCellApi()
      workbook = await api.Workbook.createDefault()
      seedCellEmbedWorkbook(workbook, 'form', locale)

      expect(workbook.sheet(0).getValue('A1')).toBe(header)
      expect(workbook.sheet(0).getValue('A2')).toBe(firstRow)
      expect(valueAt(workbook, 'D2')).toBe(240)
      expect(valueAt(workbook, 'B5')).toBe(6)
      expect(valueAt(workbook, 'D5')).toBe(780)
      expect(workbook.sheet(0).getFormula('D2')).toBe('=B2*C2')

      const policy = api.fixedFormPolicy([CELL_EMBED_FORM_RANGE])
      expect(policy.editable).toEqual({ ranges: [CELL_EMBED_FORM_RANGE] })
      expect(policy.readOnly).not.toBe(true)
    }
  )
})
