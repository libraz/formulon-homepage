import { describe, expect, it } from 'vitest'
import { highlightSegments } from './searchHighlight'
import { identifierParts, tokenizeLatin, tokenizeQuery } from './searchTokens'
import { stem } from './stem'

describe('identifierParts', () => {
  it('splits camelCase, snake_case and C names into the same parts', () => {
    expect(identifierParts('setFieldAxis')).toEqual(['set', 'field', 'axis'])
    expect(identifierParts('set_field_axis')).toEqual(['set', 'field', 'axis'])
    expect(identifierParts('fm_sheet_add_pivot')).toEqual(['fm', 'sheet', 'add', 'pivot'])
    expect(identifierParts('getURLPath')).toEqual(['get', 'url', 'path'])
  })
})

describe('tokenizeLatin', () => {
  it('indexes an identifier whole and by its parts', () => {
    const { unique } = tokenizeLatin('wb.addPivot and ws.add_pivot')
    for (const token of ['addpivot', 'add', 'pivot']) expect(unique.has(token)).toBe(true)
  })

  it('makes every spelling of a symbol reach the same whole token', () => {
    const query = (text: string) => tokenizeQuery(text, 'en', {})
    expect(query('addPivot')).toContain('addpivot')
    expect(query('add_pivot')).toContain('addpivot')
    expect(query('addpivot')).toContain('addpivot')
    expect(query('fm_sheet_add_pivot')).toContain('fmsheetaddpivot')
  })

  it('drops English function words', () => {
    expect(tokenizeLatin('the pivot of the table').unique.has('the')).toBe(false)
  })
})

describe('stem', () => {
  it('folds plural and verb forms to one stem', () => {
    expect(stem('formats')).toBe(stem('format'))
    expect(stem('formatting')).toBe(stem('format'))
    expect(stem('calculated')).toBe(stem('calculate'))
    expect(stem('pivots')).toBe(stem('pivot'))
  })

  it('leaves short words and -ss/-us/-is endings alone', () => {
    expect(stem('use')).toBe('use')
    expect(stem('class')).toBe('class')
    expect(stem('status')).toBe('status')
  })
})

describe('highlightSegments', () => {
  it('marks identifier parts and is case-insensitive', () => {
    const marked = highlightSegments('ws.add_pivot and Pivot tables', 'addPivot')
      .filter((s) => s.hit)
      .map((s) => s.text.toLowerCase())
    expect(marked).toContain('add')
    expect(marked).toContain('pivot')
  })

  it('marks Japanese words and returns plain text for an empty query', () => {
    expect(highlightSegments('条件付き書式を追加する', '書式').filter((s) => s.hit)).toEqual([
      { text: '書式', hit: true }
    ])
    expect(highlightSegments('anything', '  ')).toEqual([{ text: 'anything', hit: false }])
  })
})
