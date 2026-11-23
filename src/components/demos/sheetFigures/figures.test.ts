import { describe, expect, it } from 'vitest'
import type { SheetFigure } from './types'

const figures = import.meta.glob<SheetFigure>(['./*.ts', '!./types.ts', '!./*.test.ts'], {
  eager: true,
  import: 'default'
})

describe.each(Object.entries(figures))('%s', (_, figure) => {
  it('has a title and body in both languages', () => {
    for (const lang of ['en', 'ja'] as const) {
      expect(figure.copy[lang].title.trim()).not.toBe('')
      expect(figure.copy[lang].body.trim()).not.toBe('')
    }
  })
})
