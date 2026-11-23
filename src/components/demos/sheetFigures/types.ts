import type { Workbook } from '@libraz/formulon-cell'

/** Reader-facing text of one figure, in one language. */
export interface SheetFigureCopy {
  title: string
  /** What the sheet shows and which cell to select. */
  body: string
  /** Replaces the sheet's default hint. */
  hint?: string
}

/**
 * One read-only sheet standing in for a figure. Each file in this directory
 * default-exports one of these; the file name is the `figure` prop of SheetFigure.
 */
export interface SheetFigure {
  /** Grid height in pixels. */
  height?: number
  /** `lang` is the page language, for text the sheet itself shows. */
  seed: (wb: Workbook, lang: 'en' | 'ja') => void | Promise<void>
  copy: { en: SheetFigureCopy; ja: SheetFigureCopy }
}
