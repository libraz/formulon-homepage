import type { SpreadsheetInstance, Workbook } from '@libraz/formulon-cell'
import type { RibbonTab } from '@libraz/formulon-cell/toolbar'

/** Reader-facing text of one feature demo, in one language. */
export interface CellFeatureCopy {
  title: string
  /** One or two sentences: what the sheet holds and what it lets the reader do. */
  body: string
  /** Steps the reader can take in the sheet, each one action in the ribbon, menu or grid. */
  steps: string[]
}

/** What a played step acts on: the mounted sheet and its workbook. */
export interface CellFeatureContext {
  instance: SpreadsheetInstance
  wb: Workbook
}

/** Performs one step in the mounted sheet, as the reader would through the UI. */
export type CellFeatureAction = (ctx: CellFeatureContext) => void | Promise<void>

/** One played step: what the player points at first, then the action itself. */
export interface CellFeatureStep {
  /** `data-ribbon-command` of the ribbon control the step's text names; the player points at it. */
  control?: string
  /** Range the step acts on; the player selects it before running the step. */
  range?: string
  run: CellFeatureAction
}

/**
 * One feature demo: a seeded workbook mounted with the ribbon open on `tab`.
 * Each file in this directory default-exports one of these; the file name is
 * the `feature` prop of CellFeatureDemo.
 */
export interface CellFeatureScenario {
  tab: RibbonTab
  /** Grid height in pixels, ribbon excluded. */
  height?: number
  seed: (wb: Workbook) => void
  copy: { en: CellFeatureCopy; ja: CellFeatureCopy }
  /** One step per entry of `copy.*.steps`, in the same order; the play button runs them. */
  play: CellFeatureStep[]
}
