/**
 * Layout for DiagramGrid: one or more small cell grids with column and row
 * headers, toned rectangular regions given as A1 ranges, per-cell marks, and a
 * key under each grid that names its regions.
 *
 * Panels share one grid size (the smallest that holds every range and mark of
 * every panel), so panels shown side by side line up cell for cell.
 */
import { measureText, wrapText } from '../diagramText'
import {
  CAPTION_GAP,
  CAPTION_SIZE,
  type DiagramTone,
  NARROW_MAX,
  NOTE_LEADING,
  NOTE_SIZE,
  r2
} from './diagramGeometry'

/** `card` and `alt` are the sibling accents; `outline` is an unfilled extent. */
export type GridTone = DiagramTone | 'outline'

export interface GridRegion {
  /** A1 range (`A1:C5`) or single cell (`D2`). */
  range: string
  /** Names the region in the key under the grid. */
  label: string
  tone?: GridTone
}

export interface GridMark {
  cell: string
  /** Text printed in the cell; it must fit one cell width in the mono face. */
  text: string
}

export interface GridPanel {
  /** Short mono caption above the grid. */
  title?: string
  regions: GridRegion[]
  marks?: GridMark[]
}

export const CELL_W = 48
export const CELL_H = 18
/** `.fx-value` — a mark's text size, in the mono face. */
export const MARK_SIZE = 10
const HEAD_W = 20
const HEAD_H = 14
const PANEL_GAP = 20
/** A panel is at least this wide, so a key beside a narrow grid does not wrap to slivers. */
const PANEL_MIN_W = 160
/** Space between the grid and its key, and between key rows. */
const KEY_GAP = 8
const SWATCH = 10
/** Left edge of key text, past the swatch. */
const KEY_TEXT_X = SWATCH + 6
const PAD = 2

export interface GridCellRef {
  col: number
  row: number
}

export interface GridRect {
  col1: number
  row1: number
  col2: number
  row2: number
}

/** 0-based column and row of an A1 cell; throws on anything else. */
export function parseCell(cell: string): GridCellRef {
  const m = /^([A-Za-z]{1,3})([1-9]\d*)$/.exec(cell.trim())
  if (!m) throw new Error(`DiagramGrid: "${cell}" is not an A1 cell`)
  let col = 0
  for (const ch of m[1].toUpperCase()) col = col * 26 + (ch.charCodeAt(0) - 64)
  return { col: col - 1, row: Number(m[2]) - 1 }
}

/** Corners of an A1 range or single cell, normalised so the first is top-left. */
export function parseRange(range: string): GridRect {
  const [a, b = a] = range.split(':')
  const p = parseCell(a)
  const q = parseCell(b)
  return {
    col1: Math.min(p.col, q.col),
    row1: Math.min(p.row, q.row),
    col2: Math.max(p.col, q.col),
    row2: Math.max(p.row, q.row)
  }
}

/** Column letters for a 0-based index (0 → A, 26 → AA). */
export function columnName(col: number): string {
  let n = col + 1
  let name = ''
  while (n > 0) {
    const rem = (n - 1) % 26
    name = String.fromCharCode(65 + rem) + name
    n = Math.floor((n - 1) / 26)
  }
  return name
}

export interface GridKeyEntry {
  tone: GridTone
  /** Swatch top edge, relative to the panel. */
  y: number
  lines: Array<{ y: number; text: string }>
}

export interface GridPanelScene {
  x: number
  y: number
  width: number
  height: number
  title?: string
  titleY: number
  /** Top-left of the cell area. */
  gridX: number
  gridY: number
  gridW: number
  gridH: number
  columns: Array<{ x: number; text: string }>
  rows: Array<{ y: number; text: string }>
  /** Path data for the cell rules. */
  rules: string
  regions: Array<{ x: number; y: number; w: number; h: number; tone: GridTone }>
  marks: Array<{ x: number; y: number; text: string }>
  key: GridKeyEntry[]
}

export interface GridScene {
  width: number
  height: number
  panels: GridPanelScene[]
}

const EMPTY_GRID_SCENE: GridScene = { width: 1, height: 1, panels: [] }

interface Placed {
  cols: number
  rows: number
  titled: boolean
}

function gridSize(panels: GridPanel[]): Placed {
  let cols = 1
  let rows = 1
  for (const panel of panels) {
    for (const region of panel.regions) {
      const r = parseRange(region.range)
      cols = Math.max(cols, r.col2 + 1)
      rows = Math.max(rows, r.row2 + 1)
    }
    for (const mark of panel.marks ?? []) {
      const c = parseCell(mark.cell)
      cols = Math.max(cols, c.col + 1)
      rows = Math.max(rows, c.row + 1)
    }
  }
  return { cols, rows, titled: panels.some((p) => p.title) }
}

function buildPanel(panel: GridPanel, size: Placed, x: number, y: number): GridPanelScene {
  const gridW = size.cols * CELL_W
  const gridH = size.rows * CELL_H
  const width = Math.max(HEAD_W + gridW, PANEL_MIN_W)
  const titleH = size.titled ? CAPTION_SIZE + CAPTION_GAP : 0
  const gridX = HEAD_W
  const gridY = titleH + HEAD_H

  const rules: string[] = []
  for (let c = 0; c <= size.cols; c++) {
    rules.push(`M ${r2(gridX + c * CELL_W)} ${gridY} L ${r2(gridX + c * CELL_W)} ${gridY + gridH}`)
  }
  for (let r = 0; r <= size.rows; r++) {
    rules.push(`M ${gridX} ${r2(gridY + r * CELL_H)} L ${gridX + gridW} ${r2(gridY + r * CELL_H)}`)
  }

  const regions = panel.regions.map((region) => {
    const r = parseRange(region.range)
    return {
      x: gridX + r.col1 * CELL_W + PAD / 2,
      y: gridY + r.row1 * CELL_H + PAD / 2,
      w: (r.col2 - r.col1 + 1) * CELL_W - PAD,
      h: (r.row2 - r.row1 + 1) * CELL_H - PAD,
      tone: region.tone ?? 'card'
    }
  })

  const marks = (panel.marks ?? []).map((mark) => {
    const c = parseCell(mark.cell)
    return {
      x: gridX + c.col * CELL_W + CELL_W / 2,
      y: gridY + c.row * CELL_H + CELL_H / 2 + MARK_SIZE * 0.35,
      text: mark.text
    }
  })

  let keyY = gridY + gridH + KEY_GAP
  const key = panel.regions.map((region, i) => {
    const text = wrapText(region.label, NOTE_SIZE, width - KEY_TEXT_X)
    const h = Math.max(SWATCH, text.length * NOTE_LEADING)
    const entry: GridKeyEntry = {
      tone: regions[i].tone,
      y: keyY + (h - SWATCH) / 2,
      lines: text.map((line, k) => ({
        y: keyY + k * NOTE_LEADING + NOTE_LEADING / 2 + NOTE_SIZE * 0.35,
        text: line
      }))
    }
    keyY += h + KEY_GAP / 2
    return entry
  })

  return {
    x,
    y,
    width,
    height: keyY - KEY_GAP / 2,
    title: panel.title,
    titleY: CAPTION_SIZE,
    gridX,
    gridY,
    gridW,
    gridH,
    columns: Array.from({ length: size.cols }, (_, c) => ({
      x: gridX + c * CELL_W + CELL_W / 2,
      text: columnName(c)
    })),
    rows: Array.from({ length: size.rows }, (_, r) => ({
      y: gridY + r * CELL_H + CELL_H / 2 + 3,
      text: String(r + 1)
    })),
    rules: rules.join(' '),
    regions,
    marks,
    key
  }
}

/** Panels side by side. */
export function layoutGridWide(panels: GridPanel[]): GridScene {
  if (panels.length === 0) return EMPTY_GRID_SCENE
  const size = gridSize(panels)
  let x = 0
  const built = panels.map((panel) => {
    const scene = buildPanel(panel, size, x, 0)
    x += scene.width + PANEL_GAP
    return scene
  })
  return {
    width: x - PANEL_GAP,
    height: Math.max(...built.map((p) => p.height)),
    panels: built
  }
}

/** Panels stacked in one column, for a phone-width column. */
export function layoutGridNarrow(panels: GridPanel[]): GridScene {
  if (panels.length === 0) return EMPTY_GRID_SCENE
  const size = gridSize(panels)
  let y = 0
  const built = panels.map((panel) => {
    const scene = buildPanel(panel, size, 0, y)
    y += scene.height + PANEL_GAP
    return scene
  })
  return { width: Math.max(...built.map((p) => p.width)), height: y - PANEL_GAP, panels: built }
}

/** Whether the stacked layout is worth offering: only when panels would shrink. */
export function needsNarrow(wide: GridScene, panels: GridPanel[]): boolean {
  return panels.length > 1 && wide.width > NARROW_MAX
}

/** Widest mark text of a panel set, so a test can check marks fit a cell. */
export function widestMark(panels: GridPanel[]): number {
  return Math.max(
    0,
    ...panels.flatMap((p) => (p.marks ?? []).map((m) => measureText(m.text, MARK_SIZE, true)))
  )
}
