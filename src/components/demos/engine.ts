/**
 * Shared access to the real Formulon WASM engine for the embedded doc demos.
 *
 * Raw-engine demos share `getEngine()`. Registry builds use the pinned
 * published packages; explicit local builds alias both surfaces to the
 * prepared source snapshots.
 * The import is dynamic on purpose: `@libraz/formulon` pulls in the Emscripten
 * glue, and `@libraz/formulon-cell` touches `document` at module scope, so
 * neither may be evaluated during the SSR pass or on initial page load.
 *
 * The stub engine is never used here — a doc demo that silently computed with
 * a JS fake would be a lie about the product.
 */
import type { Formulon, NativeValue, Value } from '@libraz/formulon'
import enginePackage from '@libraz/formulon/package.json'
import type { SpreadsheetInstance } from '@libraz/formulon-cell'

type CellNamespace = typeof import('@libraz/formulon-cell')
type ToolbarNamespace = typeof import('@libraz/formulon-cell/toolbar')

/** Why the current browser context cannot run the engine. */
export type EngineBlocker = 'wasm' | 'shared-memory' | 'isolation'

/** Resolved engine plus the value tables the demos read most. */
export interface Engine {
  formulon: Formulon
  ValueKind: Formulon['ValueKind']
  WorkbookFormat: Formulon['WorkbookFormat']
  ErrorCode: Formulon['ErrorCode']
}

export type DemoLocale = 'en' | 'ja'

/**
 * Set the UI language and formula profile of a mounted demo instance. Returns `false` when the
 * switch is refused (an edit or dialog is open); the instance keeps its current language.
 */
export function setDemoLocale(instance: SpreadsheetInstance, locale: string): boolean {
  // `update` emits for every call, so an unchanged language is skipped to keep the event a change.
  if (instance.i18n.locale === locale) return true
  try {
    instance.update({ locale })
    return true
  } catch {
    return false
  }
}

/** `precedents()` / `dependents()` cap the BFS at this depth. */
export const MAX_TRACE_DEPTH = 32

let enginePromise: Promise<Engine> | null = null
let cellPromise: Promise<CellNamespace> | null = null

/**
 * Reports the first hard blocker for running the engine, or `null` when the
 * context can run it. The 0.12 default entry only needs WebAssembly.
 */
export function engineBlocker(requiresIsolation = defaultRequiresIsolation): EngineBlocker | null {
  if (typeof WebAssembly === 'undefined') return 'wasm'
  if (!requiresIsolation) return null
  if (typeof SharedArrayBuffer === 'undefined') return 'shared-memory'
  if (!globalThis.crossOriginIsolated) return 'isolation'
  return null
}

// The default entry stopped requiring shared memory at 0.12.
const [engineMajor, engineMinor] = enginePackage.version.split('.').map(Number)
const defaultRequiresIsolation = engineMajor === 0 && engineMinor < 12

/** Loads (once per page) and returns the real WASM engine. */
export function getEngine(): Promise<Engine> {
  if (enginePromise) return enginePromise
  const pending = import('@libraz/formulon').then(async (ns) => {
    const formulon = await ns.default()
    return {
      formulon,
      ValueKind: formulon.ValueKind,
      WorkbookFormat: formulon.WorkbookFormat,
      ErrorCode: formulon.ErrorCode
    }
  })
  // A failed boot must not poison later attempts, so drop the memo on reject.
  pending.catch(() => {
    if (enginePromise === pending) enginePromise = null
  })
  enginePromise = pending
  return pending
}

/** Loads (once per page) the formulon-cell surface, used only for its
 *  display-metadata tables. Browser-only: importing it in Node throws. */
export function getCellApi(): Promise<CellNamespace> {
  if (cellPromise) return cellPromise
  const pending = import('@libraz/formulon-cell')
  pending.catch(() => {
    if (cellPromise === pending) cellPromise = null
  })
  cellPromise = pending
  return pending
}

/** Loads the ribbon entry. A ribbon is mounted only by `toolbar: ribbon()`, so a demo that
 *  shows the ribbon needs this. */
export function getToolbarApi(): Promise<ToolbarNamespace> {
  return import('@libraz/formulon-cell/toolbar')
}

/** Human-readable name of a `ValueKind` ordinal (`Number`, `Error`, ...). */
export function kindLabel(engine: Engine, kind: number): string {
  const kinds = engine.ValueKind as unknown as Record<string, number>
  return Object.keys(kinds).find((key) => kinds[key] === kind) ?? String(kind)
}

/** Formats a number the way a spreadsheet cell would show it: no exponent
 *  soup for ordinary values, no float noise from the last binary digits. */
export function formatNumber(value: number): string {
  if (!Number.isFinite(value)) return String(value)
  if (Number.isInteger(value) && Math.abs(value) < 1e15) return String(value)
  return String(Number(value.toPrecision(12)))
}

/** Renders a tagged `Value` or a native read as display text. Excel errors are
 *  values, not throws, so they format to their display literal (`#DIV/0!`). */
export function formatValue(engine: Engine, value: Value | NativeValue | undefined): string {
  if (value === undefined || value === null) return ''
  if (typeof value === 'number') return formatNumber(value)
  if (typeof value === 'boolean') return value ? 'TRUE' : 'FALSE'
  if (typeof value === 'string') return value
  if ('code' in value) return engine.formulon.ErrorDisplayName[value.code]
  const { ValueKind } = engine
  if (!('kind' in value)) return kindLabel(engine, ValueKind.Array)
  switch (value.kind) {
    case ValueKind.Number:
      return formatNumber(value.number)
    case ValueKind.Bool:
      return value.boolean ? 'TRUE' : 'FALSE'
    case ValueKind.Text:
      return value.text
    case ValueKind.Error:
      return engine.formulon.ErrorDisplayName[value.errorCode]
    case ValueKind.Blank:
      return ''
    default:
      return kindLabel(engine, value.kind)
  }
}

/** `true` when the value carries an Excel error literal. */
export function isErrorValue(engine: Engine, value: Value | NativeValue | undefined): boolean {
  if (value === undefined || value === null || typeof value !== 'object') return false
  if ('code' in value) return true
  return 'kind' in value && value.kind === engine.ValueKind.Error
}

/** One-line diagnostic for a thrown failure: `InvalidArgument: <message>`. */
export function errorText(engine: Engine, error: unknown): string {
  const { formulon } = engine
  if (error instanceof formulon.FormulonError) {
    const name = formulon.enumName(formulon.StatusCode, error.code) ?? String(error.code)
    return error.message ? `${name}: ${error.message}` : name
  }
  return error instanceof Error ? error.message : String(error)
}

/** 0-based column index to its spreadsheet letter (0 → `A`, 27 → `AB`). */
export function columnLabel(col: number): string {
  let label = ''
  let n = col
  do {
    label = String.fromCharCode(65 + (n % 26)) + label
    n = Math.floor(n / 26) - 1
  } while (n >= 0)
  return label
}

/** 0-based `(row, col)` to an A1 address. */
export function cellAddress(row: number, col: number): string {
  return `${columnLabel(col)}${row + 1}`
}

let iterativeOwner: symbol | null = null

/**
 * Claims the engine's single iterative-progress callback slot. Installing a
 * callback displaces the previous one process-wide, so two demos solving at
 * once would silently steal each other's residual stream.
 */
export function acquireIterativeLock(owner: symbol): boolean {
  if (iterativeOwner !== null && iterativeOwner !== owner) return false
  iterativeOwner = owner
  return true
}

/** Releases the iterative-progress slot claimed by `owner`. */
export function releaseIterativeLock(owner: symbol): void {
  if (iterativeOwner === owner) iterativeOwner = null
}
