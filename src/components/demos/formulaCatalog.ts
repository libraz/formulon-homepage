import type { FunctionMetadata } from '@libraz/formulon'
import type { Workbook } from '@libraz/formulon-cell'
import { getCellApi, getEngine } from './engine'
import type { FormulaDescription } from './formulaHelp'

export interface FormulaCatalog {
  names: readonly string[]
  signatures: Readonly<Record<string, readonly string[]>>
  descriptions: Readonly<Record<string, FormulaDescription>>
  metadata: Readonly<Record<string, FunctionMetadata>>
  warning?: string
}

export interface FunctionSuggestion {
  token: string
  tokenStart: number
  tokenEnd: number
  matches: readonly string[]
}

export interface ActiveSignature {
  name: string
  args: readonly string[]
  activeArgIndex: number
}

// One English workbook answers completion and argument help; a Japanese one supplies the
// Japanese descriptions. Both live for the page, as the engine does.
let helpWorkbook: Workbook | null = null
let catalogPromise: Promise<FormulaCatalog> | null = null

const fallbackArguments = (metadata: FunctionMetadata | undefined): readonly string[] => {
  if (!metadata) return ['arg1', '...']
  const min = Math.max(0, metadata.minArity)
  const max = metadata.maxArity
  if (max === 0) return []
  if (max === null || max === undefined) {
    return [...Array.from({ length: min }, (_, index) => `arg${index + 1}`), '...']
  }
  return Array.from({ length: max }, (_, index) => {
    const key = `arg${index + 1}`
    return index < min ? key : `[${key}]`
  })
}

const quotedAt = (text: string, end: number): boolean => {
  let doubleQuote = false
  let singleQuote = false
  for (let i = 0; i < end; i += 1) {
    const ch = text[i] ?? ''
    const next = text[i + 1] ?? ''
    if (doubleQuote) {
      if (ch === '"') {
        if (next === '"') i += 1
        else doubleQuote = false
      }
      continue
    }
    if (singleQuote) {
      if (ch === "'") {
        if (next === "'") i += 1
        else singleQuote = false
      }
      continue
    }
    if (ch === '"') doubleQuote = true
    else if (ch === "'") singleQuote = true
  }
  return doubleQuote || singleQuote
}

const identifier = (value: string | undefined): boolean =>
  value !== undefined && /[\p{L}\p{N}_.]/u.test(value)

/**
 * Load the live engine registry and the cell package's function help. The two imports begin
 * together. A cell-package failure still leaves a useful input: function names and numbered
 * arguments come from the engine itself.
 */
export function loadFormulaCatalog(): Promise<FormulaCatalog> {
  if (catalogPromise) return catalogPromise
  const pending = Promise.allSettled([getEngine(), getCellApi()]).then(async (results) => {
    const engineResult = results[0]
    const cellResult = results[1]
    if (engineResult.status === 'rejected') throw engineResult.reason
    const { formulon } = engineResult.value
    const names = Array.from(formulon.listFunctionNames())
      .map(String)
      .sort((a, b) => a.localeCompare(b))
    const metadata: Record<string, FunctionMetadata> = {}
    for (const name of names) {
      const entry = formulon.getFunctionMetadata(name)
      if (entry) metadata[name] = entry
    }

    const signatures: Record<string, readonly string[]> = {}
    const descriptions: Record<string, FormulaDescription> = {}
    let warning: string | undefined
    try {
      if (cellResult.status === 'rejected') throw cellResult.reason
      const { Workbook } = cellResult.value
      const [en, ja] = await Promise.all([
        helpWorkbook ?? Workbook.createDefault({ locale: 'en' }),
        Workbook.createDefault({ locale: 'ja' })
      ])
      helpWorkbook = en
      for (const name of names) {
        const upper = name.toUpperCase()
        const described = en.describeFunction(name)
        signatures[upper] = described?.args.length
          ? described.args
          : fallbackArguments(metadata[name])
        const enText = described?.description ?? ''
        const jaText = ja.describeFunction(name)?.description || enText
        if (enText || jaText) descriptions[upper] = { en: enText, ja: jaText }
      }
      ja.dispose()
    } catch (error) {
      helpWorkbook = null
      for (const name of names) signatures[name.toUpperCase()] = fallbackArguments(metadata[name])
      warning = String(error)
    }
    return { names, signatures, descriptions, metadata, warning }
  })
  void pending.then(
    (loaded) => {
      if (loaded.warning && catalogPromise === pending) catalogPromise = null
    },
    () => undefined
  )
  pending.catch(() => {
    if (catalogPromise === pending) catalogPromise = null
  })
  catalogPromise = pending
  return pending
}

/** Empty until the real engine has loaded; no local copy of the function table
 * is shipped with this page. */
export const fallbackCatalog: FormulaCatalog = {
  names: [],
  signatures: {},
  descriptions: {},
  metadata: {}
}

/**
 * The workbook owns the parser. This wrapper only suppresses proposals in quoted
 * literals/sheet names and adds the complete token end needed to splice a completion into a
 * cursor that sits in the middle of a token.
 */
export function suggestFunctions(text: string, caret: number, max = 8): FunctionSuggestion | null {
  if (!helpWorkbook || !text.startsWith('=') || quotedAt(text, caret)) return null
  // The workbook offers nothing when the caret splits a name, so ask about the prefix.
  const result = helpWorkbook.suggestFunctions(text.slice(0, caret), caret, { max })
  if (!result) return null
  let tokenEnd = caret
  while (tokenEnd < text.length && identifier(text[tokenEnd])) tokenEnd += 1
  if (/^\s*!/.test(text.slice(tokenEnd))) return null
  return { token: result.token, tokenStart: result.tokenStart, tokenEnd, matches: result.names }
}

/** The innermost call around the caret, as the workbook's argument help reports it; a function
 *  the workbook has no argument labels for takes the catalog's engine-arity labels. Null outside
 *  a call. */
export function findActiveSignature(
  text: string,
  caret: number,
  signatures: Readonly<Record<string, readonly string[]>>
): ActiveSignature | null {
  const call = helpWorkbook?.functionCallAt(text, caret)
  if (!call) return null
  const args = call.args.length > 0 ? call.args : (signatures[call.name.toUpperCase()] ?? [])
  return { name: call.name, args, activeArgIndex: call.argIndex }
}
