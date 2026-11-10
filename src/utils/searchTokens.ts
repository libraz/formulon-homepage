/**
 * Tokenisation rules shared by the build-time index generator and the in-browser query path.
 *
 * Both sides must emit the same token for the same word or a query never matches what was
 * indexed, so the rules live here once. The Japanese analyser is passed in rather than
 * imported: the generator resolves suzume from node_modules while the browser loads it lazily.
 *
 * Latin text goes through one path in every locale. An identifier is indexed whole (lower
 * case, separators removed) and as its parts, so `addPivot`, `addpivot`, `add_pivot` and
 * `pivot` all reach a page that names `addPivot`.
 */

import { stem } from './stem'

/** Per-entry cap on the keyword list used as a term-frequency surrogate. */
export const MAX_KEYWORDS = 25

/** Shortest token worth indexing, in characters. */
export const MIN_TOKEN_LENGTH = 2

/** The subset of a suzume morpheme this module reads. */
export type Morpheme = {
  pos: string
  baseForm: string
  /** Formal/light noun (こと, もの, ため...) with no topical meaning. */
  isFormalNoun?: boolean
  /** Low-information token suzume already flags as not worth weighting. */
  isLowInfo?: boolean
}

/** The subset of a suzume instance this module reads. */
export type Analyzer = {
  analyze(text: string): Morpheme[]
}

/** Tokens to index, plus the entry's most frequent terms. */
export type TokenResult = {
  unique: Set<string>
  keywords: string[]
}

/** The analyser a locale needs; only Japanese consults it. */
export type TokenizerTools = {
  analyzer?: Analyzer
}

/** English function words, dropped from both the index and the query. */
export const EN_STOP_WORDS: ReadonlySet<string> = new Set(
  `about above after again against all also and any are because been before being below between
  both but can cannot could did does doing done down during each even few for from further gets
  had has have having her here hers him his how however into its itself just let like made make
  many may might more most much must nor not now off once only other others ought our ours out
  over own per same shall she should since some such than that the their theirs them then there
  these they this those through too under until upon use used using very was were what when where
  whether which while who whom why will with within without would you your yours`.split(/\s+/)
)

/** Parts of speech that carry topical meaning in Japanese text. */
export const JA_CONTENT_POS: ReadonlySet<string> = new Set(['NOUN', 'VERB', 'ADJ', 'ADV'])

/** A single CJK ideograph is a real search term even though it is one character. */
const RE_KANJI = /[一-鿿]/
const RE_NON_ASCII = /[^ -~]/
const RE_LATIN_WORD = /[A-Za-z0-9_]+/g
const RE_CAMEL_BOUNDARY = /([a-z0-9])([A-Z])|([A-Z]+)([A-Z][a-z])/g

/** Split an identifier into lower-case parts at underscores and camelCase boundaries. */
export function identifierParts(word: string): string[] {
  return word
    .replace(RE_CAMEL_BOUNDARY, '$1$3 $2$4')
    .split(/[_\s]+/)
    .filter(Boolean)
    .map((part) => part.toLowerCase())
}

function topKeywords(freq: Map<string, number>): string[] {
  return [...freq.entries()]
    .filter(([token]) => token.length >= 3)
    .sort((a, b) => b[1] - a[1] || (a[0] < b[0] ? -1 : 1))
    .slice(0, MAX_KEYWORDS)
    .map(([token]) => token)
}

/**
 * Latin words and identifiers. Plain words are stemmed. A multi-part identifier adds its whole
 * form, and the whole form's stem, next to the stemmed parts.
 */
export function tokenizeLatin(text: string): TokenResult {
  const unique = new Set<string>()
  const freq = new Map<string, number>()
  const add = (token: string, keyword: boolean) => {
    unique.add(token)
    if (keyword) freq.set(token, (freq.get(token) ?? 0) + 1)
  }

  for (const [word] of text.matchAll(RE_LATIN_WORD)) {
    const parts = identifierParts(word)
    if (parts.length === 0) continue
    if (parts.length > 1) {
      const whole = parts.join('')
      add(whole, false)
      add(stem(whole), false)
    }
    for (const part of parts) {
      if (part.length < MIN_TOKEN_LENGTH || EN_STOP_WORDS.has(part)) continue
      add(stem(part), true)
    }
  }
  return { unique, keywords: topKeywords(freq) }
}

/**
 * Japanese: index the base form of every content-part-of-speech morpheme, so a search for 推定
 * matches 推定する. Latin morphemes are left to {@link tokenizeLatin}, which also covers the
 * identifiers suzume would split arbitrarily. Keyword extraction asks suzume which nouns are
 * formal or low-information rather than keeping a stop list beside it.
 */
export function tokenizeJapanese(analyzer: Analyzer, text: string): TokenResult {
  const latin = tokenizeLatin(text)
  const unique = new Set<string>(latin.unique)
  const freq = new Map<string, number>()

  for (const morpheme of analyzer.analyze(text)) {
    if (!RE_NON_ASCII.test(morpheme.baseForm)) continue
    const normalized = morpheme.baseForm.toLowerCase()
    if (JA_CONTENT_POS.has(morpheme.pos) && normalized.length >= MIN_TOKEN_LENGTH) {
      unique.add(normalized)
    }
    if (morpheme.pos === 'NOUN' && normalized.length === 1 && RE_KANJI.test(normalized)) {
      unique.add(normalized)
    }
    const isKeywordNoun =
      morpheme.pos === 'NOUN' &&
      normalized.length >= MIN_TOKEN_LENGTH &&
      !morpheme.isFormalNoun &&
      !morpheme.isLowInfo
    if (isKeywordNoun) freq.set(normalized, (freq.get(normalized) ?? 0) + 1)
  }

  const keywords = topKeywords(freq)
  for (const word of latin.keywords) if (keywords.length < MAX_KEYWORDS) keywords.push(word)
  return { unique, keywords }
}

/** Tokenise for a locale. Every locale but Japanese is written in a space-separated script. */
export function tokenizeText(text: string, locale: string, tools: TokenizerTools): TokenResult {
  if (locale === 'ja') {
    if (!tools.analyzer) throw new Error('Japanese tokenisation needs an analyzer')
    return tokenizeJapanese(tools.analyzer, text)
  }
  return tokenizeLatin(text)
}

/**
 * Tokens a query contributes: unique, in order, because the ranker treats the last token as the
 * one still being typed.
 */
export function tokenizeQuery(query: string, locale: string, tools: TokenizerTools): string[] {
  const tokens = [...tokenizeText(query, locale, tools).unique]
  if (tokens.length > 0) return tokens

  // Half-typed input is often classified as something the rules above drop. Fall back to the
  // raw text so prefix expansion still has a stem to grow from.
  const raw = query.trim().toLowerCase()
  return raw ? [raw] : []
}
