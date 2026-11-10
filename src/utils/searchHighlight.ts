import { identifierParts } from './searchTokens'

/** A stretch of result text, flagged when it matches a word of the query. */
export type Segment = { text: string; hit: boolean }

const RE_REGEX_SPECIAL = /[.*+?^${}()|[\]\\]/g
const RE_NON_ASCII = /[^ -~]/

/**
 * Words of a query worth marking in a result: each typed word, and for an identifier its
 * parts too, so `addPivot` marks `add_pivot` and `pivot` alike. Single ASCII letters are
 * skipped; a single Japanese character is a word.
 */
export function highlightTerms(query: string): string[] {
  const terms = new Set<string>()
  for (const word of query.trim().split(/\s+/)) {
    if (!word) continue
    if (RE_NON_ASCII.test(word)) {
      terms.add(word.toLowerCase())
      continue
    }
    terms.add(word.toLowerCase())
    for (const part of identifierParts(word)) terms.add(part)
  }
  return [...terms].filter((term) => term.length >= (RE_NON_ASCII.test(term) ? 1 : 2))
}

/** Split `text` into segments, flagging every occurrence of a query term (case-insensitive). */
export function highlightSegments(text: string, query: string): Segment[] {
  const terms = highlightTerms(query).sort((a, b) => b.length - a.length)
  if (terms.length === 0 || !text) return [{ text, hit: false }]

  const pattern = new RegExp(
    `(${terms.map((t) => t.replace(RE_REGEX_SPECIAL, '\\$&')).join('|')})`,
    'gi'
  )
  const segments: Segment[] = []
  let last = 0
  for (const match of text.matchAll(pattern)) {
    const start = match.index ?? 0
    if (start > last) segments.push({ text: text.slice(last, start), hit: false })
    segments.push({ text: match[0], hit: true })
    last = start + match[0].length
  }
  if (last < text.length) segments.push({ text: text.slice(last), hit: false })
  return segments.length ? segments : [{ text, hit: false }]
}
