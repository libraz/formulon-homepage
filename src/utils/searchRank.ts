import type { SearchEntry, SearchIndex, SearchSection } from './searchIndex'
import { type TokenizerTools, tokenizeQuery } from './searchTokens'

/**
 * Ranking half of the full-text search, free of browser and framework imports so the same
 * code runs in the page and in a Node script over a built index.
 *
 * The index holds whole tokens, so the query is tokenised with the rules the generator used
 * and scored with a TF-IDF variant: rarer terms count for more, a hit in a title or heading
 * counts for more than one in prose, and a page matching every term beats one matching half.
 * The last term is treated as still being typed and may match by prefix.
 */

/** A page the query matched, ranked. */
export type SearchResult = {
  /** Where the result navigates, including the section anchor when there is one. */
  link: string
  /** The page itself, without an anchor. */
  pageLink: string
  title: string
  description: string
  section: SearchSection
  /** The section (or API symbol) the query matched, when it is not simply the whole page. */
  heading?: { anchor: string; text: string }
  score: number
}

const TITLE_BOOST = 3
const HEADING_BOOST = 2.2
const DESC_BOOST = 1.7
const KEYWORD_BOOST = 1.6
/** A completion of what was typed counts for less than the word itself. */
const PREFIX_WEIGHT = 0.55
const MAX_PREFIX_TERMS = 16

type Expansion = { term: string; postings: number[]; weight: number }

/**
 * The postings a query token reaches: the token itself, plus the shortest indexed terms it is
 * a prefix of. The shortest completions come first as the likeliest reading of a half-typed
 * word.
 */
function expand(
  index: SearchIndex,
  terms: string[],
  token: string,
  allowPrefix: boolean
): Expansion[] {
  const out: Expansion[] = []
  const exact = index.index[token]
  if (exact) out.push({ term: token, postings: exact, weight: 1 })
  if (!allowPrefix) return out

  const prefixed = terms.filter((term) => term.length > token.length && term.startsWith(token))
  prefixed.sort((a, b) => a.length - b.length || (a < b ? -1 : 1))
  for (const term of prefixed.slice(0, MAX_PREFIX_TERMS)) {
    out.push({ term, postings: index.index[term], weight: PREFIX_WEIGHT })
  }
  return out
}

/** How many of the query's tokens a set of page tokens answers. */
function coverage(tokens: string[], reached: string[][]): number {
  return reached.filter((alternatives) => alternatives.some((term) => tokens.includes(term))).length
}

/**
 * The section a result should open at: the heading answering the most of the query, but only
 * when it is a better answer than the page title. Matching uses the terms each query token
 * actually reached, so a half-typed word points where the finished one would.
 */
function bestHeading(page: SearchEntry, reached: string[][]): SearchEntry['h'][number] | null {
  let best: SearchEntry['h'][number] | null = null
  let bestMatches = coverage(page.tt, reached)

  for (const heading of page.h) {
    const matches = coverage(heading.k, reached)
    if (matches > bestMatches) {
      best = heading
      bestMatches = matches
    }
  }
  return best
}

function rank(
  index: SearchIndex,
  terms: string[],
  keywordSets: Set<string>[],
  headingSets: Set<string>[],
  queryTokens: string[]
): SearchResult[] {
  const total = index.pages.length
  if (queryTokens.length === 0 || total === 0) return []

  const perToken = new Map<number, number[]>()
  const reached: string[][] = queryTokens.map(() => [])

  queryTokens.forEach((token, position) => {
    // The last token is the one still being typed, so it always expands; earlier ones fall
    // back to prefixes only when nothing matched exactly.
    const isLast = position === queryTokens.length - 1
    const exact = index.index[token]
    // A completion must never outscore the word actually typed.
    const cap = exact ? Math.log(1 + total / exact.length) : Number.POSITIVE_INFINITY

    for (const { term, postings, weight } of expand(index, terms, token, isLast || !exact)) {
      reached[position].push(term)
      const idf = Math.min(Math.log(1 + total / postings.length), cap)
      for (const page of postings) {
        const entry = index.pages[page]
        const field = entry.tt.includes(term)
          ? TITLE_BOOST
          : headingSets[page]?.has(term)
            ? HEADING_BOOST
            : entry.dt.includes(term)
              ? DESC_BOOST
              : 1
        const frequent = keywordSets[page]?.has(term) ? KEYWORD_BOOST : 1
        const score = idf * weight * field * frequent

        let row = perToken.get(page)
        if (!row) {
          row = new Array(queryTokens.length).fill(0)
          perToken.set(page, row)
        }
        // Best, not sum: one token cannot out-shout the rest of the query.
        if (score > row[position]) row[position] = score
      }
    }
  })

  const scored: { page: number; score: number }[] = []
  for (const [page, row] of perToken) {
    let sum = 0
    let matched = 0
    for (const score of row) {
      if (score > 0) {
        sum += score
        matched += 1
      }
    }
    // Coverage: a page matching every token outranks one matching half.
    scored.push({ page, score: sum * (matched / row.length) ** 2 })
  }
  scored.sort((a, b) => b.score - a.score || a.page - b.page)

  return scored.map(({ page, score }) => {
    const entry = index.pages[page]
    const heading = bestHeading(entry, reached)
    return {
      link: heading ? `${entry.l}#${heading.a}` : entry.l,
      pageLink: entry.l,
      title: entry.t,
      description: entry.d,
      section: entry.s,
      heading: heading ? { anchor: heading.a, text: heading.t } : undefined,
      score
    }
  })
}

type Derived = { terms: string[]; keywordSets: Set<string>[]; headingSets: Set<string>[] }

const derivedByIndex = new WeakMap<SearchIndex, Derived>()

/** Per-index lookups that every keystroke would otherwise rebuild. */
function derive(index: SearchIndex): Derived {
  let derived = derivedByIndex.get(index)
  if (!derived) {
    derived = {
      terms: Object.keys(index.index),
      // The index carries no term frequencies; each page's most frequent terms stand in.
      keywordSets: index.pages.map((page) => new Set(page.k)),
      // Every heading token of a page, flattened, for the field boost.
      headingSets: index.pages.map((page) => new Set(page.h.flatMap((heading) => heading.k)))
    }
    derivedByIndex.set(index, derived)
  }
  return derived
}

/** Rank the pages of `index` against `value`, best first. */
export function searchPages(
  index: SearchIndex,
  locale: string,
  tools: TokenizerTools,
  value: string
): SearchResult[] {
  const { terms, keywordSets, headingSets } = derive(index)
  return rank(index, terms, keywordSets, headingSets, tokenizeQuery(value, locale, tools))
}
