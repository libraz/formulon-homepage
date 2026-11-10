import { withBase } from 'vitepress'
import { type Ref, ref, watch } from 'vue'
import { type SearchIndex, searchIndexRoute } from '@/utils/searchIndex'
import { searchPages } from '@/utils/searchRank'
import type { Analyzer, TokenizerTools } from '@/utils/searchTokens'

export type { SearchResult } from '@/utils/searchRank'

/**
 * Reactive query side of the full-text search. Nothing is loaded until the reader types:
 * suzume's WebAssembly and the index are fetched on the first query and cached for the session.
 */

/** Keystrokes settle before a query runs. */
const DEBOUNCE_MS = 180

const indexes = new Map<string, SearchIndex>()
let analyzerPromise: Promise<Analyzer> | null = null

async function loadAnalyzer(): Promise<Analyzer> {
  analyzerPromise ??= (async () => {
    const [{ Suzume }, { default: wasmPath }] = await Promise.all([
      import('@libraz/suzume'),
      // Vite resolves this to the hashed asset URL the WebAssembly is served from.
      import('@libraz/suzume/wasm?url')
    ])
    return (await Suzume.create({ wasmPath })) as unknown as Analyzer
  })()
  return analyzerPromise
}

async function loadTokenizerTools(locale: string): Promise<TokenizerTools> {
  return locale === 'ja' ? { analyzer: await loadAnalyzer() } : {}
}

async function loadIndex(locale: string): Promise<SearchIndex> {
  const loaded = indexes.get(locale)
  if (loaded) return loaded

  const response = await fetch(withBase(searchIndexRoute(locale)))
  if (!response.ok) throw new Error(`Search index unavailable: ${response.status}`)
  const index = (await response.json()) as SearchIndex
  indexes.set(locale, index)
  return index
}

/**
 * Reactive search bound to a locale. `hasError` is kept apart from an empty result list: a
 * query that found nothing and a query that could not run read very differently.
 */
export function useSearch(locale: Ref<string>) {
  const query = ref('')
  const results = ref<SearchResult[]>([])
  const isLoading = ref(false)
  const hasError = ref(false)
  let debounce: ReturnType<typeof setTimeout> | null = null
  // Only the newest run may clear the loading flag, or a superseded one would end it early.
  let latestRun = 0

  async function run(value: string) {
    const thisRun = ++latestRun
    if (!value.trim()) {
      results.value = []
      isLoading.value = false
      return
    }
    isLoading.value = true
    hasError.value = false
    try {
      const current = locale.value
      const index = await loadIndex(current)
      const tools = await loadTokenizerTools(current)

      // The locale can change while the WebAssembly loads; a stale run would overwrite the
      // newer locale's results.
      if (locale.value !== current || query.value !== value) return
      results.value = searchPages(index, current, tools, value)
    } catch (error) {
      console.error('Search failed:', error)
      hasError.value = true
      results.value = []
    } finally {
      if (thisRun === latestRun) isLoading.value = false
    }
  }

  watch(query, (value) => {
    if (debounce) clearTimeout(debounce)
    if (!value.trim()) {
      latestRun++
      results.value = []
      hasError.value = false
      isLoading.value = false
      return
    }
    // Pending from the first keystroke, so the debounce window never reads as "no results".
    isLoading.value = true
    debounce = setTimeout(() => run(value), DEBOUNCE_MS)
  })

  watch(locale, () => {
    if (query.value.trim()) run(query.value)
  })

  return { query, results, isLoading, hasError }
}
