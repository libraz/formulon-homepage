import { existsSync, mkdirSync, readdirSync, readFileSync, statSync, writeFileSync } from 'node:fs'
import { dirname, join, relative, sep } from 'node:path'
import { fileURLToPath } from 'node:url'
import { expandPlaceholders } from '../scripts/docs-placeholders.mjs'
import { slugifyHeading, splitExplicitId } from '../scripts/slugify-heading.mjs'
import {
  type SearchEntry,
  type SearchHeading,
  type SearchIndex,
  type SearchSection,
  searchIndexRoute
} from '../src/utils/searchIndex'
import {
  type Analyzer,
  type TokenizerTools,
  tokenizeLatin,
  tokenizeText
} from '../src/utils/searchTokens'

/**
 * Build-time generator for the full-text search index, one JSON file per locale.
 *
 * The site ships an inverted index rather than a search service: every page is tokenised here
 * with the same rules the browser applies to a query. Japanese goes through suzume; Latin
 * text and identifiers go through one path in every locale. Each entry carries its headings
 * and their tokens so a hit inside a long page links to the section it matched, and the API
 * pages additionally carry the symbols their reference tables render from api-reference.json.
 */

export type SearchIndexOptions = {
  /** Absolute path to the content source directory (`src`). */
  srcDir: string
  /** Every locale the site carries, default locale included. */
  locales: string[]
  /** The locale served from the site root. */
  defaultLocale: string
}

/** Files that live next to the content but are not public routes. */
const EXCLUDED_BASENAMES = new Set(['README.md'])

/** Longest description synthesised from a page's opening prose. */
const MAX_DERIVED_DESCRIPTION = 200

const RE_HEADING = /^(#{1,3})\s+(.+?)\s*#*\s*$/
const RE_FENCE = /^\s*(```|~~~)/
const RE_FRONTMATTER = /^---\r?\n([\s\S]*?)\r?\n---\r?\n?/
const RE_QUOTED = /^(["'])([\s\S]*)\1$/
const RE_API_TABLE = /<ApiReferenceTable\b([^>]*)>/
const RE_ATTRIBUTE = /\b(surface|family|kind)="([^"]*)"/g

// ---------------------------------------------------------------------------
// Markdown reading
// ---------------------------------------------------------------------------

/** Split a page into its frontmatter fields and its body. */
function parsePage(raw: string): { data: Record<string, string>; body: string } {
  const matched = raw.match(RE_FRONTMATTER)
  if (!matched) return { data: {}, body: raw }

  const data: Record<string, string> = {}
  for (const line of matched[1].split(/\r?\n/)) {
    // Only top-level scalars are read; nested blocks are indented.
    if (!line || /^\s/.test(line)) continue
    const separator = line.indexOf(':')
    if (separator < 0) continue
    const key = line.slice(0, separator).trim()
    const value = line.slice(separator + 1).trim()
    if (value) data[key] = unquote(value)
  }
  return { data, body: raw.slice(matched[0].length) }
}

function unquote(value: string): string {
  const quoted = value.match(RE_QUOTED)
  if (!quoted) return value
  return quoted[1] === "'" ? quoted[2].replaceAll("''", "'") : quoted[2]
}

/** Remove the inline markup a heading may carry, leaving its reading text. */
function plainHeading(value: string): string {
  return value
    .replace(/`([^`]+)`/g, (_, code) => code.replace(/[<>]/g, ' '))
    .replace(/<[^>]*>/g, '')
    .replace(/\*\*([^*]+)\*\*/g, '$1')
    .replace(/\*([^*]+)\*/g, '$1')
    .replace(/\[([^\]]+)\]\([^)]*\)/g, '$1')
    .trim()
}

/**
 * Reduce markdown to the prose a reader sees. Code blocks go entirely: an identifier is
 * searchable through the prose and tables that introduce it, and indexing every sample would
 * drown the vocabulary that distinguishes one page from another.
 */
function stripMarkdown(body: string): string {
  return body
    .replace(/<script[\s\S]*?<\/script>/g, ' ')
    .replace(/<!--[\s\S]*?-->/g, ' ')
    .replace(/^```[\s\S]*?^```/gm, ' ')
    .replace(/^~~~[\s\S]*?^~~~/gm, ' ')
    .replace(/^:{3,}\s*(?:info|tip|warning|danger|details|note|code-group)?[ \t]*/gm, '')
    .replace(/`([^`]+)`/g, '$1')
    .replace(/!\[[^\]]*\]\([^)]*\)/g, ' ')
    .replace(/\[([^\]]+)\]\([^)]*\)/g, '$1')
    .replace(/<[^>]*>/g, ' ')
    .replace(/\s*\{#[^}\s]+\}/g, '')
    .replace(/^\s{0,3}#{1,6}\s+/gm, '')
    .replace(/^\s{0,3}>\s?/gm, '')
    .replace(/^\s*[-*+]\s+/gm, '')
    .replace(/^\s*\d+\.\s+/gm, '')
    .replace(/^\s*[-*_]{3,}\s*$/gm, ' ')
    .replace(/\*\*([^*]+)\*\*/g, '$1')
    .replace(/\*([^*]+)\*/g, '$1')
    .replace(/\|/g, ' ')
    .replace(/\s+/g, ' ')
    .trim()
}

/** A place in a page a result can open at. */
type Heading = { anchor: string; text: string; level: number }

/** An API reference table placed in the page, with the heading it sits under. */
type ApiTable = {
  surface: string
  family: string | null
  /** `types` for a table of exported types, which links each type to its own row. */
  types: boolean
  anchor: string | null
}

/**
 * Collect the headings a result can deep-link to, numbering repeats the way the rendered page
 * does and honouring an explicit `{#id}`. Also records where each ApiReferenceTable sits.
 */
function scanBody(body: string): { headings: Heading[]; tables: ApiTable[] } {
  const headings: Heading[] = []
  const tables: ApiTable[] = []
  const used = new Set<string>()
  let fence: string | null = null
  let current: string | null = null

  const claim = (base: string): string => {
    let candidate = base
    for (let n = 1; used.has(candidate); n++) candidate = `${base}-${n}`
    used.add(candidate)
    return candidate
  }

  for (const line of body.replace(/<script[\s\S]*?<\/script>/g, '').split(/\r?\n/)) {
    const fenced = line.match(RE_FENCE)
    if (fenced) {
      if (!fence) fence = fenced[1]
      else if (line.trim().startsWith(fence)) fence = null
      continue
    }
    if (fence) continue

    const matched = line.match(RE_HEADING)
    if (matched) {
      const { text: raw, id } = splitExplicitId(matched[2])
      const text = plainHeading(raw)
      if (!text) continue
      const anchor = id ?? claim(slugifyHeading(raw))
      if (id) used.add(id)
      headings.push({ anchor, text, level: matched[1].length })
      if (matched[1].length > 1) current = anchor
      continue
    }

    const table = line.match(RE_API_TABLE)
    if (table) {
      const attributes = new Map<string, string>()
      for (const [, key, value] of table[1].matchAll(RE_ATTRIBUTE)) attributes.set(key, value)
      const surface = attributes.get('surface')
      if (surface)
        tables.push({
          surface,
          family: attributes.get('family') ?? null,
          types: attributes.get('kind') === 'types',
          anchor: current
        })
    }
  }
  return { headings, tables }
}

/** First stretch of prose, for a page that declares no description. */
function deriveDescription(text: string): string {
  if (text.length <= MAX_DERIVED_DESCRIPTION) return text
  const cut = text.slice(0, MAX_DERIVED_DESCRIPTION)
  const lastSpace = cut.lastIndexOf(' ')
  return `${lastSpace > MAX_DERIVED_DESCRIPTION / 2 ? cut.slice(0, lastSpace) : cut}…`
}

// ---------------------------------------------------------------------------
// API reference data
// ---------------------------------------------------------------------------

type ApiSymbol = {
  name: string
  signature: string
  summary: string
  family: string
  /** Types only: the row id, and the names of a record's fields or an enum's members. */
  anchor?: string
  fields?: { name: string }[]
  members?: { name: string }[]
}

type ApiReference = {
  surfaces: Record<string, ApiSymbol[]>
  types?: Record<string, ApiSymbol[]>
}

const API_REFERENCE_FILE = 'data/api-reference.json'

/** Source files whose rules shape a cached page entry; editing one invalidates the cache. */
const RULE_FILES = [
  import.meta.url,
  new URL('../scripts/slugify-heading.mjs', import.meta.url).href,
  new URL('../src/utils/searchTokens.ts', import.meta.url).href,
  new URL('../src/utils/stem.ts', import.meta.url).href
]

function ruleStamp(): string {
  return RULE_FILES.map((url) => statSync(fileURLToPath(url)).mtimeMs).join(':')
}

function loadApiReference(srcDir: string): ApiReference {
  const file = join(srcDir, API_REFERENCE_FILE)
  if (!existsSync(file)) return { surfaces: {} }
  return JSON.parse(readFileSync(file, 'utf8')) as ApiReference
}

function apiReferenceStamp(srcDir: string): string {
  const file = join(srcDir, API_REFERENCE_FILE)
  if (!existsSync(file)) return ''
  const stats = statSync(file)
  return `${stats.mtimeMs}:${stats.size}`
}

// ---------------------------------------------------------------------------
// Route discovery
// ---------------------------------------------------------------------------

/** A markdown source file together with the route it becomes. */
type SourcePage = {
  file: string
  /** Path below the locale prefix, e.g. `api/wasm`. */
  route: string
}

function listMarkdown(dir: string, out: string[] = []): string[] {
  if (!existsSync(dir)) return out
  for (const entry of readdirSync(dir, { withFileTypes: true })) {
    const full = join(dir, entry.name)
    if (entry.isDirectory()) listMarkdown(full, out)
    else if (entry.name.endsWith('.md') && !EXCLUDED_BASENAMES.has(entry.name)) out.push(full)
  }
  return out
}

/**
 * The markdown a locale owns. The default locale is everything that is not under another
 * locale's directory; every other locale is its own directory.
 */
export function localePages(options: SearchIndexOptions, locale: string): SourcePage[] {
  const { srcDir, defaultLocale, locales } = options
  const root = locale === defaultLocale ? srcDir : join(srcDir, locale)
  const otherPrefixes = locales.filter((other) => other !== defaultLocale)

  const pages: SourcePage[] = []
  for (const file of listMarkdown(root)) {
    const route = relative(root, file).split(sep).join('/').replace(/\.md$/, '')
    if (
      locale === defaultLocale &&
      otherPrefixes.some((prefix) => route.startsWith(`${prefix}/`))
    ) {
      continue
    }
    pages.push({ file, route })
  }
  // Page order decides the index's posting numbers, so it is sorted by route.
  return pages.sort((a, b) => a.route.localeCompare(b.route))
}

const SECTION_BY_DIRECTORY: Record<string, SearchSection> = {
  api: 'api',
  runtimes: 'api',
  compatibility: 'compat',
  cell: 'cell',
  mcp: 'mcp',
  development: 'dev',
  glossary: 'dev'
}

function sectionFor(route: string): SearchSection {
  return SECTION_BY_DIRECTORY[route.split('/')[0]] ?? 'guide'
}

function routeToLink(route: string, locale: string, defaultLocale: string): string {
  const prefix = locale === defaultLocale ? '' : `/${locale}`
  if (route === 'index') return `${prefix}/`
  if (route.endsWith('/index')) return `${prefix}/${route.slice(0, -'index'.length)}`
  return `${prefix}/${route}`
}

// ---------------------------------------------------------------------------
// Index building
// ---------------------------------------------------------------------------

type CachedPage = { stamp: string; entry: SearchEntry; tokens: string[] }

/**
 * What tokenising one page produced, keyed by the file it came from. Morphological analysis
 * is the slow part of a build, so an untouched file reuses its result.
 */
export type PageCache = Map<string, CachedPage>

/** Tokenise one page, or return what a previous pass made of it. */
function readEntry(
  file: string,
  route: string,
  locale: string,
  tools: TokenizerTools,
  cache: PageCache | undefined,
  api: { reference: ApiReference; stamp: string }
): { entry: SearchEntry; tokens: string[] } {
  const stats = statSync(file)
  const stamp = `${locale}:${stats.mtimeMs}:${stats.size}:${api.stamp}:${ruleStamp()}`
  const cached = cache?.get(file)
  if (cached && cached.stamp === stamp) return { entry: cached.entry, tokens: cached.tokens }

  const { data, body: rawBody } = parsePage(readFileSync(file, 'utf8'))
  const body = expandPlaceholders(rawBody)
  const { headings, tables } = scanBody(body)
  const text = stripMarkdown(body)
  const title = data.title ?? headings.find((heading) => heading.level === 1)?.text ?? route
  const description = data.description ?? deriveDescription(text)

  const tokenize = (value: string) => tokenizeText(value, locale, tools)
  const full = tokenize(`${title} ${description} ${text}`)

  const symbolHeadings: SearchHeading[] = []
  const unique = new Set(full.unique)
  for (const table of tables) {
    const symbols = (table.types ? api.reference.types : api.reference.surfaces)?.[table.surface]
    for (const symbol of symbols ?? []) {
      if (table.family && symbol.family !== table.family) continue
      const named = tokenizeLatin(symbol.name).unique
      for (const token of named) unique.add(token)
      for (const part of [...(symbol.fields ?? []), ...(symbol.members ?? [])])
        for (const token of tokenizeLatin(part.name).unique) unique.add(token)
      for (const token of tokenizeLatin(`${symbol.signature} ${symbol.summary}`).unique) {
        unique.add(token)
      }
      // A type opens at its own row; a method at the section heading above its table.
      const anchor = symbol.anchor ?? table.anchor
      if (anchor) symbolHeadings.push({ a: anchor, t: symbol.name, k: [...named] })
    }
  }

  const entry: SearchEntry = {
    // Filled in by the caller, which knows the locale's route prefix.
    l: '',
    t: title,
    d: description,
    s: sectionFor(route),
    k: full.keywords,
    tt: [...tokenize(title).unique],
    dt: [...tokenize(description).unique],
    h: [
      ...headings
        .filter((heading) => heading.level > 1)
        .map((heading) => ({
          a: heading.anchor,
          t: heading.text,
          k: [...tokenize(heading.text).unique]
        })),
      ...symbolHeadings
    ]
  }
  const tokens = [...unique]
  cache?.set(file, { stamp, entry, tokens })
  return { entry, tokens }
}

/** Build one locale's index. `tools` must carry an analyzer for Japanese. */
export function buildSearchIndex(
  options: SearchIndexOptions,
  locale: string,
  tools: TokenizerTools,
  cache?: PageCache
): SearchIndex {
  const pages: SearchEntry[] = []
  const inverted = new Map<string, Set<number>>()
  const api = {
    reference: loadApiReference(options.srcDir),
    stamp: apiReferenceStamp(options.srcDir)
  }

  for (const source of localePages(options, locale)) {
    // The search page has no prose, and a result linking to the search itself is noise.
    if (source.route === 'search') continue

    const { entry, tokens } = readEntry(source.file, source.route, locale, tools, cache, api)
    const position = pages.length
    pages.push({ ...entry, l: routeToLink(source.route, locale, options.defaultLocale) })

    for (const token of tokens) {
      let postings = inverted.get(token)
      if (!postings) {
        postings = new Set<number>()
        inverted.set(token, postings)
      }
      postings.add(position)
    }
  }

  const index: Record<string, number[]> = {}
  for (const token of [...inverted.keys()].sort()) {
    index[token] = [...(inverted.get(token) as Set<number>)].sort((a, b) => a - b)
  }
  return { pages, index }
}

/** Read a page cache written by an earlier run, discarding an unreadable one. */
export function loadPageCache(cacheFile: string): PageCache {
  try {
    const raw = JSON.parse(readFileSync(cacheFile, 'utf8')) as Record<string, CachedPage>
    return new Map(Object.entries(raw))
  } catch {
    return new Map()
  }
}

/** Persist a page cache, dropping files that no longer exist. */
export function savePageCache(cacheFile: string, cache: PageCache): void {
  const live = [...cache.entries()].filter(([file]) => existsSync(file))
  mkdirSync(dirname(cacheFile), { recursive: true })
  writeFileSync(cacheFile, JSON.stringify(Object.fromEntries(live)))
}

/** Resolve suzume when a Japanese index is wanted. */
export async function createTokenizerTools(
  locales: string[]
): Promise<{ tools: TokenizerTools; dispose: () => void }> {
  if (!locales.includes('ja')) return { tools: {}, dispose: () => {} }

  const { Suzume } = await import('@libraz/suzume')
  const wasmPath = fileURLToPath(import.meta.resolve('@libraz/suzume/wasm'))
  const suzume = await Suzume.create({ wasmPath })
  return {
    tools: { analyzer: suzume as unknown as Analyzer },
    dispose: () => suzume.destroy()
  }
}

/** Where the per-page token cache lives inside a VitePress cache directory. */
function pageCacheFile(cacheDir: string): string {
  return join(cacheDir, 'search-pages.json')
}

/** Write one index per locale into the build output. */
export async function generateSearchIndexes(
  options: SearchIndexOptions & { outDir: string; cacheDir?: string }
): Promise<void> {
  const { tools, dispose } = await createTokenizerTools(options.locales)
  const cacheFile = options.cacheDir ? pageCacheFile(options.cacheDir) : null
  const cache = cacheFile ? loadPageCache(cacheFile) : undefined
  try {
    for (const locale of options.locales) {
      const index = buildSearchIndex(options, locale, tools, cache)
      const file = join(options.outDir, searchIndexRoute(locale).slice(1))
      mkdirSync(dirname(file), { recursive: true })
      writeFileSync(file, JSON.stringify(index))
    }
    if (cacheFile && cache) savePageCache(cacheFile, cache)
  } finally {
    dispose()
  }
}

// ---------------------------------------------------------------------------
// Dev server
// ---------------------------------------------------------------------------

type DevServerLike = {
  config: { vitepress?: { srcDir: string; cacheDir?: string } }
  middlewares: {
    use(handler: (req: { url?: string }, res: DevResponse, next: () => void) => void): void
  }
}

type DevResponse = {
  setHeader(name: string, value: string): void
  end(body: string): void
}

/**
 * Serve the index in `vitepress dev`, where nothing has been written to an output directory
 * yet. Every request rebuilds; the page cache means only edited files are re-read.
 */
export function searchIndexDevPlugin(
  options: Pick<SearchIndexOptions, 'locales' | 'defaultLocale'>
) {
  let pending: Promise<{ tools: TokenizerTools; dispose: () => void }> | null = null
  let cache: PageCache | null = null

  return {
    name: 'search-index-dev',
    apply: 'serve' as const,
    configureServer(server: DevServerLike) {
      server.middlewares.use((req, res, next) => {
        const path = (req.url ?? '').split('?')[0]
        const locale = options.locales.find((entry) => path === searchIndexRoute(entry))
        const siteConfig = server.config.vitepress
        if (!locale || !siteConfig) return next()

        const cacheFile = siteConfig.cacheDir ? pageCacheFile(siteConfig.cacheDir) : null
        cache ??= cacheFile ? loadPageCache(cacheFile) : new Map()

        pending ??= createTokenizerTools(options.locales)
        void pending.then(({ tools }) => {
          const index = buildSearchIndex(
            {
              srcDir: siteConfig.srcDir,
              locales: options.locales,
              defaultLocale: options.defaultLocale
            },
            locale,
            tools,
            cache ?? undefined
          )
          if (cacheFile && cache) savePageCache(cacheFile, cache)
          res.setHeader('content-type', 'application/json; charset=utf-8')
          res.end(JSON.stringify(index))
        })
      })
    }
  }
}
