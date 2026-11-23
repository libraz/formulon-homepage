// Verifies the numbers the pages state against the data they come from, so a stale figure
// fails the build instead of shipping. Values come from src/data/facts.json, the generated
// snapshots src/data/limits.json and src/data/cell-options.json, and this repo's package.json.
//
// A sibling checkout (formulon, formulon-mcp, formulon-cell) is read through git when present;
// without one (CI builds the site alone) that comparison is skipped with a note, never guessed.
// The page checks below need no sibling and always run, over src/ and src/ja/ (.md, .vue, .ts).
//
// Data against its source:
//   - WASM size budgets            tools/bench/wasm_size_report.sh
//   - shipped WASM sizes           the installed @libraz/formulon binaries, when it is docsVersion
//   - function counts              tools/catalog/status.py (functionCount, functionImplemented,
//                                  functionEnvironmentBound)
//   - profile, locale and measured-profile counts   ProfileId union and tests/oracle/targets at develop
//   - category rows of compatibility/formula-coverage   tools/catalog/functions.txt and function_status.tsv
//   - MCP server version           formulon-mcp package.json on main
//   - MCP tool count               the tool rows of mcp/tools.md (en and ja)
//   (scripts/gen-limits.mjs and scripts/gen-cell-options.mjs check their own snapshots against
//   the engine and formulon-cell.)
//
// Pages against the data:
//   - engine resource ceilings and the thread cap   limits.json, next to each ceiling's wording
//   - function counts and the environment-bound count   placeholders in .md, FUNCTION_* imports in .vue
//   - profile, locale and measured-profile counts   next to their wording, with the pages that must state them
//   - category table rows          sum to the function count; notes name only functions of their section
//   - MCP server version and formulon-cell versions in install commands   facts.json / package.json
//   - formulon-cell UI dictionary count and code lists   uiLocales in cell-options.json
//   - bare MCP tool counts, WASM size budgets and approximate WASM sizes typed by hand
//
// Each family also lists the pages that must keep stating its figure, so rewording a sentence
// cannot silently drop the check.
import { execFileSync } from 'node:child_process'
import fs from 'node:fs'
import path from 'node:path'
import { fileURLToPath } from 'node:url'

const root = path.resolve(fileURLToPath(new URL('..', import.meta.url)))
const facts = JSON.parse(fs.readFileSync(path.join(root, 'src/data/facts.json'), 'utf-8'))

const problems = []
const notes = []

// --- 1. MCP tool count vs. the tool tables -----------------------------------

/** Rows whose first cell is a `formulon_*` tool name. */
function countToolRows(relPath) {
  const abs = path.join(root, relPath)
  if (!fs.existsSync(abs)) return null
  const rows = fs
    .readFileSync(abs, 'utf-8')
    .split('\n')
    .filter((line) => /^\|\s*`formulon_[a-z_]+`\s*\|/.test(line))
  return rows.length
}

for (const page of ['src/mcp/tools.md', 'src/ja/mcp/tools.md']) {
  const counted = countToolRows(page)
  if (counted === null) {
    problems.push(`${page} is missing — the MCP tool count cannot be verified.`)
    continue
  }
  if (counted !== facts.mcpToolCount) {
    problems.push(
      `${page} lists ${counted} tool rows but facts.json says mcpToolCount = ${facts.mcpToolCount}. ` +
        'Update whichever is behind.'
    )
  }
}

// --- 2. WASM size budgets vs. the core repo ----------------------------------

const CORE_SCRIPT = path.resolve(root, '../formulon/tools/bench/wasm_size_report.sh')

if (fs.existsSync(CORE_SCRIPT)) {
  const shell = fs.readFileSync(CORE_SCRIPT, 'utf-8')
  const readDefault = (name) => {
    const match = shell.match(new RegExp(`^${name}=(\\d+)`, 'm'))
    return match ? Number(match[1]) : null
  }
  const expected = {
    'wasmSizeBudget.uncompressed.softBytes': ['SOFT_CEILING', facts.wasmSizeBudget.uncompressed.softBytes],
    'wasmSizeBudget.uncompressed.hardBytes': ['HARD_CEILING', facts.wasmSizeBudget.uncompressed.hardBytes],
    'wasmSizeBudget.brotli.softBytes': ['BROTLI_SOFT_CEILING', facts.wasmSizeBudget.brotli.softBytes],
    'wasmSizeBudget.brotli.hardBytes': ['BROTLI_HARD_CEILING', facts.wasmSizeBudget.brotli.hardBytes]
  }
  for (const [field, [shellVar, ours]] of Object.entries(expected)) {
    const theirs = readDefault(shellVar)
    if (theirs === null) {
      problems.push(
        `Could not read ${shellVar} from ${CORE_SCRIPT}. The core script changed shape; ` +
          'update this check rather than dropping it.'
      )
    } else if (theirs !== ours) {
      problems.push(
        `facts.json ${field} = ${ours} but the core repo's ${shellVar} = ${theirs}. ` +
          'The core owns this number; follow it.'
      )
    }
  }
} else {
  notes.push(`Core repo not checked out beside this one — WASM budget comparison skipped.`)
}

// --- 2a. Shipped WASM sizes vs. the installed package ------------------------
// Only the package of docsVersion carries the binaries these figures describe, so an older
// installed engine skips the comparison. Brotli sizes depend on the compressor settings and
// are not recomputed here.

for (const [kind, { bytes, brotliBytes }] of Object.entries(facts.wasmShippedSize).filter(
  ([key]) => !key.startsWith('$')
)) {
  for (const [field, budget] of [
    ['bytes', facts.wasmSizeBudget.uncompressed],
    ['brotliBytes', facts.wasmSizeBudget.brotli]
  ]) {
    const value = field === 'bytes' ? bytes : brotliBytes
    if (value > budget.hardBytes)
      problems.push(`facts.json wasmShippedSize.${kind}.${field} = ${value} exceeds its hard ceiling ${budget.hardBytes}.`)
  }
}

const ENGINE_PKG = path.join(root, 'node_modules/@libraz/formulon')
const enginePkgVersion = fs.existsSync(path.join(ENGINE_PKG, 'package.json'))
  ? JSON.parse(fs.readFileSync(path.join(ENGINE_PKG, 'package.json'), 'utf-8')).version
  : null
if (enginePkgVersion === facts.docsVersion) {
  for (const [kind, file] of [
    ['serial', 'dist/formulon.wasm'],
    ['threads', 'dist/formulon_threads.wasm']
  ]) {
    const abs = path.join(ENGINE_PKG, file)
    const size = fs.existsSync(abs) ? fs.statSync(abs).size : null
    if (size !== facts.wasmShippedSize[kind].bytes)
      problems.push(
        `facts.json wasmShippedSize.${kind}.bytes = ${facts.wasmShippedSize[kind].bytes} but ` +
          `@libraz/formulon ${enginePkgVersion} ${file} is ${size ?? 'missing'}. The package owns this number; follow it.`
      )
  }
} else {
  notes.push(
    `Installed @libraz/formulon is ${enginePkgVersion ?? 'absent'}, not docsVersion ${facts.docsVersion} — shipped WASM size comparison skipped.`
  )
}

// --- 2b. Function counts vs. the core repo's catalog -------------------------

const CORE_STATUS = path.resolve(root, '../formulon/tools/catalog/status.py')

if (fs.existsSync(CORE_STATUS)) {
  try {
    const report = execFileSync('python3', [CORE_STATUS], { encoding: 'utf-8', maxBuffer: 64 << 20 })
    const recognized = report.match(/function recognition: (\d+) \/ (\d+) catalogued/)
    const availability = report.match(
      /Availability: (\d+)\/(\d+) real implementations.*?(\d+) environment-bound/
    )
    if (!recognized || !availability) {
      problems.push(
        `Could not read the function counts from ${CORE_STATUS}. The report changed shape; ` +
          'update this check rather than dropping it.'
      )
    } else {
      const expected = {
        functionCount: Number(availability[2]),
        functionImplemented: Number(availability[1]),
        functionEnvironmentBound: Number(availability[3])
      }
      for (const [field, theirs] of Object.entries(expected)) {
        if (facts[field] !== theirs)
          problems.push(
            `facts.json ${field} = ${facts[field]} but the core catalog reports ${theirs}. ` +
              'The core owns this number; follow it.'
          )
      }
    }
  } catch (error) {
    notes.push(`Core catalog report could not run (${error.message.split('\n')[0]}) — function count comparison skipped.`)
  }
} else {
  notes.push('Core repo not checked out beside this one — function count comparison skipped.')
}

// --- 2c. Engine resource ceilings written in the pages -------------------------
//
// src/data/limits.json (scripts/gen-limits.mjs) holds the ceilings. A number written next to a
// ceiling's wording must equal it, and each page known to state a ceiling must still state it,
// so rewording a sentence cannot silently drop the check.

const limits = JSON.parse(fs.readFileSync(path.join(root, 'src/data/limits.json'), 'utf-8')).limits
const BIG = '(\\d{1,3}(?:,\\d{3})+|2\\^\\d+)'
const tableRow = (first) => new RegExp(`^\\|\\s*${first}[^|]*\\|\\s*(\\d[\\d,]*)`)

// The worker ceiling of `recalcParallel` and `--threads`: "at most 8", "above 8", `2..8`, "最大 8".
const THREAD_CAP = new RegExp(
  [
    '(?:at most|capped at|up to|above|limit=)\\s+(\\d+|eight)\\b',
    '\\.\\.(\\d+)',
    '`2`[–-]`(\\d+)`',
    '(?:最大|上限)\\s*(\\d+)',
    '(\\d+) を超える',
    '`2`〜`(\\d+)`'
  ].join('|'),
  'g'
)
const THREAD_WORDS = /threadCount|--threads|recalcParallel|thread count|thread|worker|スレッド|ワーカー/gi

/** Wording that carries each ceiling. `token` captures the number, `table` matches a table row. */
const LIMIT_CLAIMS = {
  styledRangeCells: {
    token: new RegExp(`${BIG}\\s*(?:cells|セル)`, 'g'),
    keyword: /styled range|XfIndex|range-formatting|書式付きの範囲|範囲に書式を付ける|whole row or column|行全体でも列全体でもない|行全体または列全体/gi
  },
  valuesRangeCells: {
    token: new RegExp(`${BIG}\\s*(?:cells|セル)`, 'g'),
    keyword: /getValues|getTypedValues|get_values|get_typed_values/g
  },
  evaluatedArrayElements: {
    token: new RegExp(`(?:capped at|up to)\\s+${BIG}\\s+elements|${BIG}\\s*要素まで`, 'g')
  },
  paginationPages: { token: new RegExp(`${BIG}\\s*(?:pages|ページ)`, 'g') },
  pivotCacheRecordCells: {
    token: new RegExp(BIG, 'g'),
    keyword: /record slots|レコードスロット/gi,
    only: /^(?:2\^25|33,554,432)$/
  },
  extractedBytesPerEntry: {
    token: /(\d+) MiB per entry|1 エントリ (\d+) MiB/g,
    table: [tableRow('One package part, uncompressed'), tableRow('パッケージ内の 1 パーツの展開後サイズ')],
    mib: true
  },
  totalExtractedBytes: {
    token: /(\d+) MiB per load|1 回の読み込みで (\d+) MiB/g,
    table: [tableRow('All parts read during one load'), tableRow('1 回の読み込みで展開する全パーツの合計')],
    mib: true
  },
  sheetLoadCellBytes: {
    table: [tableRow('Load budget of one worksheet'), tableRow('1 ワークシートの読み込み予算')],
    mib: true
  },
  maxSchedulerThreads: {
    token: THREAD_CAP,
    keyword: THREAD_WORDS,
    files: (rel) => !/(^|\/)cli\.md$/.test(rel)
  },
  maxRecalcThreads: {
    token: THREAD_CAP,
    keyword: THREAD_WORDS,
    files: (rel) => /(^|\/)cli\.md$/.test(rel)
  },
  maxParts: { table: [tableRow('Parts in one package'), tableRow('1 パッケージのパーツ数')] },
  maxRatio: { table: [tableRow('Compression ratio of one package part'), tableRow('パッケージ内の 1 パーツの圧縮率')] }
}

/** Pages that must keep stating a ceiling, with the fewest statements per page (en; the ja page mirrors it). */
const LIMIT_PAGES = {
  styledRangeCells: {
    'compatibility/errors.md': 2, 'api/wasm.md': 2, 'api/python.md': 1, 'api/c.md': 1,
    'guides/upgrading.md': 1, 'workbook/styles.md': 2
  },
  valuesRangeCells: { 'compatibility/errors.md': 1, 'api/wasm.md': 1, 'api/python.md': 1 },
  evaluatedArrayElements: { 'workbook/dynamic-arrays.md': 1, 'compatibility/edge-cases/differences.md': 1 },
  paginationPages: { 'guides/upgrading.md': 1, 'compatibility/errors.md': 1 },
  pivotCacheRecordCells: {
    'compatibility/file-format-support.md': 2, 'compatibility/errors.md': 1, 'workbook/file-formats.md': 1
  },
  extractedBytesPerEntry: { 'compatibility/file-format-support.md': 1, 'runtimes/wasm.md': 1 },
  totalExtractedBytes: { 'compatibility/file-format-support.md': 1, 'runtimes/wasm.md': 1 },
  sheetLoadCellBytes: { 'compatibility/file-format-support.md': 1 },
  maxParts: { 'compatibility/file-format-support.md': 1 },
  maxRatio: { 'compatibility/file-format-support.md': 1 },
  maxSchedulerThreads: {
    'api/wasm.md': 3, 'compatibility/errors.md': 1, 'guides/api-conventions.md': 2, 'guides/upgrading.md': 1,
    'runtimes/wasm.md': 1, 'tasks/concurrency.md': 1, 'workbook/lifecycle.md': 2
  },
  maxRecalcThreads: { 'api/cli.md': 2, 'runtimes/cli.md': 1 }
}

const parseCount = (text) => (text === 'eight' ? 8 : text.startsWith('2^') ? 2 ** Number(text.slice(2)) : Number(text.replace(/,/g, '')))
const limitHits = new Map() // `${key}|${rel}` -> statements found

function sweepLimitClaims(rel, line, lineNo) {
  for (const [key, spec] of Object.entries(LIMIT_CLAIMS)) {
    if (spec.files && !spec.files(rel)) continue
    const found = []
    for (const re of spec.table ?? []) {
      const m = line.match(re)
      if (m) found.push(m[1])
    }
    for (const m of spec.token ? line.matchAll(spec.token) : []) {
      const text = m.slice(1).find((g) => g !== undefined)
      if (spec.only && !spec.only.test(text)) continue
      if (spec.keyword && ![...line.matchAll(spec.keyword)].some((k) => Math.abs(k.index - m.index) <= 100)) continue
      found.push(text)
    }
    for (const text of found) {
      const value = spec.mib ? parseCount(text) * 1024 * 1024 : parseCount(text)
      limitHits.set(`${key}|${rel}`, (limitHits.get(`${key}|${rel}`) ?? 0) + 1)
      if (value !== limits[key].value)
        problems.push(
          `${rel}:${lineNo} writes "${text}${spec.mib ? ' MiB' : ''}" for ${key}, but limits.json says ${limits[key].value} ` +
            `(${limits[key].source} in the engine). Update the page, or run \`yarn gen:limits\` if the engine moved.`
        )
    }
  }
}

function checkLimitCoverage() {
  for (const [key, pages] of Object.entries(LIMIT_PAGES))
    for (const [page, least] of Object.entries(pages))
      for (const rel of [`src/${page}`, `src/ja/${page}`]) {
        const have = limitHits.get(`${key}|${rel}`) ?? 0
        if (have < least)
          problems.push(
            `${rel} should state ${key} (${limits[key].value}) at least ${least} time(s) but ${have} found. ` +
              'The wording changed or the figure was dropped; keep the claim or update LIMIT_PAGES in scripts/check-facts.mjs.'
          )
      }
}

// --- 2d. Profile, locale and measured-profile counts ---------------------------
//
// The engine owns the ProfileId union (src/wasm/formulon.d.ts) and the measured targets
// (tests/oracle/targets); both are read at `develop` through git when the checkout is present.

const CORE_REPO = path.resolve(root, '../formulon')

if (fs.existsSync(path.join(CORE_REPO, '.git'))) {
  try {
    const show = (file) =>
      execFileSync('git', ['-C', CORE_REPO, 'show', `develop:${file}`], { encoding: 'utf-8', maxBuffer: 64 << 20 })
    const union = show('src/wasm/formulon.d.ts').match(/export type ProfileId =([^;]+);/)
    const ids = union ? [...union[1].matchAll(/'([a-z]+-\d+-[A-Za-z_]+)'/g)].map((m) => m[1]) : []
    const targets = execFileSync('git', ['-C', CORE_REPO, 'ls-tree', '--name-only', 'develop', 'tests/oracle/targets/'], {
      encoding: 'utf-8'
    })
      .split('\n')
      .filter(Boolean)
    if (!ids.length || !targets.length) {
      problems.push(
        'Could not read the ProfileId union or tests/oracle/targets at develop in the core repo. ' +
          'The layout changed; update this check rather than dropping it.'
      )
    } else {
      const locales = new Set(ids.map((id) => id.split('-').slice(2).join('-')))
      const expected = {
        profileCount: ids.length,
        localeCount: locales.size,
        measuredProfileCount: targets.length
      }
      for (const [field, theirs] of Object.entries(expected))
        if (facts[field] !== theirs)
          problems.push(
            `facts.json ${field} = ${facts[field]} but the core repo at develop has ${theirs} ` +
              `(${field === 'measuredProfileCount' ? 'directories under tests/oracle/targets' : 'ProfileId union in src/wasm/formulon.d.ts'}). ` +
              'The core owns this number; follow it.'
          )
    }
  } catch (error) {
    notes.push(`Core repo profile data could not be read (${error.message.split('\n')[0]}) — profile count comparison skipped.`)
  }
} else {
  notes.push('Core repo not checked out beside this one — profile count comparison skipped.')
}

const WORD_NUMBER = { fourteen: 14, fifteen: 15, Fourteen: 14, Fifteen: 15 }

/** Wording that carries each count; each regex captures the number (digits or an English word). */
const PROFILE_CLAIMS = {
  profileCount: {
    value: facts.profileCount,
    patterns: [
      /\b(\d+) (?:profiles|profile IDs|profile ids|locale profiles|ids)\b/g,
      /lists (?:all )?(?:the )?(\d+)\b/g,
      /listProfileIds\(\)\.length\) \/\/ (\d+)/g,
      /list_profile_ids\(\)\)\)\s+# (\d+)/g,
      /profile ids \((\d+)\)/g,
      /(\d+) (?:個のプロファイル|種類のプロファイル|個の ID|種類で、|個すべて(?!実測)|のロケールプロファイル|個の ID)/g,
      /計 (\d+) 種類/g,
      /、(\d+) 個）/g,
      /(\d+) 個のプロファイル ID/g,
      /プロファイルは (\d+) 個/g
    ]
  },
  localeCount: {
    value: facts.localeCount,
    patterns: [
      /(?<!other )(?<!additional )(?<!remaining )\b(\d+|[Ff]ourteen) (?:supported )?locales\b/g,
      /\bAll (\d+) are measured/g,
      /\b(?:all|All) (\d+) (?:Mac |locale )/g,
      /\b(\d+) Mac (?:Excel 365 targets|profiles|gates|locales)\b/g,
      /`1` to `(\d+)` are the supported locales/g,
      /(?<!\d)(?<!ほかの )(\d+) ロケール/g,
      /(\d+) 個すべて実測/g,
      /`1` から `(\d+)` は対応ロケール/g,
      /Mac の (\d+) ロケール/g,
      /(\d+) 個の Mac プロファイル/g,
      /Mac (\d+) プロファイル/g,
      /Mac Excel 365 の(?:ターゲット|ゲート)が (\d+) 個/g,
      /Mac Excel 365 のゲートが 現在 (\d+) 個|現在 Mac Excel 365 のゲートが (\d+) 個/g
    ]
  },
  otherLocaleCount: {
    value: facts.localeCount - 1,
    patterns: [
      /\b(?:other|additional|remaining) (\d+) (?:locales|Windows profiles|Mac gates|locale gates)\b/g,
      /\b(\d+) locale gates\b/g,
      /\b(\d+) additional Mac gates\b/g,
      /ほかの (\d+) (?:ロケール|種類の Windows|個の Windows)/g,
      /残る (\d+) 個/g,
      /残り (\d+) 個/g,
      /(\d+) 個のロケール別ゲート/g,
      /追加ゲートが現在 (\d+) 個/g,
      /ほかの (\d+) 個は/g
    ]
  },
  measuredProfileCount: {
    value: facts.measuredProfileCount,
    patterns: [/\b(Fifteen|fifteen|15) (?:are|profiles are) measured directly/g, /(\d+) 個（Mac の/g]
  }
}

/** Pages that must keep stating a count, with the fewest statements per page (en; the ja page mirrors it). */
const PROFILE_PAGES = {
  profileCount: {
    'faq.md': 1, 'why.md': 1, 'compatibility/index.md': 1, 'compatibility/model.md': 1,
    'compatibility/edge-cases.md': 2, 'compatibility/locale-profiles.md': 1, 'development/test-matrix.md': 1,
    'api/wasm.md': 1, 'api/cli.md': 1, 'api/c.md': 1, 'api/index-symbols.md': 1, 'tasks/locale.md': 3,
    'workbook/language.md': 1, '.vitepress/theme/components/HomeWhy.vue': 2
  },
  localeCount: {
    'faq.md': 2, 'why.md': 1, 'compatibility/model.md': 1, 'compatibility/edge-cases.md': 2,
    'compatibility/locale-profiles.md': 3, 'compatibility/oracle-testing.md': 1, 'development/test-matrix.md': 2,
    'mcp/install.md': 1, '.vitepress/theme/components/HomeWhy.vue': 2
  },
  otherLocaleCount: {
    'faq.md': 1, 'compatibility/model.md': 2, 'compatibility/edge-cases.md': 1,
    'compatibility/locale-profiles.md': 2, 'compatibility/oracle-testing.md': 2, 'development/test-matrix.md': 1,
    'api/wasm.md': 1, 'api/python.md': 1
  },
  measuredProfileCount: { 'compatibility/edge-cases.md': 1 }
}

const profileHits = new Map() // `${key}|${rel}` -> statements found

function sweepProfileClaims(rel, line, lineNo) {
  for (const [key, claim] of Object.entries(PROFILE_CLAIMS)) {
    const seen = new Set()
    for (const re of claim.patterns)
      for (const m of line.matchAll(re)) {
        if (seen.has(m.index)) continue
        seen.add(m.index)
        const text = m.slice(1).find((g) => g !== undefined)
        const value = WORD_NUMBER[text] ?? Number(text)
        profileHits.set(`${key}|${rel}`, (profileHits.get(`${key}|${rel}`) ?? 0) + 1)
        if (value !== claim.value)
          problems.push(
            `${rel}:${lineNo} writes "${text}" for ${key}, but ${key === 'otherLocaleCount' ? 'localeCount - 1' : key} is ${claim.value} ` +
              `in facts.json (${key === 'measuredProfileCount' ? 'tests/oracle/targets' : 'ProfileId union'} in the engine).`
          )
      }
  }
}

function checkProfileCoverage() {
  for (const [key, pages] of Object.entries(PROFILE_PAGES))
    for (const [page, least] of Object.entries(pages))
      for (const rel of page.startsWith('.vitepress/') ? [page] : [`src/${page}`, `src/ja/${page}`]) {
        const have = profileHits.get(`${key}|${rel}`) ?? 0
        if (have < least)
          problems.push(
            `${rel} should state ${key} (${PROFILE_CLAIMS[key].value}) at least ${least} time(s) but ${have} found. ` +
              'The wording changed or the figure was dropped; keep the claim or update PROFILE_PAGES in scripts/check-facts.mjs.'
          )
      }
}

// --- 2e. Per-category function table in compatibility/formula-coverage ----------
//
// Rows follow the catalog's non-empty sections (11.3.1 to 11.3.13) in order. The rows must sum to the
// function count; with the core repo present, each row's count is the size of its section in
// tools/catalog/functions.txt at develop, and a function named in a row's note must be in that
// section, with every unavailable or environment-bound name of the section listed when the
// note names any.

const CATEGORY_PAGES = {
  'src/compatibility/formula-coverage.md': /^\|\s*Category\s*\|/,
  'src/ja/compatibility/formula-coverage.md': /^\|\s*カテゴリ\s*\|/
}

function readCategoryTable(rel, header) {
  const lines = fs.readFileSync(path.join(root, rel), 'utf-8').split('\n')
  const start = lines.findIndex((line) => header.test(line))
  if (start < 0) return null
  const rows = []
  for (let i = start + 2; i < lines.length && lines[i].startsWith('|'); i++) {
    const cells = lines[i].split('|').slice(1, -1).map((cell) => cell.trim())
    rows.push({ line: i + 1, count: Number(cells[1]), note: cells[2] ?? '' })
  }
  return rows
}

/** Catalog sections (number to names) and the names whose status is not plain `implemented`. */
function readCatalogSections() {
  const show = (file) =>
    execFileSync('git', ['-C', CORE_REPO, 'show', `develop:${file}`], { encoding: 'utf-8', maxBuffer: 64 << 20 })
  const sections = new Map()
  let current = null
  for (const raw of show('tools/catalog/functions.txt').split('\n')) {
    const line = raw.trim()
    const heading = line.match(/^#\s*11\.3\.(\d+)\s/)
    if (heading) {
      current = Number(heading[1])
      sections.set(current, [])
    } else if (line && !line.startsWith('#') && current !== null) sections.get(current).push(line)
  }
  const special = new Set()
  for (const raw of show('tools/catalog/function_status.tsv').split('\n')) {
    const [name, status] = raw.split('\t')
    if (name && !name.startsWith('#') && (status === 'unavailable_stub' || status === 'environment_bound')) special.add(name)
  }
  return { sections, special }
}

let catalog = null
if (fs.existsSync(path.join(CORE_REPO, '.git'))) {
  try {
    catalog = readCatalogSections()
  } catch (error) {
    notes.push(`Core function catalog could not be read (${error.message.split('\n')[0]}) — category table comparison skipped.`)
  }
} else {
  notes.push('Core repo not checked out beside this one — category table comparison skipped.')
}

for (const [rel, header] of Object.entries(CATEGORY_PAGES)) {
  const rows = readCategoryTable(rel, header)
  if (!rows?.length) {
    problems.push(`${rel} has no category table (header ${header}).`)
    continue
  }
  const total = rows.reduce((sum, row) => sum + row.count, 0)
  if (total !== facts.functionCount)
    problems.push(`${rel} category rows sum to ${total} but facts.json functionCount = ${facts.functionCount}.`)
  if (!catalog) continue
  const sectionNumbers = [...catalog.sections].filter(([, names]) => names.length).map(([n]) => n).sort((a, b) => a - b)
  if (rows.length !== sectionNumbers.length)
    problems.push(`${rel} has ${rows.length} category rows but the catalog has ${sectionNumbers.length} sections at develop.`)
  rows.forEach((row, i) => {
    const names = catalog.sections.get(sectionNumbers[i])
    if (!names) return
    const where = `functions.txt section 11.3.${sectionNumbers[i]}`
    if (row.count !== names.length)
      problems.push(`${rel}:${row.line} says ${row.count} functions but ${where} has ${names.length} at develop.`)
    const mentioned = [...row.note.matchAll(/`([A-Z][A-Z0-9_.]*)`/g)].map((m) => m[1])
    for (const name of mentioned)
      if (!names.includes(name)) problems.push(`${rel}:${row.line} names \`${name}\`, which is not in ${where}.`)
    if (mentioned.length)
      for (const name of names.filter((n) => catalog.special.has(n)))
        if (!mentioned.includes(name))
          problems.push(`${rel}:${row.line} does not name \`${name}\`, an unavailable or environment-bound function in ${where}.`)
  })
}

// --- 2f. Package versions written in the pages -----------------------------------
//
// The MCP server version is facts.json `mcpServerVersion`, compared with the formulon-mcp
// repo's package.json on main when it is checked out. The formulon-cell versions in install
// commands describe what the site itself installs, so they are checked against this repo's
// package.json dependencies, which also works in CI.

const MCP_REPO = path.resolve(root, '../formulon-mcp')

if (fs.existsSync(path.join(MCP_REPO, '.git'))) {
  try {
    const manifest = JSON.parse(
      execFileSync('git', ['-C', MCP_REPO, 'show', 'main:package.json'], { encoding: 'utf-8' })
    )
    if (manifest.version !== facts.mcpServerVersion)
      problems.push(
        `facts.json mcpServerVersion = ${facts.mcpServerVersion} but formulon-mcp package.json on main is ${manifest.version}. ` +
          'The MCP repo owns this number; follow it.'
      )
  } catch (error) {
    notes.push(`formulon-mcp package.json could not be read (${error.message.split('\n')[0]}) — MCP version comparison skipped.`)
  }
} else {
  notes.push('formulon-mcp not checked out beside this one — MCP version comparison skipped.')
}

const siteDependencies = JSON.parse(fs.readFileSync(path.join(root, 'package.json'), 'utf-8')).dependencies
const SEMVER = '(\\d+\\.\\d+\\.\\d+)'
const MCP_VERSION_WORDING = new RegExp(
  [
    `formulon-mcp@${SEMVER}`,
    `published server is \`${SEMVER}\``,
    `cover server \`${SEMVER}\``,
    `Omit \`@${SEMVER}\``,
    `サーバー \`${SEMVER}\``,
    `現在の公開版は \`${SEMVER}\``,
    `\`@${SEMVER}\` を省略`
  ].join('|'),
  'g'
)
const CELL_VERSION_WORDING = new RegExp(`(@libraz/formulon-cell(?:-vue)?)@${SEMVER}`, 'g')
const VERSION_PAGES = {
  mcp: { 'mcp/install.md': 10, 'mcp/index.md': 1 },
  cell: { 'start/install.md': 3 }
}
const versionHits = new Map()

function sweepVersionClaims(rel, line, lineNo) {
  if (/(^|\/)mcp\//.test(rel) || line.includes('formulon-mcp@'))
    for (const m of line.matchAll(MCP_VERSION_WORDING)) {
      const version = m.slice(1).find(Boolean)
      versionHits.set(`mcp|${rel}`, (versionHits.get(`mcp|${rel}`) ?? 0) + 1)
      if (version !== facts.mcpServerVersion)
        problems.push(
          `${rel}:${lineNo} writes the MCP server version "${version}", but facts.json mcpServerVersion = ${facts.mcpServerVersion} ` +
            '(formulon-mcp package.json on main).'
        )
    }
  for (const m of line.matchAll(CELL_VERSION_WORDING)) {
    versionHits.set(`cell|${rel}`, (versionHits.get(`cell|${rel}`) ?? 0) + 1)
    if (m[2] !== siteDependencies[m[1]])
      problems.push(
        `${rel}:${lineNo} writes ${m[1]}@${m[2]}, but this site's package.json depends on ${m[1]} ${siteDependencies[m[1]]}.`
      )
  }
}

function checkVersionCoverage() {
  for (const [kind, pages] of Object.entries(VERSION_PAGES))
    for (const [page, least] of Object.entries(pages))
      for (const rel of [`src/${page}`, `src/ja/${page}`]) {
        const have = versionHits.get(`${kind}|${rel}`) ?? 0
        if (have < least)
          problems.push(
            `${rel} should state the ${kind} version at least ${least} time(s) but ${have} found. ` +
              'The wording changed or the version was dropped; keep the claim or update VERSION_PAGES in scripts/check-facts.mjs.'
          )
      }
}

// --- 2g. Built-in UI dictionaries of formulon-cell -------------------------------
//
// scripts/gen-cell-options.mjs records the dictionary files of formulon-cell (`uiLocales`) in
// src/data/cell-options.json. A count written next to "dictionaries" or "languages" in the cell
// pages must equal it, and a sentence listing the dictionaries by code must list exactly those.

const uiLocales = JSON.parse(fs.readFileSync(path.join(root, 'src/data/cell-options.json'), 'utf-8')).uiLocales
const WORD_VALUES = { five: 5, six: 6, seven: 7, eight: 8, nine: 9, ten: 10 }
const NUMBER_WORDS = Object.keys(WORD_VALUES).join('|')
const DICTIONARY_COUNT = new RegExp(
  [
    `\\b(\\d+|${NUMBER_WORDS}) (?:built-in )?(?:UI )?(?:dictionaries|languages)\\b`,
    `\\b(\\d+|${NUMBER_WORDS})-language\\b`,
    '(\\d+) つの組み込み辞書',
    '組み込み辞書は[^。]*?の (\\d+) つです',
    '(\\d+) 言語'
  ].join('|'),
  'g'
)
const DICTIONARY_LIST = /built-in dictionaries|組み込み辞書/
const DICTIONARY_PAGES = { 'cell/i18n.md': 2, 'cell/language-switching.md': 1, 'demos.md': 1, 'faq.md': 1, 'development/build-from-source.md': 1 }
const dictionaryHits = new Map()

function sweepDictionaryClaims(rel, line, lineNo) {
  if (!/^src\/(?:ja\/)?(?:cell\/|demos\.md|faq\.md|development\/build-from-source\.md)/.test(rel)) return
  for (const m of line.matchAll(DICTIONARY_COUNT)) {
    const text = m.slice(1).find(Boolean)
    dictionaryHits.set(rel, (dictionaryHits.get(rel) ?? 0) + 1)
    if ((WORD_VALUES[text] ?? Number(text)) !== uiLocales.length)
      problems.push(
        `${rel}:${lineNo} writes "${text}" built-in UI dictionaries, but formulon-cell has ${uiLocales.length} ` +
          `(${uiLocales.join(', ')}; uiLocales in src/data/cell-options.json).`
      )
  }
  if (DICTIONARY_LIST.test(line)) {
    const listed = [...line.matchAll(/`([a-z]{2})`/g)].map((m) => m[1]).sort()
    if (listed.length >= 3) dictionaryHits.set(rel, (dictionaryHits.get(rel) ?? 0) + 1)
    if (listed.length >= 3 && listed.join() !== uiLocales.join())
      problems.push(
        `${rel}:${lineNo} lists the dictionaries [${listed}] but formulon-cell has [${uiLocales}] (uiLocales in src/data/cell-options.json).`
      )
  }
}

function checkDictionaryCoverage() {
  for (const [page, least] of Object.entries(DICTIONARY_PAGES))
    for (const rel of [`src/${page}`, `src/ja/${page}`]) {
      const have = dictionaryHits.get(rel) ?? 0
      if (have < least)
        problems.push(
          `${rel} should state the UI dictionary count at least ${least} time(s) but ${have} found. ` +
            'The wording changed or the figure was dropped; keep the claim or update DICTIONARY_PAGES in scripts/check-facts.mjs.'
        )
    }
}

// --- 3. No bare tool counts left in the sources ------------------------------

const SWEEP_DIRS = ['src', '.vitepress']
const SKIP = new Set(['node_modules', 'dist', 'cache', '.git'])
const BARE_COUNT = /\b(\d{2})\s*(tools|ツール)\b/
// The environment-bound count (`CELL`, `INFO`) next to its wording, in either language.
const ENV_BOUND_LITERAL =
  /\b(\d+) environment-bound|\b(\d+) \(`CELL`, `INFO`\)|`CELL` \/ `INFO` の (\d+) 件|環境依存の (\d+) 件/
// The lookbehind skips a hyphenated figure such as SHA-512.
const BARE_FUNCTION_COUNT = new RegExp(
  `(?<![-\\w])(${facts.functionCount}|${facts.functionImplemented}|${facts.functionCount - facts.functionImplemented})\\b`
)

// WASM sizes: the budgets are read from facts.json, so a budget written out by hand, or an
// approximate download size next to "wasm", is a second copy that drifts.
const budgetFigures = (() => {
  const out = new Set()
  for (const budget of [facts.wasmSizeBudget.uncompressed, facts.wasmSizeBudget.brotli]) {
    for (const bytes of [budget.softBytes, budget.hardBytes]) {
      const mib = bytes / (1024 * 1024)
      out.add(String(bytes))
      out.add(`${mib.toFixed(2)} MiB`)
      out.add(`${Number(mib.toFixed(2))} MiB`)
      out.add(`${Math.round(bytes / 1024)} KiB`)
    }
  }
  return [...out]
})()
// Bounded on both sides so 6 MiB does not match inside 256 MiB.
const budgetPattern = (figure) =>
  new RegExp(`(?<![\\d.,])${figure.replace(/[.*+?^${}()|[\]\\]/g, '\\$&')}(?![\\d])`)
const APPROX_WASM_SIZE = /(~|≈|about|approx\w*|roughly|約)\s?\d+(\.\d+)?\s?(MB|MiB|KB|KiB|kB)\b.*wasm|wasm.*(~|≈|about|approx\w*|roughly|約)\s?\d+(\.\d+)?\s?(MB|MiB|KB|KiB|kB)\b/i

function walk(dir, out = []) {
  for (const entry of fs.readdirSync(dir, { withFileTypes: true })) {
    if (SKIP.has(entry.name)) continue
    const abs = path.join(dir, entry.name)
    if (entry.isDirectory()) walk(abs, out)
    else if (/\.(md|vue|ts)$/.test(entry.name)) out.push(abs)
  }
  return out
}

for (const dir of SWEEP_DIRS) {
  const abs = path.join(root, dir)
  if (!fs.existsSync(abs)) continue
  for (const file of walk(abs)) {
    const rel = path.relative(root, file)
    if (rel === 'src/data/facts.ts' || rel === 'scripts/check-facts.mjs') continue
    fs.readFileSync(file, 'utf-8')
      .split('\n')
      .forEach((line, i) => {
        const match = line.match(BARE_COUNT)
        if (match)
          problems.push(
            `${rel}:${i + 1} writes "${match[0].trim()}" as a literal. ` +
              'Import MCP_TOOL_COUNT from @/data/facts instead.'
          )
        const budget = budgetFigures.find((figure) => budgetPattern(figure).test(line))
        if (budget)
          problems.push(
            `${rel}:${i + 1} writes the WASM size budget "${budget}" as a literal. ` +
              'Read WASM_SIZE_BUDGET from @/data/facts, or use <SizeBudgetTable>.'
          )
        const approx = line.match(APPROX_WASM_SIZE)
        if (approx)
          problems.push(
            `${rel}:${i + 1} writes a WASM size ("${approx[0].trim().slice(0, 60)}") by hand. ` +
              'Sizes come from facts.json; drop the figure or read it from @/data/facts.'
          )
        sweepLimitClaims(rel, line, i + 1)
        sweepProfileClaims(rel, line, i + 1)
        sweepVersionClaims(rel, line, i + 1)
        sweepDictionaryClaims(rel, line, i + 1)
        // The 15-stub figure is also a plain count elsewhere, so only the two large totals and
        // the stub count next to "function" are swept.
        if (rel.endsWith('.md') || rel.endsWith('.vue')) {
          const count = line.match(BARE_FUNCTION_COUNT)
          const stubContext = rel.endsWith('.vue') ? /function|関数|stub|スタブ|remaining|other|残り|残る/i : /function|関数|stub|スタブ/i
          if (count && (count[1] !== String(facts.functionCount - facts.functionImplemented) || stubContext.test(line)))
            problems.push(
              `${rel}:${i + 1} writes the function count "${count[1]}" as a literal. ` +
                (rel.endsWith('.vue')
                  ? 'Import FUNCTION_COUNT, FUNCTION_IMPLEMENTED or FUNCTION_STUBS from @/data/facts.'
                  : 'Use {{ FUNCTION_COUNT }}, {{ FUNCTION_IMPLEMENTED }} or {{ FUNCTION_STUBS }}.')
            )
          const bound = line.match(ENV_BOUND_LITERAL)
          if (bound)
            problems.push(
              `${rel}:${i + 1} writes the environment-bound count "${bound.slice(1).find(Boolean)}" as a literal ` +
                `(facts.json functionEnvironmentBound = ${facts.functionEnvironmentBound}). ` +
                (rel.endsWith('.vue') ? 'Import FUNCTION_ENVIRONMENT_BOUND from @/data/facts.' : 'Use {{ FUNCTION_ENV_BOUND }}.')
            )
        }
      })
  }
}

checkLimitCoverage()
checkProfileCoverage()
checkVersionCoverage()
checkDictionaryCoverage()

// --- report ------------------------------------------------------------------

for (const note of notes) console.log(`note: ${note}`)

if (problems.length) {
  console.error(`\nFact check failed (${problems.length} problem(s)):\n`)
  for (const p of problems) console.error(`  ${p}`)
  console.error('')
  process.exit(1)
}

console.log(`Fact check passed: mcpToolCount = ${facts.mcpToolCount}, WASM budgets in step.`)
