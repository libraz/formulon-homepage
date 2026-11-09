// Generates src/data/api-reference.json from one immutable engine commit, so
// the WASM / Python / C reference tables cannot drift from the source.
//
// Inputs, each parsed by a focused reader for the file's known shape:
//   wasm    src/wasm/formulon.d.ts (the Formulon surface, the Workbook static
//           factories, and the Workbook and Sheet interfaces)
//   python  $FORMULON_SRC/packages/python/formulon/{__init__,_workbook,_sheet,
//           _table,_pivot,_pivot_cache,_drawing,_metadata}.py: signatures and
//           docstrings of the public module functions and of the Workbook,
//           Sheet and handle classes
//   c       $FORMULON_SRC/src/c_api/formulon_c.h (every FM_API declaration)
//   ledger  $FORMULON_SRC/tools/api/names.yaml (the public-name ledger); the symbol
//           index joins the JavaScript, Python and C names of one ledger entry
//           into one row
//
// Every WASM and Python symbol names the object it belongs to (Formulon,
// Workbook, Sheet or a handle class): `owner` holds the object and `name`
// carries its conventional variable (`formulon.`, `wb.`, `ws.`, `pivot.`), so
// the pages can tell `ws.setNumber` from `wb.save`. A handle class is its own
// family, decided by the owner; every other symbol is assigned to exactly one
// family by the ordered FAMILIES table.
// `--check` regenerates all surfaces from the recorded commit when that commit
// is available. The checkout is optional (Cloudflare builds the site alone),
// so without it the committed snapshot and its page-family coverage are still
// validated. Use `--ref <full commit>` to generate a new release snapshot.
import { execFileSync } from 'node:child_process'
import fs from 'node:fs'
import path from 'node:path'
import { fileURLToPath } from 'node:url'

const root = path.resolve(fileURLToPath(new URL('..', import.meta.url)))
const OUT = path.join(root, 'src/data/api-reference.json')
const FACTS = path.join(root, 'src/data/facts.json')
const SRC = path.resolve(root, process.env.FORMULON_SRC ?? '../formulon')
const REPOSITORY = 'https://github.com/libraz/formulon'
const WASM_DTS = 'src/wasm/formulon.d.ts'
const PY_DIR = 'packages/python/formulon'
const C_HEADER = 'src/c_api/formulon_c.h'
const LEDGER = 'tools/api/names.yaml'
const SOURCE_FILES = {
  wasm: [WASM_DTS],
  python: [
    `${PY_DIR}/__init__.py`,
    `${PY_DIR}/_workbook.py`,
    `${PY_DIR}/_sheet.py`,
    `${PY_DIR}/_table.py`,
    `${PY_DIR}/_pivot.py`,
    `${PY_DIR}/_pivot_cache.py`,
    `${PY_DIR}/_drawing.py`,
    `${PY_DIR}/_metadata.py`
  ],
  c: [C_HEADER]
}
const REQUIRED_SURFACES = Object.keys(SOURCE_FILES)
// Objects a WASM or Python symbol can belong to, and the variable the pages use for each.
const OWNERS = {
  Formulon: 'formulon',
  Workbook: 'wb',
  Sheet: 'ws',
  Table: 'table',
  Pivot: 'pivot',
  PivotCache: 'cache',
  Drawing: 'drawing',
  Picture: 'picture',
  Chart: 'chart',
  Shape: 'shape',
  Slicer: 'slicer',
  WorkbookOoxml: 'wb.ooxml',
  SheetOoxml: 'ws.ooxml'
}
// Handle classes: the family of a member is its owner class, and the Python class lives in `file`.
const HANDLES = {
  Table: { family: 'table', file: '_table.py' },
  Pivot: { family: 'pivot', file: '_pivot.py' },
  PivotCache: { family: 'pivot-cache', file: '_pivot_cache.py' },
  Drawing: { family: 'drawing', file: '_drawing.py' },
  Picture: { family: 'picture', file: '_drawing.py' },
  Chart: { family: 'chart', file: '_drawing.py' },
  Shape: { family: 'shape', file: '_drawing.py' },
  Slicer: { family: 'slicer', file: '_drawing.py' },
  WorkbookOoxml: { family: 'ooxml', file: '_workbook.py' },
  SheetOoxml: { family: 'ooxml', file: '_sheet.py' }
}
const OWNED_SURFACES = ['wasm', 'python']
const docsVersion = JSON.parse(fs.readFileSync(FACTS, 'utf-8')).docsVersion
const PAGES = {
  wasm: ['src/api/wasm.md', 'src/ja/api/wasm.md'],
  python: ['src/api/python.md', 'src/ja/api/python.md'],
  c: ['src/api/c.md', 'src/ja/api/c.md']
}

// Family ids in page order. `match` runs against the normalized snake_case name
// (surface prefixes such as `fm_`, `sheet_`, `Module.` removed).
const FAMILIES = [
  {
    id: 'library',
    match:
      /^(create_formulon|enum_name|version|version_string|library_version|status_string|error_display_name|(get_)?last_(parse_)?error(_\w+)?|set_log_\w+|buffer_free|buffer_destroy|get_(version|version_number|status_name|error_display_name))$/
  },
  {
    id: 'lifecycle',
    match:
      /^(create|create_default|create_empty|create_for_profile|load|load_bytes|destroy|delete|close|is_valid|memory_usage|get_memory_usage|save|save_as|save_with_diagnostics|read_diagnostics|get_diagnostics|(get_|list_|iter_|has_)?passthroughs?(_\w+)?|dispose|disposed|closed|(get|set)_file_name)$/
  },
  {
    id: 'sheets',
    match:
      /^(add|remove|rename|move|copy)_sheet$|^list_sheets$|^has_sheet$|^sheet$|^(get_)?sheet_(count|name|index)$|^(insert|delete)_(rows|cols|columns|cells)$|active_sheet$|^(name|index|workbook|rename|move)$/
  },
  {
    id: 'cells',
    match:
      /^to_native$|^convert_(civil_to_serial|serial_to_civil)$|^(get_|list_|iter_)?(typed_value|date|used_range|rows)s?$|^(set|get)_(number|bool|error|text|blank|formula|value)|formula_r1_?c1|^get_formula$|cell_count|cell_at|^(iter|list)_cells$|lambda_text|phonetic|cells_in_range|^cell_range_|^(get|set)$|array_formula|value_array_|^(parse|format)_reference$/
  },
  {
    id: 'calculation',
    match: /recalc|iterative|calc_mode|pinned_now|data_table|full_precision|calc_on_save|ref_mode|date1904|dirty_cells/
  },
  {
    id: 'evaluation',
    match: /^eval_formula$|^evaluate_(typed_)?(formula|conditional_formula|cf_formula)/
  },
  {
    id: 'profiles',
    match:
      /profile_id|locali[sz]e|canonicali[sz]e|locale_|compare_text|text_compare|collation|^function_|function_metadata|function_names|function_(count|name_at)$/
  },
  { id: 'names', match: /defined_name/ },
  { id: 'tables', match: /^(iter_|list_|get_)?tables?(_|$)|_table$|table_style|table_runtime_id/ },
  {
    id: 'dependencies',
    match: /precedents|dependents|cell_nodes|spill_info|^get_spill$|external_link/
  },
  {
    id: 'view',
    match:
      /view|zoom|freeze|tab_color|tab_hidden|tab_selected|visibility|show_|right_to_left|protection|protected_range|top_left|_split$|_selection$/
  },
  {
    id: 'rows-columns',
    match: /column|row|_col_|cols?$|width|height|format_defaults|rect_pt|chars_to_pt|pt_to_chars/
  },
  { id: 'display', match: /display_text|format_value/ },
  {
    id: 'styles',
    match:
      /^styles_|cell_format|xf|font|fill|border|num_fmt|number_format|dxf|cell_style|range_style|effective_style|add_batch|range_xf_index/
  },
  { id: 'themes', match: /theme|resolve_color/ },
  { id: 'merges', match: /merge/ },
  { id: 'comments-links', match: /comment|hyperlink/ },
  {
    id: 'threaded-comments',
    match: /threaded_comment|thread_resolved|person|people/
  },
  { id: 'filters', match: /auto_filter/ },
  { id: 'validation', match: /validation|validate_value|invalid_cells/ },
  {
    id: 'conditional-formats',
    match: /conditional_format|^cf_|_cf_range$|cf_rules?(_|$)|^evaluate_cf_range$/
  },
  { id: 'images', match: /image|picture|drawing|shape|slicer|sparkline/ },
  { id: 'charts', match: /chart/ },
  {
    id: 'print',
    match:
      /paginat|page_setup|page_margins|print_|header_footer|fit_to_page|_break|^clear_breaks$|sheet_pr_xml/
  },
  { id: 'pivots', match: /pivot/ },
  { id: 'pivot-caches', match: /pivot_cache/ },
  { id: 'ooxml', match: /^ooxml$/ },
  { id: 'misc', match: /.*/ }
]

// Match precedence: the first family in this order whose pattern matches wins.
const MATCH_ORDER = [
  'library',
  'pivot-caches',
  'pivots',
  'filters',
  'threaded-comments',
  'comments-links',
  'validation',
  'conditional-formats',
  'charts',
  'images',
  'print',
  'evaluation',
  'calculation',
  'profiles',
  'names',
  'tables',
  'dependencies',
  'merges',
  'themes',
  'styles',
  'display',
  'view',
  'sheets',
  'rows-columns',
  'cells',
  'lifecycle',
  'ooxml',
  'misc'
].map((id) => FAMILIES.find((f) => f.id === id))
if (MATCH_ORDER.includes(undefined) || new Set(MATCH_ORDER).size !== FAMILIES.length) {
  throw new Error('MATCH_ORDER must list every family exactly once')
}
// Every family id in page order: the matched families, then one per handle class.
const FAMILY_IDS = [
  ...new Set([...FAMILIES.map((f) => f.id), ...Object.values(HANDLES).map((h) => h.family)])
]

// --- shared text helpers -----------------------------------------------------

const ABBREVIATIONS = /(?:^|[\s(])(?:e\.g|i\.e|vs|etc|cf)$/i

/** First sentence of a paragraph, ignoring periods inside `code` spans. */
function firstSentence(text) {
  const t = text.replace(/\s+/g, ' ').trim()
  let inCode = false
  for (let i = 0; i < t.length; i++) {
    if (t[i] === '`') inCode = !inCode
    else if (!inCode && t[i] === '.' && (i + 1 === t.length || t[i + 1] === ' ')) {
      if (!ABBREVIATIONS.test(t.slice(0, i))) return t.slice(0, i + 1)
    }
  }
  return t
}

/** Collapse a multi-line declaration into one line. */
function oneLine(sig) {
  return sig
    .replace(/\s+/g, ' ')
    .replace(/\(\s+/g, '(')
    .replace(/,\s*\)/g, ')')
    .replace(/\s+\)/g, ')')
    .trim()
}

/** Read lines from `start` until a `;` (or `terminator`) closes the declaration at paren depth 0. */
function readDeclaration(lines, start, terminator = /;\s*$/) {
  let depth = 0
  const parts = []
  for (let i = start; i < lines.length; i++) {
    parts.push(lines[i])
    for (const ch of lines[i]) {
      if (ch === '(') depth++
      else if (ch === ')') depth--
    }
    if (depth <= 0 && terminator.test(lines[i])) return { text: parts.join('\n'), end: i }
  }
  throw new Error(`Unterminated declaration starting at line ${start + 1}`)
}

/** Text of the block comment ending on line `end` (exclusive of markers), or ''. */
function commentAbove(lines, end) {
  if (end < 0 || !/\*\/\s*$/.test(lines[end])) return ''
  let start = end
  while (start >= 0 && !/^\s*\/\*/.test(lines[start])) start--
  if (start < 0) return ''
  return lines
    .slice(start, end + 1)
    .join('\n')
    .replace(/^\s*\/\*\*?/, '')
    .replace(/\*\/\s*$/, '')
    .split('\n')
    .map((l) => l.replace(/^\s*\*\s?/, ''))
    .join('\n')
}

/** First sentence of the first paragraph of a doc comment, stopping at block tags. */
function summarize(doc) {
  const body = doc
    .replace(/@brief\s*/g, '')
    .replace(/\{@link\s+([^}\s]+)\s*\}/g, '`$1`')
    .split('\n')
  const para = []
  for (const line of body) {
    if (/^\s*@\w/.test(line) || (!line.trim() && para.length)) break
    if (line.trim()) para.push(line.trim())
  }
  return para.length ? firstSentence(para.join(' ')) : ''
}

const snake = (s) => s.replace(/([a-z0-9])([A-Z])/g, '$1_$2').toLowerCase()

function familyOf(normalized) {
  return MATCH_ORDER.find((f) => f.match.test(normalized)).id
}

// --- WASM: formulon.d.ts -----------------------------------------------------

/** Members of `export interface <name> { ... }`: two-space indented methods and, with `props`, `readonly` fields. */
function tsInterfaceMembers(lines, name, { props = false } = {}) {
  const start = lines.findIndex((l) => l.startsWith(`export interface ${name} `) && l.endsWith('{'))
  if (start < 0) throw new Error(`formulon.d.ts has no interface ${name}`)
  const out = []
  for (let i = start + 1; i < lines.length && !/^\}/.test(lines[i]); i++) {
    const prop = props && lines[i].match(/^ {2}readonly ([A-Za-z_$][\w$]*)\??:/)
    if (prop) {
      out.push({
        name: prop[1],
        signature: oneLine(lines[i]).replace(/;$/, ''),
        doc: commentAbove(lines, i - 1)
      })
      continue
    }
    const m = lines[i].match(/^ {2}([A-Za-z_$][\w$]*)\??\s*[(<]/)
    if (!m) continue
    const decl = readDeclaration(lines, i)
    out.push({
      name: m[1],
      signature: oneLine(decl.text).replace(/;$/, ''),
      doc: commentAbove(lines, i - 1)
    })
    i = decl.end
  }
  return out
}

function parseWasm(commit) {
  const lines = readSource(commit, WASM_DTS).split('\n')
  const symbols = []
  const add = (owner, prefix, m) =>
    symbols.push({
      name: prefix + m.name,
      owner,
      signature: m.signature,
      doc: m.doc,
      key: snake(m.name),
      family: HANDLES[owner]?.family
    })
  // Package-level functions: the exported entry point and the pure metadata helper that
  // `Formulon.mergeFunctionMetadata` re-exposes.
  for (let i = 0; i < lines.length; i++) {
    const m = lines[i].match(
      /^(?:export (?:default )?|declare )function ((?:createFormulon|mergeFunctionMetadata|toNative|enumName))\b/
    )
    if (!m) continue
    const decl = readDeclaration(lines, i)
    const signature = oneLine(decl.text)
      .replace(/^(?:export (?:default )?|declare )function /, '')
      .replace(/;$/, '')
    const exported = m[1] === 'createFormulon'
    add(
      'Formulon',
      exported ? '' : `${OWNERS.Formulon}.`,
      { name: m[1], signature, doc: commentAbove(lines, i - 1) }
    )
    i = decl.end
  }
  for (const m of tsInterfaceMembers(lines, 'Formulon')) add('Formulon', `${OWNERS.Formulon}.`, m)
  for (const m of tsInterfaceMembers(lines, 'WorkbookCtor')) add('Workbook', 'Workbook.', m)
  for (const m of tsInterfaceMembers(lines, 'Workbook', { props: true }))
    add('Workbook', `${OWNERS.Workbook}.`, m)
  for (const m of tsInterfaceMembers(lines, 'Sheet', { props: true }))
    add('Sheet', `${OWNERS.Sheet}.`, m)
  for (const cls of Object.keys(HANDLES))
    for (const m of tsInterfaceMembers(lines, cls, { props: true }))
      add(cls, `${OWNERS[cls]}.`, m)
  return symbols
}

// --- Python: sources with inline annotations ---------------------------------

/** Cleans reStructuredText markup out of a docstring summary. */
function rstToPlain(s) {
  return s.replace(/:[a-z]+:`~?([^`]+)`/g, '`$1`').replace(/``([^`]+)``/g, '`$1`')
}

/** Text of the docstring that opens the body of the `def` ending on line `end`, or null. */
function pyDocstringAt(lines, end) {
  const first = lines[end + 1]?.trim() ?? ''
  const q = first.match(/^r?("""|''')/)
  if (!q) return null
  const text = []
  let last = end + 1
  for (let j = end + 1; j < lines.length; j++) {
    last = j
    text.push(j === end + 1 ? first.slice(q[0].length) : lines[j])
    if ((j > end + 1 || first.length > q[0].length) && lines[j].includes(q[1])) break
  }
  return { body: text.join('\n').split(q[1])[0], last }
}

/**
 * Public `def`s of `className` (members) or of the module (when null) in one file, in source
 * order. A name with `@overload` declarations yields those and not its implementation.
 */
function pyDefs(commit, file, className) {
  const lines = readSource(commit, file).split('\n')
  const indent = className === null ? 0 : 4
  const pad = ' '.repeat(indent)
  const defs = []
  let inScope = className === null
  let decorators = []
  for (let i = 0; i < lines.length; i++) {
    const line = lines[i]
    if (className !== null && /^\S/.test(line) && !/^[)\]}#]/.test(line))
      inScope = new RegExp(`^class ${className}[(:]`).test(line)
    if (!inScope) continue
    const deco = line.match(new RegExp(`^${pad}@(\\w+)`))
    if (deco) {
      decorators.push(deco[1])
      continue
    }
    const m = line.match(new RegExp(`^${pad}def ([A-Za-z_]\\w*)\\(`))
    if (!m) {
      if (line.trim()) decorators = []
      continue
    }
    const decl = readDeclaration(lines, i, /:\s*(\.\.\.)?\s*(#.*)?$/)
    const kinds = decorators
    decorators = []
    i = decl.end
    const doc = pyDocstringAt(lines, decl.end)
    if (doc) i = doc.last
    if (m[1].startsWith('_')) continue
    let signature = oneLine(decl.text.split('\n').map((l) => l.replace(/\s+#.*$/, '')).join('\n'))
      .replace(/^def /, '')
      .replace(/:\s*(\.\.\.)?$/, '')
      .replace(/\((self|cls),?\s*/, '(')
      .replace(/"([A-Z]\w*)"/g, '$1')
    if (kinds.includes('property')) signature = signature.replace(/^(\w+)\(\)\s*->\s*/, '$1: ')
    defs.push({
      name: m[1],
      signature,
      kinds,
      summary: doc ? rstToPlain(summarize(doc.body)) : ''
    })
  }
  const overloaded = new Set(defs.filter((d) => d.kinds.includes('overload')).map((d) => d.name))
  const docs = new Map(defs.filter((d) => d.summary).map((d) => [d.name, d.summary]))
  return defs
    .filter((d) => d.kinds.includes('overload') || !overloaded.has(d.name))
    .map((d) => ({ ...d, summary: docs.get(d.name) ?? '' }))
}

/** Names listed in the `__all__` of `__init__.py`. */
function pyExports(commit) {
  const text = readSource(commit, `${PY_DIR}/__init__.py`)
  const block = text.match(/^__all__ = \[([\s\S]*?)^\]/m)
  if (!block) throw new Error('__init__.py has no __all__ list')
  return new Set([...block[1].matchAll(/"([\w]+)"/g)].map((m) => m[1]))
}

function parsePython(commit) {
  const exported = pyExports(commit)
  const symbols = []
  const add = (owner, prefix, d) =>
    symbols.push({
      name: prefix + d.name,
      owner,
      signature: d.signature,
      summary: d.summary,
      key: d.name,
      family: HANDLES[owner]?.family
    })
  const seen = new Set()
  for (const f of ['__init__.py', '_workbook.py', '_metadata.py']) {
    for (const d of pyDefs(commit, `${PY_DIR}/${f}`, null)) {
      if (!exported.has(d.name) || seen.has(d.name)) continue
      seen.add(d.name)
      add('Formulon', `${OWNERS.Formulon}.`, d)
    }
  }
  for (const d of pyDefs(commit, `${PY_DIR}/_workbook.py`, 'Workbook')) {
    const isFactory = d.kinds.some((k) => k === 'classmethod' || k === 'staticmethod')
    add('Workbook', isFactory ? 'Workbook.' : `${OWNERS.Workbook}.`, d)
  }
  for (const d of pyDefs(commit, `${PY_DIR}/_sheet.py`, 'Sheet')) {
    if (d.kinds.some((k) => k === 'classmethod' || k === 'staticmethod'))
      throw new Error(`Sheet.${d.name} is static; the generator assumes instance members only.`)
    add('Sheet', `${OWNERS.Sheet}.`, d)
  }
  for (const [cls, { file }] of Object.entries(HANDLES)) {
    for (const d of pyDefs(commit, `${PY_DIR}/${file}`, cls)) {
      if (d.kinds.some((k) => k === 'classmethod' || k === 'staticmethod'))
        throw new Error(`${cls}.${d.name} is static; the generator assumes instance members only.`)
      add(cls, `${OWNERS[cls]}.`, d)
    }
  }
  return symbols
}

// --- C: formulon_c.h ---------------------------------------------------------

function parseC(commit) {
  const lines = readSource(commit, C_HEADER).split('\n')
  const symbols = []
  let prevEnd = -2
  let prevDoc = ''
  for (let i = 0; i < lines.length; i++) {
    if (!lines[i].startsWith('FM_API ')) continue
    const decl = readDeclaration(lines, i)
    const signature = oneLine(decl.text)
      .replace(/^FM_API /, '')
      .replace(/;$/, '')
    const name = signature.match(/([A-Za-z_]\w*)\s*\(/)[1]
    // A declaration directly under another shares that group's comment.
    const doc = commentAbove(lines, i - 1) || (prevEnd === i - 1 ? prevDoc : '')
    symbols.push({
      name,
      signature,
      doc,
      key: name.replace(/^fm_/, '').replace(/^(workbook|sheet)_/, '')
    })
    prevEnd = decl.end
    prevDoc = doc
    i = decl.end
  }
  return symbols
}

// --- assemble ----------------------------------------------------------------

/**
 * An overload without a doc comment reads as the first overload of its name, and a setter without
 * one reads as the getter written directly above it.
 */
function inheritSummaries(symbols) {
  const own = symbols.map((s) => s.summary ?? summarize(s.doc ?? ''))
  return symbols.map((s, i) => {
    if (own[i]) return own[i]
    const prefix = s.name.replace(/[^.]*$/, '')
    const base = s.name.slice(prefix.length)
    const sameName = symbols.findIndex((t, j) => j < i && t.name === s.name && own[j])
    if (sameName >= 0) return own[sameName]
    const getter = base.replace(/^set/, 'get')
    const pair = symbols.findIndex(
      (t, j) => j < i && t.owner === s.owner && t.name === prefix + getter && own[j]
    )
    return pair >= 0 && base.startsWith('set') ? own[pair] : ''
  })
}

function finish(symbols) {
  const summaries = inheritSummaries(symbols)
  const entries = symbols.map((s, order) => ({
    name: s.name,
    ...(s.owner ? { owner: s.owner } : {}),
    signature: s.signature,
    summary: summaries[order],
    family: s.family ?? familyOf(s.key),
    order
  }))
  const rank = new Map(FAMILY_IDS.map((id, i) => [id, i]))
  entries.sort((a, b) => rank.get(a.family) - rank.get(b.family) || a.order - b.order)
  return entries.map(({ order, ...e }) => e)
}

/** Read one file from the sibling checkout at an immutable commit. */
function readSource(commit, relPath) {
  return execFileSync('git', ['-C', SRC, 'show', `${commit}:${relPath}`], {
    encoding: 'utf-8',
    maxBuffer: 64 * 1024 * 1024
  })
}

function isCommit(ref) {
  return typeof ref === 'string' && /^[a-f0-9]{40}$/.test(ref)
}

function commitExists(ref) {
  if (!fs.existsSync(SRC) || !isCommit(ref)) return false
  try {
    const resolved = execFileSync(
      'git',
      ['-C', SRC, 'rev-parse', '--verify', '--quiet', `${ref}^{commit}`],
      { encoding: 'utf-8', stdio: ['ignore', 'pipe', 'ignore'] }
    ).trim()
    return resolved === ref
  } catch {
    return false
  }
}

/**
 * Compares the snapshot commit with the commit of the `v<docsVersion>` tag in the source checkout.
 * Returns a problem string, a warning to print, or null. Before a release the tag does not exist
 * yet, or the snapshot is ahead of the last tag; `release` turns both into failures.
 */
function tagStatus(commit, release) {
  const tag = `v${docsVersion}`
  const git = (...args) =>
    execFileSync('git', ['-C', SRC, ...args], { encoding: 'utf-8', stdio: ['ignore', 'pipe', 'ignore'] }).trim()
  let tagCommit
  try {
    tagCommit = git('rev-parse', '--verify', '--quiet', `refs/tags/${tag}^{commit}`)
  } catch {
    const text = `tag ${tag} does not exist in ${SRC}; the snapshot ${commit.slice(0, 12)} is unreleased.`
    return release ? { problem: text } : { warning: text }
  }
  if (tagCommit === commit) return null
  let ahead = false
  try {
    execFileSync('git', ['-C', SRC, 'merge-base', '--is-ancestor', tagCommit, commit], { stdio: 'ignore' })
    ahead = true
  } catch {
    // not a descendant
  }
  const text = `the snapshot ${commit.slice(0, 12)} is not the commit of tag ${tag} (${tagCommit.slice(0, 12)})${ahead ? '; it is ahead of the tag' : ''}.`
  return release || !ahead ? { problem: text } : { warning: text }
}

function sourceVersion(commit) {
  return JSON.parse(readSource(commit, 'packages/npm/package.json')).version
}

function generate(commit) {
  const version = sourceVersion(commit)
  if (version !== docsVersion) {
    throw new Error(
      `Source ${commit} is v${version}, but src/data/facts.json docsVersion is ${docsVersion}.`
    )
  }
  return {
    $comment:
      'Generated by scripts/gen-api-reference.mjs from the engine declarations; do not edit.',
    version,
    source: {
      repository: REPOSITORY,
      version,
      commit,
      files: SOURCE_FILES
    },
    surfaces: joinLedger(
      {
        wasm: finish(parseWasm(commit)),
        python: finish(parsePython(commit)),
        c: finish(parseC(commit))
      },
      parseLedger(commit)
    )
  }
}

/** Human-readable differences between two entry lists. */
function diffSurface(surface, ours, theirs) {
  const byName = (list) => new Map(list.map((e) => [`${e.name} ${e.signature}`, e]))
  const a = byName(theirs)
  const b = byName(ours)
  const out = []
  for (const [k, e] of b) if (!a.has(k)) out.push(`+ ${surface}: ${e.signature}`)
  for (const [k, e] of a) if (!b.has(k)) out.push(`- ${surface}: ${e.signature}`)
  for (const [k, e] of b) {
    const old = a.get(k)
    if (!old) continue
    if (old.family !== e.family)
      out.push(`~ ${surface}: ${e.name} family ${old.family} -> ${e.family}`)
    if (old.summary !== e.summary) out.push(`~ ${surface}: ${e.name} summary changed`)
    if (old.ledger !== e.ledger) out.push(`~ ${surface}: ${e.name} ledger entry changed`)
  }
  if (!out.length && JSON.stringify(ours) !== JSON.stringify(theirs))
    out.push(`~ ${surface}: order changed`)
  return out
}

function validateSnapshot(doc) {
  const problems = []
  const familyIds = new Set(FAMILY_IDS)
  const versionPattern = /^\d+\.\d+\.\d+(?:-[0-9A-Za-z.-]+)?(?:\+[0-9A-Za-z.-]+)?$/

  if (!doc || typeof doc !== 'object' || Array.isArray(doc))
    return ['snapshot root must be an object.']

  if (doc.version !== docsVersion)
    problems.push(`snapshot version is ${doc.version}; facts.json docsVersion is ${docsVersion}.`)

  const source = doc.source
  if (!source || typeof source !== 'object' || Array.isArray(source)) {
    problems.push('snapshot has no source provenance object.')
  } else {
    if (source.repository !== REPOSITORY) problems.push(`source repository must be ${REPOSITORY}.`)
    if (typeof source.version !== 'string' || !versionPattern.test(source.version))
      problems.push('source version must be a semantic version string.')
    else if (source.version !== doc.version)
      problems.push(
        `source version ${source.version} does not match snapshot version ${doc.version}.`
      )
    if (!isCommit(source.commit))
      problems.push('source commit must be a full 40-character git commit hash.')
    if (JSON.stringify(source.files) !== JSON.stringify(SOURCE_FILES))
      problems.push('source file provenance does not match the API parser inputs.')
  }

  if (!doc.surfaces || typeof doc.surfaces !== 'object' || Array.isArray(doc.surfaces)) {
    problems.push('snapshot has no surfaces object.')
    return problems
  }
  const surfaces = Object.keys(doc.surfaces)
  for (const surface of REQUIRED_SURFACES) {
    if (!Array.isArray(doc.surfaces[surface]))
      problems.push(`snapshot surface "${surface}" is missing or is not an array.`)
  }
  for (const surface of surfaces) {
    if (!REQUIRED_SURFACES.includes(surface)) {
      problems.push(`snapshot has unknown surface "${surface}".`)
      continue
    }
    if (!Array.isArray(doc.surfaces[surface])) continue
    for (const entry of doc.surfaces[surface]) {
      if (!entry || typeof entry !== 'object' || Array.isArray(entry)) {
        problems.push(`${surface} contains an invalid API entry.`)
        continue
      }
      if (typeof entry.name !== 'string' || typeof entry.signature !== 'string')
        problems.push(`${surface} contains an entry without a name or signature.`)
      if (typeof entry.summary !== 'string')
        problems.push(`${surface} ${entry.name ?? '(unnamed)'} has no summary string.`)
      if (OWNED_SURFACES.includes(surface) && !Object.hasOwn(OWNERS, entry.owner))
        problems.push(`${surface} ${entry.name ?? '(unnamed)'} has unknown owner "${entry.owner}".`)
      if (!OWNED_SURFACES.includes(surface) && 'owner' in entry)
        problems.push(`${surface} ${entry.name ?? '(unnamed)'} must not carry an owner.`)
      if (!familyIds.has(entry.family))
        problems.push(
          `${surface} ${entry.name ?? '(unnamed)'} has unknown family "${entry.family}".`
        )
    }
  }
  return problems
}

/** Each page must embed every non-empty family of its surface exactly once, and nothing else. */
function checkPages(doc, surfaces) {
  const problems = []
  for (const surface of surfaces) {
    if (!Array.isArray(doc.surfaces?.[surface])) continue
    const used = new Set(
      doc.surfaces[surface]
        .filter((entry) => entry && typeof entry === 'object')
        .map((entry) => entry.family)
    )
    for (const page of PAGES[surface]) {
      const text = fs.readFileSync(path.join(root, page), 'utf-8')
      const tags = [
        ...text.matchAll(/<ApiReferenceTable\s+surface="(\w+)"(?:\s+family="([\w-]+)")?/g)
      ]
      const seen = new Map()
      for (const [, s, f] of tags) {
        if (s !== surface) problems.push(`${page} embeds surface "${s}"; expected "${surface}".`)
        else if (f === undefined) for (const id of used) seen.set(id, (seen.get(id) ?? 0) + 1)
        else if (!used.has(f))
          problems.push(`${page} embeds family "${f}", which has no ${surface} symbols.`)
        else seen.set(f, (seen.get(f) ?? 0) + 1)
      }
      for (const id of used) {
        const n = seen.get(id) ?? 0
        if (n !== 1)
          problems.push(`${page} embeds the ${surface} family "${id}" ${n} times; expected once.`)
      }
    }
  }
  return problems
}

// --- symbol index ------------------------------------------------------------

const INDEX_PAGES = { en: 'src/api/index-symbols.md', ja: 'src/ja/api/index-symbols.md' }
const INDEX_TEXT = {
  en: {
    description:
      'Every WASM, Python and C symbol of the Formulon API in one alphabetical table, with its counterparts on the other surfaces and a link to its reference section.',
    title: 'Symbol index',
    lead: 'Every symbol of the three generated references in one alphabetical table. A row lists the JavaScript name, the Python name and the C function that do the same job, each linking to its section in the reference. A blank cell means the surface has no counterpart; a C function has a row of its own only when it is C-only. Rows are joined through the public-name ledger, so one operation is one row. The table is generated with the references from the same source revision.',
    columns: ['Symbol', 'JavaScript', 'Python', 'C', 'Description'],
    prefix: '/api'
  },
  ja: {
    description:
      'Formulon API の WASM・Python・C のシンボルを英字順の 1 つの表に並べ、他のサーフェスでの対応名と、リファレンスの該当の節へのリンクを載せた索引です。',
    title: 'シンボル索引',
    lead: '生成される 3 つのリファレンスのシンボルを、英字順の 1 つの表にまとめています。1 行に、同じ働きをする JavaScript の名前、Python の名前、C の関数を並べ、それぞれリファレンスの該当の節にリンクしています。空欄は、そのサーフェスに対応するシンボルがないことを表し、C の関数が単独の行になるのは C 専用の場合だけです。行は公開名の台帳を通して結合するため、1 つの操作は 1 行になります。表はリファレンスと同じソースのリビジョンから生成します。',
    columns: ['シンボル', 'JavaScript', 'Python', 'C', '説明'],
    prefix: '/ja/api'
  }
}

/** Section anchor of each generated family on the page of a surface, read from the headings above its table. */
function familyAnchors(surface, locale) {
  const page = PAGES[surface][locale === 'en' ? 0 : 1]
  const anchors = new Map()
  let heading = null
  for (const line of fs.readFileSync(path.join(root, page), 'utf-8').split('\n')) {
    const id = line.match(/^#{2,6} .*\{#([\w-]+)\}\s*$/)
    if (id) heading = id[1]
    const table = line.match(/<ApiReferenceTable\s+surface="\w+"\s+family="([\w-]+)"/)
    if (table) anchors.set(table[1], heading)
  }
  return anchors
}

const bare = (name) => name.slice(name.lastIndexOf('.') + 1)
const cell = (text) => text.replace(/\|/g, '\\|')

/**
 * Reads the entries of the name ledger that name a callable: `c`, `js` and `py` of one entry are
 * the same operation on the three surfaces. Only the scalar keys of each entry are read.
 */
function parseLedger(commit) {
  const entries = []
  let current = null
  let inEntries = false
  for (const line of readSource(commit, LEDGER).split('\n')) {
    if (!inEntries) {
      inEntries = line === 'entries:'
      continue
    }
    const head = line.match(/^  ([\w.]+):\s*$/)
    if (head) {
      current = { id: head[1] }
      entries.push(current)
      continue
    }
    const field = current && line.match(/^    (\w+): (.*?)\s*$/)
    if (!field) continue
    const [, key, value] = field
    if (['kind', 'scope', 'namespace', 'c', 'js', 'py'].includes(key)) current[key] = value
    else if (key === 'surfaces') current.surfaces = value.replace(/[[\]\s]/g, '').split(',')
    else if (key === 'handle')
      current.handle = Object.fromEntries(
        [...value.matchAll(/\b(class|js|py): (\w+|\[[^\]]*\])/g)].map((m) => [
          m[1],
          m[2].startsWith('[') ? m[2].slice(1, -1).split(/,\s*/) : m[2]
        ])
      )
  }
  return entries.filter((e) => ['op', 'list', 'factory', 'free'].includes(e.kind))
}

/** The objects a ledger entry's JavaScript and Python members belong to; empty for a C-only scope. */
function ledgerOwners(entry) {
  if (entry.handle?.class) return [entry.handle.class].flat()
  if (entry.namespace === 'ooxml') return [entry.scope === 'sheet' ? 'SheetOoxml' : 'WorkbookOoxml']
  const owner = { sheet: 'Sheet', workbook: 'Workbook', process: 'Formulon' }[entry.scope]
  return owner ? [owner] : []
}

/** The method a handle class publishes for a raw op name: the class words leave the name (`getPivotField` is `Pivot.getField`). */
function handleMember(raw, owner, style) {
  if (!raw) return raw
  const words = style === 'camel' ? raw.split(/(?=[A-Z])/) : raw.split('_')
  // A drawing subclass shares the ledger's `drawing` words.
  for (const cls of [snake(owner).split('_'), ['drawing']]) {
    const at = words.findIndex((_, i) => cls.every((w, j) => (words[i + j] ?? '').toLowerCase() === w))
    if (at < 0) continue
    const rest = [...words.slice(0, at), ...words.slice(at + cls.length)]
    if (rest.length === 1 && rest[0].toLowerCase() === 'get')
      return style === 'camel' ? 'getProperties' : 'get_properties'
    return style === 'camel' ? rest.join('') : rest.join('_')
  }
  return raw
}

/** Maps `owner:name` of each binding symbol, and each C function, to the ledger entry that names it. */
function ledgerIndex(entries) {
  const byJs = new Map()
  const byPy = new Map()
  const byC = new Map()
  const put = (map, key, e) => {
    if (!map.has(key) || (e.c && !map.get(key).c)) map.set(key, e)
  }
  for (const e of entries) {
    if (e.c) byC.set(e.c, e)
    if ((e.surfaces ?? []).every((x) => x === 'c')) continue
    for (const owner of ledgerOwners(e)) {
      const handled = !!e.handle
      const js = handled ? (e.handle.js ?? handleMember(e.js, owner, 'camel')) : e.js
      const py = handled ? (e.handle.py ?? handleMember(e.py, owner, 'snake')) : e.py
      if (js) put(byJs, `${owner}:${bare(js)}`, e)
      if (py) put(byPy, `${owner}:${bare(py)}`, e)
    }
  }
  return { byJs, byPy, byC }
}

/** Tags every symbol with the id of the ledger entry that names it, so one entry is one index row. */
function joinLedger(surfaces, entries) {
  const { byJs, byPy, byC } = ledgerIndex(entries)
  const tag = (list, lookup) =>
    list.map((e) => {
      const entry = lookup(e)
      return entry ? { ...e, ledger: entry.id } : e
    })
  return {
    wasm: tag(surfaces.wasm, (e) => byJs.get(`${e.owner}:${bare(e.name)}`)),
    python: tag(surfaces.python, (e) => byPy.get(`${e.owner}:${bare(e.name)}`)),
    c: tag(surfaces.c, (e) => byC.get(e.name))
  }
}

function renderIndex(doc, locale) {
  const t = INDEX_TEXT[locale]
  const link = (surface, entry) => {
    const anchor = anchors[surface].get(entry.family)
    return `[\`${cell(entry.name)}\`](${t.prefix}/${surface}${anchor ? `#${anchor}` : ''})`
  }
  const anchors = Object.fromEntries(
    ['wasm', 'python', 'c'].map((surface) => [surface, familyAnchors(surface, locale)])
  )
  const rows = new Map()
  const rowOf = (key, label) => {
    if (!rows.has(key)) rows.set(key, { sort: key.toLowerCase(), label })
    return rows.get(key)
  }
  // A row is one ledger entry; a symbol the ledger does not name stands alone.
  const keyOf = (e, fallback) => (e.ledger ? `ledger:${e.ledger}` : fallback)
  for (const e of doc.surfaces.wasm) {
    const row = rowOf(keyOf(e, `js:${e.owner}:${e.name}`), bare(e.name))
    row.wasm ??= e
    row.summary ||= e.summary
  }
  for (const e of doc.surfaces.python) {
    const row = rowOf(keyOf(e, `py:${e.owner}:${e.name}`), bare(e.name))
    row.python ??= e
    row.summary ||= e.summary
  }
  for (const e of doc.surfaces.c) {
    const row = rowOf(keyOf(e, `c:${e.name}`), e.name)
    row.c ??= e
    row.summary ||= e.summary
  }
  const lines = [
    '---',
    `description: ${JSON.stringify(t.description)}`,
    '---',
    '',
    `# ${t.title}`,
    '',
    t.lead,
    '',
    `| ${t.columns.join(' | ')} |`,
    `| ${t.columns.map(() => '---').join(' | ')} |`
  ]
  const sorted = [...rows.values()].sort(
    (a, b) => a.label.toLowerCase().localeCompare(b.label.toLowerCase()) || a.sort.localeCompare(b.sort)
  )
  for (const r of sorted) {
    lines.push(
      `| \`${cell(r.label)}\` | ${r.wasm ? link('wasm', r.wasm) : ''} | ${r.python ? link('python', r.python) : ''} | ${r.c ? link('c', r.c) : ''} | ${cell(r.summary ?? '')} |`
    )
  }
  return `${lines.join('\n')}\n`
}

const json = (doc) =>
  `${JSON.stringify(doc, null, 2).replace(/\[\n\s+("(?:[^"\\]|\\.)*")\n\s+\]/g, '[$1]')}\n`

function parseArgs() {
  const args = process.argv.slice(2)
  let check = false
  let release = false
  let ref
  for (let i = 0; i < args.length; i++) {
    if (args[i] === '--check' && !check) check = true
    else if (args[i] === '--release' && !release) release = true
    else if (args[i] === '--ref' && ref === undefined && args[i + 1]) ref = args[++i]
    else throw new Error(`Unknown or repeated argument: ${args[i]}`)
  }
  if (check && ref) throw new Error('Use --ref when generating a snapshot, not with --check.')
  if (release && !check) throw new Error('--release only applies to --check.')
  if (ref !== undefined && !isCommit(ref))
    throw new Error('--ref requires a full 40-character lowercase commit hash.')
  return { check, release, ref }
}

function runCheck(release) {
  if (!fs.existsSync(OUT)) {
    console.error(`${path.relative(root, OUT)} is missing. Run \`yarn gen:api\`.`)
    process.exit(1)
  }
  const committed = JSON.parse(fs.readFileSync(OUT, 'utf-8'))
  const problems = validateSnapshot(committed)
  const sourceCommit = committed.source?.commit
  const haveSource = isCommit(sourceCommit) && commitExists(sourceCommit)
  if (haveSource) {
    try {
      const fresh = generate(sourceCommit)
      for (const surface of REQUIRED_SURFACES) {
        problems.push(
          ...diffSurface(
            surface,
            fresh.surfaces[surface],
            Array.isArray(committed.surfaces?.[surface]) ? committed.surfaces[surface] : []
          )
        )
      }
      if (JSON.stringify(fresh.source) !== JSON.stringify(committed.source))
        problems.push('source provenance differs from the recorded source commit.')
      const tag = tagStatus(sourceCommit, release)
      if (tag?.problem) problems.push(tag.problem)
      if (tag?.warning) console.warn(`warning: ${tag.warning}`)
    } catch (error) {
      problems.push(`could not regenerate from ${sourceCommit}: ${error.message}`)
    }
  } else {
    console.log(
      `note: ${SRC} does not contain recorded source commit ${sourceCommit ?? '(missing)'}; source comparison skipped.`
    )
  }
  problems.push(
    ...checkPages(
      committed,
      REQUIRED_SURFACES.filter((surface) => Array.isArray(committed.surfaces?.[surface]))
    )
  )
  for (const locale of Object.keys(INDEX_PAGES)) {
    const file = path.join(root, INDEX_PAGES[locale])
    if (!fs.existsSync(file) || fs.readFileSync(file, 'utf-8') !== renderIndex(committed, locale))
      problems.push(`${INDEX_PAGES[locale]} is missing or differs from the snapshot.`)
  }
  if (problems.length) {
    const shown = problems.slice(0, 40)
    console.error(`\nAPI reference check failed (${problems.length} problem(s)):\n`)
    for (const p of shown) console.error(`  ${p}`)
    if (problems.length > shown.length)
      console.error(`  … and ${problems.length - shown.length} more`)
    console.error('\nRun `yarn gen:api` and commit src/data/api-reference.json.\n')
    process.exit(1)
  }
  const counts = REQUIRED_SURFACES.map(
    (surface) => `${surface} ${committed.surfaces[surface].length}`
  )
  console.log(`API reference check passed (v${committed.version}: ${counts.join(', ')}).`)
}

function runGenerate(ref) {
  let commit = ref
  if (!commit) {
    if (!fs.existsSync(OUT)) {
      console.error(
        `${path.relative(root, OUT)} has no source commit. Pass --ref <full commit> to generate it.`
      )
      process.exit(1)
    }
    const previous = JSON.parse(fs.readFileSync(OUT, 'utf-8'))
    commit = previous.source?.commit
    if (!isCommit(commit)) {
      console.error(
        'The current API snapshot has no valid source commit. Pass --ref <full commit> to generate it.'
      )
      process.exit(1)
    }
  }
  if (!commitExists(commit)) {
    console.error(
      `${SRC} does not contain source commit ${commit}. Set FORMULON_SRC to the formulon checkout with that commit.`
    )
    process.exit(1)
  }
  const doc = generate(commit)
  fs.writeFileSync(OUT, json(doc))
  for (const locale of Object.keys(INDEX_PAGES))
    fs.writeFileSync(path.join(root, INDEX_PAGES[locale]), renderIndex(doc, locale))
  const counts = Object.entries(doc.surfaces).map(([s, e]) => `${s} ${e.length}`)
  console.log(`Wrote ${path.relative(root, OUT)} (v${doc.version}: ${counts.join(', ')}).`)
}

try {
  const { check, release, ref } = parseArgs()
  if (check) runCheck(release)
  else runGenerate(ref)
} catch (error) {
  console.error(error.message)
  process.exit(1)
}
