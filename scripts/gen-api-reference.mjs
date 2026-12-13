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
//   c       $FORMULON_SRC/src/c_api/formulon_c.h (every FM_API declaration), and
//           formulon_status.h, whose FM_STATUS_* codes are the members of `fm_status_t`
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
const C_STATUS_HEADER = 'src/c_api/formulon_status.h'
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
  c: [C_HEADER, C_STATUS_HEADER]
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
// How the symbol index qualifies a label with its owner; the part-level objects read as a path.
const OWNER_LABELS = { WorkbookOoxml: 'Workbook.ooxml', SheetOoxml: 'Sheet.ooxml' }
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
      /^(create|create_default|create_empty|create_for_profile|load|load_bytes|destroy|delete|close|is_valid|memory_usage|get_memory_usage|save|save_as|save_with_diagnostics|read_diagnostics|get_diagnostics|(get_|list_|iter_|has_)?passthroughs?(_\w+)?|dispose|disposed|closed|(get|set)_(file_name|location))$/
  },
  {
    id: 'sheets',
    match:
      /^(add|remove|rename|move|copy)_sheet$|^list_sheets$|^has_sheet$|^sheet$|^(get_)?sheet_(count|name|index)$|^(insert|delete)_(rows|cols|columns|cells)$|active_sheet$|^(name|index|workbook|rename|move|kind|get_kind)$/
  },
  {
    id: 'cells',
    match:
      /^to_native$|^convert_(civil_to_serial|serial_to_civil)$|^(get_|list_|iter_)?(typed_value|date|used_range|rows)s?$|^(set|get)_(number|bool|error|text|blank|formula|value)|formula_r1_?c1|^get_formula$|cell_count|cell_at|^(iter|list)_cells$|lambda_text|phonetic|cells_in_range|^cell_range_|^(get|set)$|array_formula|value_array_|^(parse|format)_reference$/
  },
  {
    id: 'calculation',
    match:
      /recalc|iterative|calc_mode|pinned_now|data_table|full_precision|calc_on_save|ref_mode|date1904|dirty_cells|circular_reference|cell_stale|compatibility_version/
  },
  { id: 'host-functions', match: /host_/ },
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
  { id: 'tables', match: /^(iter_|list_|get_)?tables?(_|$)|_table$|^insert_table_|table_style|table_runtime_id/ },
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
  'host-functions',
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
// Every family id in page order: the matched families, one per handle class, then the two
// families only types have: errors, and the types that fit no family.
const FAMILY_IDS = [
  ...new Set([
    ...FAMILIES.map((f) => f.id),
    ...Object.values(HANDLES).map((h) => h.family),
    'errors',
    'common-types'
  ])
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
    // A block tag, a blank line or a list ends the opening paragraph.
    if (/^\s*(@\w|[-*] |\d+\. )/.test(line) || (!line.trim() && para.length)) break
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
    if ((j > end + 1 ? lines[j] : first.slice(q[0].length)).includes(q[1])) break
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

// --- exported types ----------------------------------------------------------
//
// Every exported symbol that is not a method or a free function: records (interfaces,
// dataclasses, C structs) with their fields, enums with their members, aliases, classes,
// callbacks and constants. A type joins the families by its name, as a method does; one that
// fits none lands in `common-types`.

const TYPE_TEXT_LIMIT = 160
// Families a type name decides before MATCH_ORDER, where the method patterns read a type name wrongly.
const TYPE_FAMILIES = [
  {
    id: 'errors',
    match:
      /^(status(_code)?|error_code|error_display_name|excel_error|parse_error(_code|_info)?|\w+_error)$/
  },
  { id: 'library', match: /^log_|^version_|^check_version$/ },
  { id: 'lifecycle', match: /^(save|read)_diagnostics|^workbook_format/ },
  { id: 'sheets', match: /^cell_shift|^(add|copy)_sheet_options/ },
  { id: 'cells', match: /^(parsed?|format)_reference|^civil_time|^date_(system|input)/ },
  { id: 'dependencies', match: /^cell_node|^spill/ },
  { id: 'view', match: /^sheet_selection/ },
  { id: 'rows-columns', match: /^geometry_mode/ },
  { id: 'display', match: /^display_status/ },
  { id: 'profiles', match: /^date_order/ },
  { id: 'styles', match: /^(horizontal|vertical)_align|^alignment|^reading_order|^underline_style|^gradient_/ },
  { id: 'themes', match: /^(resolved_)?color(_|$)/ },
  { id: 'threaded-comments', match: /^mention/ },
  { id: 'filters', match: /^(dynamic_)?filter_|^sort_|^date_(time_grouping|group_item)/ },
  { id: 'conditional-formats', match: /^icon_set_name|^cfvo|^date_period/ },
  { id: 'images', match: /^anchor_/ },
  { id: 'charts', match: /^blanks_as/ },
  { id: 'print', match: /^page_|^paper_|^pagination|^margins_pt/ }
]
// The objects the method tables are called on: a type entry for each, without fields.
const OWNER_TYPE_FAMILY = {
  Formulon: 'library',
  WorkbookCtor: 'lifecycle',
  Workbook: 'lifecycle',
  Sheet: 'sheets',
  ...Object.fromEntries(Object.entries(HANDLES).map(([cls, h]) => [cls, h.family]))
}

/** A long type text cut at a union bar, or else at a space, below the limit. */
function truncateType(text, limit = TYPE_TEXT_LIMIT) {
  if (text.length <= limit) return text
  const bar = text.lastIndexOf(' | ', limit)
  if (bar > limit / 2) return `${text.slice(0, bar)} | …`
  const space = text.lastIndexOf(' ', limit)
  return `${text.slice(0, space > limit / 2 ? space : limit)} …`
}

const stripComments = (text) =>
  text.replace(/\/\*[\s\S]*?\*\//g, '').replace(/(^|\s)\/\/.*$/gm, '$1')

/** Bracket depth of TypeScript or C text: `([{<` open, `)]}>` close, `=>` and string literals ignored. */
function bracketDepth(text, angles = true) {
  let depth = 0
  let quote = null
  for (let i = 0; i < text.length; i++) {
    const ch = text[i]
    if (quote) {
      if (ch === quote && text[i - 1] !== '\\') quote = null
    } else if (ch === "'" || ch === '"' || ch === '`') quote = ch
    else if ('([{'.includes(ch) || (angles && ch === '<')) depth++
    else if (')]}'.includes(ch) || (angles && ch === '>' && text[i - 1] !== '=')) depth--
  }
  return depth
}

/** Lines from `start` until the comment-free text closes with `;` at bracket depth 0. */
function readStatement(lines, start, angles = true) {
  for (let i = start; i < lines.length; i++) {
    const code = stripComments(lines.slice(start, i + 1).join('\n'))
    if (/;\s*$/.test(code) && bracketDepth(code, angles) <= 0) return { code, end: i }
  }
  throw new Error(`Unterminated declaration starting at line ${start + 1}`)
}

/** The family of a type from its snake_case key. */
function typeFamily(key) {
  const early = TYPE_FAMILIES.find((f) => f.match.test(key))
  if (early) return early.id
  const id = familyOf(key)
  return id === 'misc' ? 'common-types' : id
}

/** Drops empty optional keys so the snapshot stays compact. */
function typeEntry({ name, kind, signature, summary, family, fields, members, handle }) {
  return {
    name,
    kind,
    signature: truncateType(oneLine(signature), 240),
    summary: summary ?? '',
    family,
    anchor: `type-${name.toLowerCase()}`,
    ...(handle ? { handle: true } : {}),
    ...(fields?.length ? { fields } : {}),
    ...(members?.length ? { members } : {})
  }
}

const member = (name, value, summary) => ({ name, value, ...(summary ? { summary } : {}) })
const field = (name, type, summary) => ({
  name,
  type: truncateType(oneLine(type)),
  ...(summary ? { summary } : {})
})

/** Fields and methods of a TypeScript interface or class body, which opens on line `start`. */
function tsBodyMembers(lines, start) {
  const fields = []
  let i = start + 1
  for (; i < lines.length && !/^\}/.test(lines[i]); i++) {
    const m = lines[i].match(/^ {2}(?:readonly )?([A-Za-z_$][\w$]*|\[[^\]]+\])(\?)?\s*([:(<])/)
    if (!m) continue
    const { code, end } = readStatement(lines, i)
    const rest = oneLine(code)
      .replace(/;$/, '')
      .replace(/^(?:readonly )?/, '')
      .slice(m[1].length + (m[2] ? 1 : 0))
      .trim()
    const type = rest.startsWith(':') ? rest.slice(1).trim() : rest
    fields.push(field(m[1] + (m[2] ?? ''), type, summarize(commentAbove(lines, i - 1))))
    i = end
  }
  return { fields, end: i }
}

function parseWasmTypes(commit) {
  const lines = readSource(commit, WASM_DTS).split('\n')
  const found = new Map()
  const aliases = new Map()
  for (let i = 0; i < lines.length; i++) {
    const m = lines[i].match(/^export (const|class|interface|type) ([A-Za-z_$][\w$]*)/)
    if (!m) continue
    const [, kind, name] = m
    const summary = summarize(commentAbove(lines, i - 1))
    const key = snake(name)
    if (kind === 'interface' || kind === 'class') {
      const { fields, end } = tsBodyMembers(lines, i)
      const handle = Object.hasOwn(OWNER_TYPE_FAMILY, name) && kind === 'interface'
      found.set(name, {
        name,
        kind,
        signature: lines[i].replace(/^export /, '').replace(/\s*\{\s*$/, ''),
        summary,
        family: handle ? OWNER_TYPE_FAMILY[name] : typeFamily(key),
        fields: handle ? [] : fields,
        handle
      })
      i = end
      continue
    }
    const { code, end } = readStatement(lines, i)
    const text = oneLine(code).replace(/^export /, '').replace(/;$/, '').replace(/= \| /, '= ')
    if (kind === 'type') {
      aliases.set(name, { text, summary, start: i, end })
    } else if (/^const \w+: Readonly<\{/.test(text)) {
      const members = []
      for (let j = i + 1; j < end; j++) {
        const e = lines[j].match(/^ {2}([A-Za-z_$][\w$]*): (.+?);\s*$/)
        if (e) members.push(member(e[1], e[2], summarize(commentAbove(lines, j - 1))))
      }
      found.set(name, { name, kind: 'enum', signature: text, summary, family: typeFamily(key), members })
    } else {
      found.set(name, { name, kind: 'const', signature: text, summary, family: typeFamily(key) })
    }
    i = end
  }
  // An enum table and the union of its ordinals share a name: the entry shows the union.
  for (const [name, { text, summary }] of aliases) {
    const table = found.get(name)
    if (table?.kind === 'enum') table.signature = text
    else found.set(name, { name, kind: 'type', signature: text, summary, family: typeFamily(snake(name)) })
  }
  for (const [name, alias] of aliases) {
    const patch = /^type \w+ = Patch</.test(alias.text) && patchShape(lines, alias, found)
    if (patch) Object.assign(found.get(name), patch)
  }
  return [...found.values()].map(typeEntry)
}

/** `#:` comment lines directly above line `end`, joined, or ''; with `plain`, `#` lines count too. */
function pyHashDoc(lines, end, pad = '', plain = false) {
  const marker = plain ? /^#:?/ : /^#:/
  const out = []
  for (let j = end; j >= 0 && marker.test(lines[j].slice(pad.length)) && lines[j].startsWith(pad); j--)
    out.unshift(lines[j].slice(pad.length).replace(marker, '').trim())
  return out.join(' ')
}

/** Lines from `start` until the brackets of a Python statement balance. */
function readPyStatement(lines, start) {
  for (let i = start; i < lines.length; i++) {
    const code = lines
      .slice(start, i + 1)
      .map((l) => l.replace(/\s+#.*$/, ''))
      .join('\n')
    if (bracketDepth(code, false) <= 0 && !/[\\,]\s*$/.test(code)) return { code, end: i }
  }
  throw new Error(`Unterminated statement starting at line ${start + 1}`)
}

const PY_ENUM_BASES = /^(?:enum\.)?(?:Int)?(?:Enum|Flag)$/

/** Splits TypeScript text on `sep` at bracket depth 0. */
function splitTopLevel(text, sep) {
  const parts = []
  let from = 0
  for (let i = 0; i < text.length; i++) {
    if (text[i] === sep && bracketDepth(text.slice(from, i)) === 0) {
      parts.push(text.slice(from, i).trim())
      from = i + 1
    }
  }
  return [...parts, text.slice(from).trim()]
}

/** The string literals of a `'a' | 'b'` union. */
const literalKeys = (text) => [...(text ?? '').matchAll(/'([^']+)'/g)].map((m) => m[1])

/**
 * Members of the object literals an alias spells out (`Patch<{ ... }>`, `... & { ... }`), each with the doc
 * comment above it: a member counts only where the innermost open bracket is a literal at the top of the alias.
 */
function tsLiteralMembers(lines, { start, end }) {
  const fields = []
  const stack = []
  let inComment = false
  for (let j = start; j <= end; j++) {
    const top = stack.join('')
    const m = lines[j].match(/^\s*(?:readonly )?([A-Za-z_$][\w$]*)(\?)?\s*:/)
    if (!inComment && m && (top === '<{' || top === '{')) {
      const { code } = readStatement(lines, j)
      const type = oneLine(code).replace(/;$/, '').replace(/^.*?:\s*/, '')
      fields.push({ name: m[1], optional: !!m[2], type, summary: summarize(commentAbove(lines, j - 1)) })
    }
    let quote = null
    const line = lines[j]
    for (let k = 0; k < line.length; k++) {
      const ch = line[k]
      if (inComment) {
        if (ch === '*' && line[k + 1] === '/') inComment = false
        continue
      }
      if (quote) {
        if (ch === quote) quote = null
        continue
      }
      if (ch === '/' && line[k + 1] === '*') inComment = true
      else if (ch === '/' && line[k + 1] === '/') break
      else if ("'\"`".includes(ch)) quote = ch
      else if ('([{<'.includes(ch)) stack.push(ch)
      else if (')]}'.includes(ch) || (ch === '>' && line[k - 1] !== '=')) stack.pop()
    }
  }
  return fields
}

/**
 * The fields of `type X = Patch<T, Clearable> [& { ... }]`: every key of `T` (a record, `Pick<>` / `Omit<>` of
 * one, or an object literal) becomes optional, a clearable key also takes `null`, and an intersected literal adds
 * its members as written. The signature folds each literal to `{ … }`. Null when `T` names no known record.
 */
function patchShape(lines, alias, found) {
  const body = alias.text.replace(/^type \w+ = /, '')
  const close = [...body].findIndex((_, i) => i > 6 && bracketDepth(body.slice(0, i + 1)) === 0)
  const [base, clearable] = splitTopLevel(body.slice(6, close), ',')
  const rest = body.slice(close + 1).trim()
  const clear = new Set(literalKeys(clearable))
  const literal = tsLiteralMembers(lines, alias)
  let keys
  const picked = base.match(/^(Pick|Omit)<\s*(\w+)\s*,(.*)>$/)
  const named = picked ? picked[2] : /^\w+$/.test(base) ? base : null
  if (named) {
    const record = found.get(named)
    if (!record?.fields?.length) return null
    const only = picked ? new Set(literalKeys(picked[3])) : null
    keys = record.fields
      .map((f) => ({ ...f, name: f.name.replace(/\?$/, '') }))
      .filter((f) => !only || (picked[1] === 'Pick') === only.has(f.name))
  } else if (base.startsWith('{') && !rest) {
    keys = literal.splice(0)
  } else return null
  const nullable = (f) => (clear.has(f.name) && !/\bnull\b/.test(f.type) ? `${f.type} | null` : f.type)
  const fields = [
    ...keys.map((f) => field(`${f.name}?`, nullable(f), f.summary)),
    ...literal.map((f) => field(`${f.name}${f.optional ? '?' : ''}`, f.type, f.summary))
  ]
  const folded = (text) => (text.startsWith('{') ? '{ … }' : text)
  const tail = rest ? ` ${rest.replace(/\{[\s\S]*\}$/, '{ … }')}` : ''
  const signature = `type ${alias.text.match(/^type (\w+)/)[1]} = Patch<${folded(base)}${clearable ? `, ${clearable}` : ''}>${tail}`
  return { signature: signature.replace(/<\s+/g, '<').replace(/,\s*\|\s*/g, ', '), fields }
}

/** Top-level classes and assignments of one Python module. */
function pyModuleTypes(file, text) {
  const lines = text.split('\n')
  const classes = []
  const assigns = []
  let decorators = []
  for (let i = 0; i < lines.length; i++) {
    const line = lines[i]
    if (line.startsWith('@')) {
      decorators.push(line.trim())
      continue
    }
    const cls = line.match(/^class ([A-Za-z_]\w*)(?:\(([^)]*)\))?:/)
    if (cls) {
      const bases = (cls[2] ?? '').split(',').map((b) => b.trim()).filter(Boolean)
      const body = pyClassBody(lines, i)
      classes.push({ file, name: cls[1], bases, decorators, line: line.replace(/:\s*$/, ''), ...body })
      decorators = []
      i = body.end
      continue
    }
    decorators = []
    const assign = line.match(/^([A-Za-z_]\w*)\s*(?::\s*[^=]+?)?\s*=\s*\S/)
    if (assign) {
      const { code, end } = readPyStatement(lines, i)
      // A module-level constant is documented by the comment block directly above it.
      assigns.push({ file, name: assign[1], code: oneLine(code), doc: pyHashDoc(lines, i - 1, '', true) })
      i = end
    }
  }
  return { classes, assigns }
}

/** Docstring, fields (annotated names and properties) and constant members of the class on `start`. */
function pyClassBody(lines, start) {
  const doc = pyDocstringAt(lines, start)
  const fields = []
  const members = []
  let i = doc ? doc.last + 1 : start + 1
  let property = false
  for (; i < lines.length; i++) {
    const line = lines[i]
    if (/^\S/.test(line) && !line.startsWith('#')) break
    if (/^ {4}@property\b/.test(line)) {
      property = true
      continue
    }
    const def = line.match(/^ {4}def ([A-Za-z_]\w*)\(/)
    if (def) {
      const decl = readDeclaration(lines, i, /:\s*(\.\.\.)?\s*(#.*)?$/)
      const ret = oneLine(decl.text).match(/->\s*(.+?):\s*$/)
      const docstring = pyDocstringAt(lines, decl.end)
      if (property && !def[1].startsWith('_'))
        fields.push(
          field(def[1], ret ? ret[1].replace(/"/g, '') : '', docstring ? rstToPlain(summarize(docstring.body)) : '')
        )
      property = false
      i = docstring ? docstring.last : decl.end
      continue
    }
    property = false
    const m = line.match(/^ {4}([A-Za-z_]\w*)\s*(:\s*[^=]+?)?\s*(=\s*.*)?$/)
    if (!m || (!m[2] && !m[3]) || m[1].startsWith('_')) continue
    const { code, end } = readPyStatement(lines, i)
    const stmt = oneLine(code).match(/^([A-Za-z_]\w*)\s*(?::\s*(.+?))?\s*(?:=\s*(.+))?$/)
    const summary = rstToPlain(pyHashDoc(lines, i - 1, '    '))
    if (stmt[2] && !/^ClassVar\b/.test(stmt[2])) {
      const fallback = stmt[3]?.replace(/^field\(default_factory=(\w+)\)$/, '$1()')
      fields.push(field(stmt[1], `${stmt[2].replace(/"/g, '')}${fallback ? ` = ${fallback}` : ''}`, summary))
    } else if (!stmt[2] && /^[A-Z][A-Z0-9_]*$/.test(stmt[1])) {
      members.push(member(stmt[1], stmt[3], summary))
    }
    i = end
  }
  return { doc: doc ? rstToPlain(summarize(doc.body)) : '', fields, members, end: i - 1 }
}

function parsePythonTypes(commit, methodNames) {
  const exported = pyExports(commit)
  const files = execFileSync('git', ['-C', SRC, 'ls-tree', '--name-only', commit, `${PY_DIR}/`], {
    encoding: 'utf-8'
  })
    .split('\n')
    .filter((f) => f.endsWith('.py'))
    .sort()
  const classes = new Map()
  const assigns = new Map()
  for (const file of files) {
    const { classes: c, assigns: a } = pyModuleTypes(file, readSource(commit, file))
    for (const x of c) if (!classes.has(x.name)) classes.set(x.name, x)
    for (const x of a) if (!assigns.has(x.name)) assigns.set(x.name, x)
  }
  const isException = (name) => {
    if (['Exception', 'BaseException'].includes(name) || /Error$/.test(name)) return true
    return classes.get(name)?.bases.some(isException) ?? false
  }
  // A private base contributes its fields, which no other entry documents.
  const inherited = (cls) =>
    cls.bases
      .filter((b) => b.startsWith('_') && classes.has(b))
      .flatMap((b) => [...inherited(classes.get(b)), ...classes.get(b).fields])
  const types = []
  const used = new Set()
  for (const name of [...exported].sort()) {
    if (methodNames.has(name)) continue
    const cls = classes.get(name)
    if (cls) {
      const dataclass = cls.decorators.find((d) => /^@dataclass\b/.test(d))
      const handle = Object.hasOwn(OWNER_TYPE_FAMILY, name)
      const kind = cls.bases.some((b) => PY_ENUM_BASES.test(b))
        ? 'enum'
        : cls.bases.includes('TypedDict') || cls.bases.some((b) => b.startsWith('TypedDict'))
          ? 'typeddict'
          : cls.bases.some(isException)
            ? 'exception'
            : dataclass
              ? 'dataclass'
              : 'class'
      used.add(cls.file)
      types.push(
        typeEntry({
          name,
          kind,
          signature: `${dataclass ? `${dataclass} ` : ''}${cls.line}`,
          summary: cls.doc,
          family: handle ? OWNER_TYPE_FAMILY[name] : typeFamily(snake(name)),
          fields: handle ? [] : [...inherited(cls), ...cls.fields],
          members: handle ? [] : cls.members,
          handle
        })
      )
      continue
    }
    const assign = assigns.get(name)
    if (!assign) throw new Error(`${name} is in __all__ but no module of ${PY_DIR} defines it.`)
    used.add(assign.file)
    types.push(
      typeEntry({
        name,
        kind: /^(?:[A-Z][A-Z0-9_]*|__\w+__)$/.test(name) ? 'constant' : 'alias',
        signature: assign.code.replace(/"([A-Z]\w*)"/g, '$1'),
        summary: rstToPlain(summarize(assign.doc)),
        family: typeFamily(name.startsWith('__') ? name : snake(name))
      })
    )
  }
  return { types, files: [...used] }
}

/** Members of a C enum body: `NAME = value,` with a doc comment above or a trailing one. */
function cEnumMembers(body) {
  const members = []
  let next = 0
  let doc = ''
  const lines = body.includes('\n') ? body.split('\n') : body.split(',').map((s) => `${s},`)
  for (let j = 0; j < lines.length; j++) {
    const t = lines[j].trim()
    if (t.startsWith('/*')) {
      let k = j
      while (!lines[k].includes('*/')) k++
      doc = summarize(commentAbove(lines, k))
      j = k
      continue
    }
    const m = t.match(/^([A-Za-z_]\w*)\s*(?:=\s*([^,/]+?))?\s*,?\s*(?:\/\*\*?<?\s*(.*?)\s*\*\/)?\s*$/)
    if (!m) continue
    const value = m[2] ?? String(next)
    next = /^-?\d+$/.test(value) ? Number(value) + 1 : next + 1
    members.push(member(m[1], value, m[3] ? summarize(m[3]) : doc))
    doc = ''
  }
  return members
}

// The header states the `struct_size` contract once for every record, not on each field.
const STRUCT_SIZE_DOC =
  '`sizeof` the record the caller was compiled against, set with `FM_STRUCT_INIT(T)`.'

/** Fields of a C struct body, each with the doc above it or its trailing comment. */
function cStructFields(body) {
  const lines = body.split('\n')
  const fields = []
  let doc = ''
  for (let j = 0; j < lines.length; j++) {
    const t = lines[j].trim()
    if (!t) {
      doc = ''
      continue
    }
    if (t.startsWith('//')) continue
    if (t.startsWith('/*')) {
      let k = j
      while (!lines[k].includes('*/')) k++
      doc = summarize(commentAbove(lines, k))
      j = k
      continue
    }
    const { code, end } = readStatement(lines, j, false)
    let trailing = ''
    const tail = lines[end].match(/;\s*\/[*/]+<?\s*(.*)$/)
    let k = end
    if (tail) {
      const parts = [tail[1]]
      while (lines[end].includes('/*') && !parts.join(' ').includes('*/') && k + 1 < lines.length)
        parts.push(lines[++k].trim())
      trailing = summarize(parts.join(' ').replace(/\*\/.*$/, ''))
    }
    const decl = oneLine(code).replace(/;$/, '')
    const fn = decl.match(/\(\s*\*\s*([A-Za-z_]\w*)\s*\)/)
    const nested = decl.match(/\}\s*([A-Za-z_]\w*)$/)
    const plain = decl.match(/^(.*?)\s*\b([A-Za-z_]\w*)\s*((?:\[[^\]]*\])*)$/)
    const [name, type] = fn
      ? [fn[1], decl.replace(fn[0], '(*)')]
      : nested
        ? [nested[1], decl.slice(0, -nested[1].length).trim()]
        : [plain[2], `${plain[1]}${plain[3]}`]
    fields.push(field(name, type, doc || trailing || (name === 'struct_size' ? STRUCT_SIZE_DOC : '')))
    doc = ''
    j = k
  }
  return fields
}

function withContext(name, fn) {
  try {
    return fn()
  } catch (error) {
    throw new Error(`${name}: ${error.message}`)
  }
}

function parseCTypes(commit) {
  const lines = readSource(commit, C_HEADER).split('\n')
  const types = []
  const key = (name) => name.replace(/^fm_/, '').replace(/_(t|cb)$/, '')
  for (let i = 0; i < lines.length; i++) {
    if (!lines[i].startsWith('typedef ')) continue
    const summary = summarize(commentAbove(lines, i - 1))
    const block = lines[i].match(/^typedef (enum|struct) \{/)
    if (block) {
      // A one-line typedef closes on its own line; a block closes on a `}` in column 0.
      let end = i
      if (!/\}\s*[A-Za-z_]\w*\s*;\s*$/.test(lines[i]))
        while (!/^\}\s*[A-Za-z_]\w*\s*;\s*$/.test(lines[end])) end++
      const text = lines.slice(i, end + 1).join('\n')
      const name = text.match(/\}\s*([A-Za-z_]\w*)\s*;\s*$/)[1]
      const body = text.slice(text.indexOf('{') + 1, text.lastIndexOf('}'))
      const isEnum = block[1] === 'enum'
      types.push(
        typeEntry({
          name,
          kind: isEnum ? 'enum' : 'struct',
          signature: `typedef ${block[1]} { … } ${name}`,
          summary,
          family: typeFamily(key(name)),
          ...(isEnum ? { members: cEnumMembers(i === end ? body : body.replace(/^\n/, '')) } : {}),
          ...(isEnum ? {} : { fields: withContext(name, () => cStructFields(body)) })
        })
      )
      i = end
      continue
    }
    const decl = readDeclaration(lines, i)
    const signature = oneLine(decl.text).replace(/;$/, '')
    const fn = signature.match(/\(\s*\*\s*([A-Za-z_]\w*)\s*\)/)
    const opaque = signature.match(/^typedef struct \w+ ([A-Za-z_]\w*)$/)
    const name = fn ? fn[1] : signature.match(/([A-Za-z_]\w*)$/)[1]
    types.push(
      typeEntry({
        name,
        kind: fn ? 'callback' : opaque ? 'opaque' : 'typedef',
        signature,
        summary,
        family: typeFamily(key(name))
      })
    )
    i = decl.end
  }
  // Public macros; `FM_API` only marks exports. A redefinition (the C branch of a C++ guard) wins.
  const macros = new Map()
  let groupDoc = ''
  for (let i = 0; i < lines.length; i++) {
    const m = lines[i].match(/^#\s*define (FM_\w+)(\([^)]*\))?\s+(.*?)\s*$/)
    if (!m) continue
    if (m[1] === 'FM_API') continue
    // A define inside a preprocessor conditional is documented above the `#if` that opens the block.
    let above = i - 1
    for (let j = i - 1; j >= 0 && lines[j].trim() && !/\*\/\s*$/.test(lines[j]); j--)
      if (/^#\s*if/.test(lines[j])) above = j - 1
    const own = summarize(commentAbove(lines, above))
    // A define directly under another shares that group's comment; a redefinition keeps the first one.
    const doc =
      own ||
      (/^#\s*define FM_/.test(lines[i - 1] ?? '') ? groupDoc : '') ||
      (macros.get(m[1])?.summary ?? '')
    groupDoc = doc
    macros.set(
      m[1],
      typeEntry({
        name: m[1],
        kind: 'macro',
        signature: `#define ${m[1]}${m[2] ?? ''} ${m[3]}`,
        summary: doc,
        family: typeFamily(m[1].replace(/^FM_/, '').toLowerCase())
      })
    )
  }
  // The status codes live in their own header; they are the values an `fm_status_t` takes.
  const status = types.find((t) => t.name === 'fm_status_t')
  if (!status) throw new Error('formulon_c.h has no fm_status_t typedef.')
  const codes = [
    ...readSource(commit, C_STATUS_HEADER).matchAll(/^#define (FM_STATUS_\w+) \((-?\d+)\)\s*$/gm)
  ].map((m) => member(m[1], m[2]))
  if (!codes.length) throw new Error(`${C_STATUS_HEADER} defines no FM_STATUS_* code.`)
  status.members = codes
  return [...types, ...macros.values()]
}

/**
 * Types sorted by family in page order, then by name. Anchors are lower case; two names that differ
 * only in case (`UNCHANGED`, `Unchanged`) each carry their kind as well.
 */
function finishTypes(types) {
  const folded = new Map()
  for (const t of types) folded.set(t.anchor, (folded.get(t.anchor) ?? 0) + 1)
  for (const t of types) if (folded.get(t.anchor) > 1) t.anchor = `${t.anchor}-${t.kind}`
  const rank = new Map(FAMILY_IDS.map((id, i) => [id, i]))
  const byName = (a, b) => {
    const x = a.name.toLowerCase()
    const y = b.name.toLowerCase()
    return x < y ? -1 : x > y ? 1 : a.name < b.name ? -1 : a.name > b.name ? 1 : 0
  }
  return [...types].sort((a, b) => rank.get(a.family) - rank.get(b.family) || byName(a, b))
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
  const ledger = parseLedger(commit)
  const python = finish(parsePython(commit))
  const pyTypes = parsePythonTypes(
    commit,
    new Set(python.filter((e) => e.owner === 'Formulon').map((e) => bare(e.name)))
  )
  return {
    $comment:
      'Generated by scripts/gen-api-reference.mjs from the engine declarations; do not edit.',
    version,
    source: {
      repository: REPOSITORY,
      version,
      commit,
      files: {
        ...SOURCE_FILES,
        python: [...new Set([...SOURCE_FILES.python, ...pyTypes.files])].sort()
      }
    },
    surfaces: joinLedger(
      {
        wasm: finish(parseWasm(commit)),
        python,
        c: finish(parseC(commit))
      },
      ledger
    ),
    types: joinTypeLedger(
      {
        wasm: finishTypes(parseWasmTypes(commit)),
        python: finishTypes(pyTypes.types),
        c: finishTypes(parseCTypes(commit))
      },
      ledger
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
    // The Python list also names every module that defines an exported type.
    const files = source.files
    if (
      !files ||
      REQUIRED_SURFACES.some(
        (surface) =>
          !Array.isArray(files[surface]) ||
          files[surface].some((f) => typeof f !== 'string') ||
          SOURCE_FILES[surface].some((f) => !files[surface].includes(f))
      )
    )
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
  problems.push(...validateTypes(doc.types, familyIds))
  return problems
}

const TYPE_KINDS_BY_SURFACE = {
  wasm: ['interface', 'class', 'enum', 'type', 'const'],
  python: ['dataclass', 'typeddict', 'class', 'exception', 'enum', 'alias', 'constant'],
  c: ['struct', 'enum', 'opaque', 'typedef', 'callback', 'macro']
}

function validateTypes(types, familyIds) {
  const problems = []
  if (!types || typeof types !== 'object' || Array.isArray(types))
    return ['snapshot has no types object.']
  for (const surface of Object.keys(types))
    if (!REQUIRED_SURFACES.includes(surface)) problems.push(`snapshot has unknown type surface "${surface}".`)
  const isText = (v) => typeof v === 'string'
  for (const surface of REQUIRED_SURFACES) {
    const list = types[surface]
    if (!Array.isArray(list)) {
      problems.push(`snapshot type surface "${surface}" is missing or is not an array.`)
      continue
    }
    const anchors = new Set()
    for (const t of list) {
      const label = `${surface} type ${t?.name ?? '(unnamed)'}`
      if (!t || typeof t !== 'object' || !isText(t.name) || !isText(t.signature) || !isText(t.summary)) {
        problems.push(`${label} has no name, signature or summary string.`)
        continue
      }
      if (!TYPE_KINDS_BY_SURFACE[surface].includes(t.kind)) problems.push(`${label} has unknown kind "${t.kind}".`)
      if (!familyIds.has(t.family)) problems.push(`${label} has unknown family "${t.family}".`)
      if (![`type-${t.name.toLowerCase()}`, `type-${t.name.toLowerCase()}-${t.kind}`].includes(t.anchor))
        problems.push(`${label} has anchor "${t.anchor}".`)
      if (anchors.has(t.anchor)) problems.push(`${label} repeats anchor "${t.anchor}".`)
      anchors.add(t.anchor)
      for (const [key, value] of [['fields', 'type'], ['members', 'value']]) {
        if (!(key in t)) continue
        if (
          !Array.isArray(t[key]) ||
          t[key].some((m) => !isText(m?.name) || !isText(m?.[value]) || ('summary' in m && !isText(m.summary)))
        )
          problems.push(`${label} has malformed ${key}.`)
      }
    }
  }
  return problems
}

/** Human-readable differences between two type lists. */
function diffTypes(surface, ours, theirs) {
  const byName = (list) => new Map(list.map((t) => [t.name, t]))
  const a = byName(theirs)
  const b = byName(ours)
  const out = []
  for (const [k, t] of b) if (!a.has(k)) out.push(`+ ${surface} type: ${t.name}`)
  for (const k of a.keys()) if (!b.has(k)) out.push(`- ${surface} type: ${k}`)
  for (const [k, t] of b)
    if (a.has(k) && JSON.stringify(a.get(k)) !== JSON.stringify(t)) out.push(`~ ${surface} type: ${k} changed`)
  if (!out.length && JSON.stringify(ours) !== JSON.stringify(theirs)) out.push(`~ ${surface} types: order changed`)
  return out
}

/** Each page must embed every non-empty family of its surface exactly once, and nothing else. */
function checkPages(doc, surfaces) {
  const problems = []
  const familiesOf = (list) =>
    new Set(
      (Array.isArray(list) ? list : [])
        .filter((entry) => entry && typeof entry === 'object')
        .map((entry) => entry.family)
    )
  for (const surface of surfaces) {
    if (!Array.isArray(doc.surfaces?.[surface])) continue
    const used = { methods: familiesOf(doc.surfaces[surface]), types: familiesOf(doc.types?.[surface]) }
    for (const page of PAGES[surface]) {
      const text = fs.readFileSync(path.join(root, page), 'utf-8')
      const tags = [
        ...text.matchAll(
          /<ApiReferenceTable\s+surface="(\w+)"(?:\s+family="([\w-]+)")?(?:\s+kind="(\w+)")?/g
        )
      ]
      const seen = { methods: new Map(), types: new Map() }
      for (const [, s, f, k = 'methods'] of tags) {
        const what = k === 'types' ? 'types' : 'symbols'
        if (s !== surface) problems.push(`${page} embeds surface "${s}"; expected "${surface}".`)
        else if (!Object.hasOwn(used, k)) problems.push(`${page} embeds unknown kind "${k}".`)
        else if (f === undefined) for (const id of used[k]) seen[k].set(id, (seen[k].get(id) ?? 0) + 1)
        else if (!used[k].has(f))
          problems.push(`${page} embeds family "${f}", which has no ${surface} ${what}.`)
        else seen[k].set(f, (seen[k].get(f) ?? 0) + 1)
      }
      for (const k of Object.keys(used))
        for (const id of used[k]) {
          const n = seen[k].get(id) ?? 0
          if (n !== 1)
            problems.push(
              `${page} embeds the ${surface} ${k === 'types' ? 'types' : 'family'} "${id}" ${n} times; expected once.`
            )
        }
      // A type anchor must not collide with a heading id of the page.
      const headings = new Set([...text.matchAll(/\{#([\w-]+)\}/g)].map((m) => m[1]))
      for (const t of doc.types?.[surface] ?? [])
        if (headings.has(t?.anchor)) problems.push(`${page} has a heading with the type anchor "${t.anchor}".`)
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
    lead: 'Every symbol of the three generated references in one alphabetical table: the functions and methods, and the types, enums and constants they take and return. A row lists the JavaScript name, the Python name and the C name that do the same job or describe the same type, each linking to its place in the reference. A type links to its own row in the types table of its section. A blank cell means the surface has no counterpart; a C function or type has a row of its own only when it is C-only. Rows are joined through the public-name ledger, so one operation or one type is one row. The table is generated with the references from the same source revision.',
    columns: ['Symbol', 'JavaScript', 'Python', 'C', 'Description'],
    prefix: '/api'
  },
  ja: {
    description:
      'Formulon API の WASM・Python・C のシンボルを英字順の 1 つの表に並べ、他のサーフェスでの対応名と、リファレンスの該当の節へのリンクを載せた索引です。',
    title: 'シンボル索引',
    lead: '生成される 3 つのリファレンスのシンボルを、英字順の 1 つの表にまとめています。関数とメソッドのほか、それらが受け取り、返す型、列挙型、定数も載せています。1 行に、同じ働きをする、または同じ型を表す JavaScript の名前、Python の名前、C の名前を並べ、それぞれリファレンスの該当箇所にリンクしています。型のリンク先は、その節の型の表にある、その型の行です。空欄は、そのサーフェスに対応するシンボルがないことを表し、C の関数や型が単独の行になるのは C 専用の場合だけです。行は公開名の台帳を通して結合するため、1 つの操作や 1 つの型は 1 行になります。表はリファレンスと同じソースのリビジョンから生成します。',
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
    const table = line.match(/<ApiReferenceTable\s+surface="\w+"\s+family="([\w-]+)"(\s+kind="types")?/)
    if (table && !table[2]) anchors.set(table[1], heading)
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
    if (['kind', 'scope', 'namespace', 'enum', 'c', 'js', 'py'].includes(key)) current[key] = value
    else if (key === 'surfaces') current.surfaces = value.replace(/[[\]\s]/g, '').split(',')
    else if (key === 'handle')
      current.handle = Object.fromEntries(
        [...value.matchAll(/\b(class|js|py): (\w+|\[[^\]]*\])/g)].map((m) => [
          m[1],
          m[2].startsWith('[') ? m[2].slice(1, -1).split(/,\s*/) : m[2]
        ])
      )
  }
  return entries.filter((e) => [...CALLABLE_KINDS, ...TYPE_KINDS].includes(e.kind))
}

const CALLABLE_KINDS = ['op', 'list', 'factory', 'free']
// Ledger kinds that name a type; a `constant` that belongs to an enum is one of its members.
const TYPE_KINDS = ['record', 'enum', 'typedef', 'constant']

/** Tags every type with the id of the ledger entry that names it on its surface. */
function joinTypeLedger(types, entries) {
  const by = { wasm: new Map(), python: new Map(), c: new Map() }
  for (const e of entries) {
    if (!TYPE_KINDS.includes(e.kind) || e.enum) continue
    if (e.js) by.wasm.set(e.js, e)
    if (e.py) by.python.set(e.py, e)
    if (e.c) by.c.set(e.c, e)
  }
  return Object.fromEntries(
    Object.entries(types).map(([surface, list]) => [
      surface,
      list.map((t) => {
        const entry = by[surface].get(t.name)
        return entry ? { ...t, ledger: entry.id } : t
      })
    ])
  )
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
    if (!CALLABLE_KINDS.includes(e.kind)) continue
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
    const anchor = entry.anchor ?? anchors[surface].get(entry.family)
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
  // A row is one ledger entry. A member the ledger does not name (a property such as `index`) joins
  // the member of the same object and the same snake_case name on the other binding.
  const keyOf = (e, fallback) => (e.ledger ? `ledger:${e.ledger}` : fallback)
  for (const e of doc.surfaces.wasm) {
    const row = rowOf(keyOf(e, `member:${e.owner}:${e.name.replace(/[^.]*$/, (b) => snake(b))}`), bare(e.name))
    row.wasm ??= e
    row.summary ||= e.summary
  }
  for (const e of doc.surfaces.python) {
    const row = rowOf(keyOf(e, `member:${e.owner}:${e.name}`), bare(e.name))
    row.python ??= e
    row.summary ||= e.summary
  }
  for (const e of doc.surfaces.c) {
    const row = rowOf(keyOf(e, `c:${e.name}`), e.name)
    row.c ??= e
    row.summary ||= e.summary
  }
  // A type links to its own row in the types table; the ledger joins the surfaces as for methods.
  for (const surface of ['wasm', 'python', 'c']) {
    for (const t of doc.types?.[surface] ?? []) {
      const row = rowOf(keyOf(t, `type:${surface}:${t.name}`), t.name)
      row[surface] ??= t
      row.summary ||= t.summary
    }
  }
  // One row per status code: the C macro and the `StatusCode` member of each binding with its value.
  const statusOf = (surface, name) => doc.types?.[surface]?.find((t) => t.name === name)
  const byValue = (type) => new Map((type?.members ?? []).map((m) => [m.value, m]))
  const statusTypes = {
    wasm: statusOf('wasm', 'StatusCode'),
    python: statusOf('python', 'StatusCode'),
    c: statusOf('c', 'fm_status_t')
  }
  const bindings = { wasm: byValue(statusTypes.wasm), python: byValue(statusTypes.python) }
  for (const code of statusTypes.c?.members ?? []) {
    const js = bindings.wasm.get(code.value)
    const row = rowOf(`status:${code.value}`, js ? `StatusCode.${js.name}` : code.name)
    row.c = { name: code.name, anchor: statusTypes.c.anchor }
    for (const surface of ['wasm', 'python']) {
      const m = bindings[surface].get(code.value)
      if (m) row[surface] = { name: `StatusCode.${m.name}`, anchor: statusTypes[surface].anchor }
    }
    row.summary = `Status code ${code.value}.`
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
  // Rows that share a label are told apart by the class they are called on (`Sheet.insertRows`,
  // `Table.insertRows`); a group without one distinct owner per row keeps the bare label.
  const byLabel = new Map()
  for (const r of rows.values()) byLabel.set(r.label, [...(byLabel.get(r.label) ?? []), r])
  for (const group of byLabel.values()) {
    if (group.length < 2) continue
    const owners = group.map((r) => r.wasm?.owner ?? r.python?.owner)
    if (owners.some((o) => !o) || new Set(owners).size !== owners.length) continue
    group.forEach((r, i) => {
      r.shown = `${OWNER_LABELS[owners[i]] ?? owners[i]}.${r.label}`
    })
  }
  const sorted = [...rows.values()].sort(
    (a, b) =>
      a.label.toLowerCase().localeCompare(b.label.toLowerCase()) ||
      (a.shown ?? a.label).localeCompare(b.shown ?? b.label) ||
      a.sort.localeCompare(b.sort)
  )
  for (const r of sorted) {
    lines.push(
      `| \`${cell(r.shown ?? r.label)}\` | ${r.wasm ? link('wasm', r.wasm) : ''} | ${r.python ? link('python', r.python) : ''} | ${r.c ? link('c', r.c) : ''} | ${cell(r.summary ?? '')} |`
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
          ),
          ...diffTypes(
            surface,
            fresh.types[surface],
            Array.isArray(committed.types?.[surface]) ? committed.types[surface] : []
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
    (surface) =>
      `${surface} ${committed.surfaces[surface].length} + ${committed.types[surface].length} types`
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
  const counts = Object.entries(doc.surfaces).map(
    ([s, e]) => `${s} ${e.length} + ${doc.types[s].length} types`
  )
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
