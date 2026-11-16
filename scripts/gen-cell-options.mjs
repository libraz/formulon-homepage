// Generates src/data/cell-options.json, the top-level keys of formulon-cell's
// `SpreadsheetOptions`, from one immutable commit of the sibling checkout read through git.
//
// The same snapshot records two more facts of that commit: the interaction operations
// (`INTERACTION_OPERATIONS`, which src/cell/options.md must list by name) and the built-in UI
// dictionaries (the files under src/i18n/locales, which scripts/check-facts.mjs counts against).
//
// `--check` validates the committed snapshot and requires src/cell/options.md and
// src/ja/cell/options.md to document exactly its key set, in the tables whose first header
// cell is `Option` / `オプション`. When the recorded commit is available it also regenerates
// from it; without the checkout (Cloudflare builds the site alone) that step is skipped.
// Use `--ref <full commit>` to generate a new snapshot.
import { execFileSync } from 'node:child_process'
import fs from 'node:fs'
import path from 'node:path'
import { fileURLToPath } from 'node:url'

const root = path.resolve(fileURLToPath(new URL('..', import.meta.url)))
const OUT = path.join(root, 'src/data/cell-options.json')
const SRC = path.resolve(root, process.env.FORMULON_CELL_SRC ?? '../formulon-cell')
const DECL_FILE = 'packages/formulon-cell/src/api/spreadsheet/types.ts'
const DECL_NAME = 'SpreadsheetOptions'
const OPERATIONS_FILE = 'packages/formulon-cell/src/commands/interaction-policy.ts'
const LOCALES_DIR = 'packages/formulon-cell/src/i18n/locales/'
const PAGES = { en: 'src/cell/options.md', ja: 'src/ja/cell/options.md' }
const OPTION_HEADERS = new Set(['Option', 'オプション'])
const SEPARATOR = /^\|[\s:|-]+$/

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

const oneLine = (text) => text.replace(/\s+/g, ' ').trim()

const stripComments = (text) =>
  text.replace(/\/\*[\s\S]*?\*\//g, '').replace(/(^|\s)\/\/.*$/gm, '$1')

/** Bracket depth of TypeScript text: `([{<` open, `)]}>` close, `=>` and string literals ignored. */
function bracketDepth(text) {
  let depth = 0
  let quote = null
  for (let i = 0; i < text.length; i++) {
    const ch = text[i]
    if (quote) {
      if (ch === quote && text[i - 1] !== '\\') quote = null
    } else if (ch === "'" || ch === '"' || ch === '`') quote = ch
    else if ('([{<'.includes(ch)) depth++
    else if (')]}'.includes(ch) || (ch === '>' && text[i - 1] !== '=')) depth--
  }
  return depth
}

/** Lines from `start` until the comment-free text closes with `;` at bracket depth 0. */
function readStatement(lines, start) {
  for (let i = start; i < lines.length; i++) {
    const code = stripComments(lines.slice(start, i + 1).join('\n'))
    if (/;\s*$/.test(code) && bracketDepth(code) <= 0) return { code, end: i }
  }
  throw new Error(`Unterminated member starting at line ${start + 1} of ${DECL_FILE}`)
}

/** Top-level members of `export interface SpreadsheetOptions { ... }`, in declaration order. */
function parseOptions(commit) {
  const lines = readSource(commit, DECL_FILE).split('\n')
  const start = lines.findIndex((l) => l.startsWith(`export interface ${DECL_NAME} `))
  if (start < 0) throw new Error(`${DECL_FILE} has no interface ${DECL_NAME} at ${commit}`)
  if (lines[start] !== `export interface ${DECL_NAME} {`)
    throw new Error(`${DECL_NAME} has a heritage clause; its inherited keys are not read.`)
  const keys = []
  let i = start + 1
  for (; i < lines.length && !/^\}/.test(lines[i]); i++) {
    if (/^\s*(?:$|\/\/|\/\*|\*)/.test(lines[i])) continue
    const m = lines[i].match(/^ {2}(?:readonly )?([A-Za-z_$][\w$]*)(\?)?\s*([:(<])/)
    if (!m) throw new Error(`Unrecognized ${DECL_NAME} member at line ${i + 1}: ${lines[i]}`)
    const { code, end } = readStatement(lines, i)
    const rest = oneLine(code)
      .replace(/;$/, '')
      .replace(/^(?:readonly )?/, '')
      .slice(m[1].length + (m[2] ? 1 : 0))
      .trim()
    keys.push({
      name: m[1],
      type: rest.startsWith(':') ? rest.slice(1).trim() : rest,
      optional: m[2] === '?'
    })
    i = end
  }
  if (i >= lines.length) throw new Error(`${DECL_NAME} is not closed in ${DECL_FILE}`)
  return keys
}

/** Names in `export const INTERACTION_OPERATIONS = [ ... ] as const`, in order. */
function parseOperations(commit) {
  const body = stripComments(readSource(commit, OPERATIONS_FILE)).match(
    /export const INTERACTION_OPERATIONS = \[([^\]]*)\] as const/
  )
  if (!body) throw new Error(`${OPERATIONS_FILE} has no INTERACTION_OPERATIONS list at ${commit}`)
  return [...body[1].matchAll(/'([A-Za-z]+)'/g)].map((m) => m[1])
}

/** Locale ids of the built-in UI dictionaries: the `.ts` files under src/i18n/locales. */
function parseUiLocales(commit) {
  return execFileSync('git', ['-C', SRC, 'ls-tree', '--name-only', commit, LOCALES_DIR], {
    encoding: 'utf-8'
  })
    .split('\n')
    .map((file) => file.slice(LOCALES_DIR.length).match(/^([A-Za-z-]+)\.ts$/)?.[1])
    .filter(Boolean)
    .sort()
}

function generate(commit) {
  return {
    $comment: `Generated by scripts/gen-cell-options.mjs from formulon-cell's ${DECL_NAME}, INTERACTION_OPERATIONS and i18n locales; do not edit.`,
    ref: commit,
    keys: parseOptions(commit),
    interactionOperations: parseOperations(commit),
    uiLocales: parseUiLocales(commit)
  }
}

function validateSnapshot(doc) {
  if (!doc || typeof doc !== 'object' || Array.isArray(doc))
    return ['snapshot root must be an object.']
  const problems = []
  if (!isCommit(doc.ref)) problems.push('ref must be a full 40-character git commit hash.')
  if (!Array.isArray(doc.keys) || doc.keys.length === 0) {
    problems.push('keys must be a non-empty array.')
    return problems
  }
  for (const field of ['interactionOperations', 'uiLocales'])
    if (!Array.isArray(doc[field]) || doc[field].length === 0)
      problems.push(`${field} must be a non-empty array.`)
  const seen = new Set()
  for (const key of doc.keys) {
    if (
      typeof key?.name !== 'string' ||
      typeof key.type !== 'string' ||
      typeof key.optional !== 'boolean'
    ) {
      problems.push(`malformed key entry: ${JSON.stringify(key)}`)
      continue
    }
    if (seen.has(key.name)) problems.push(`duplicate key: ${key.name}`)
    seen.add(key.name)
  }
  return problems
}

/** Backticked identifiers in the first cell of each row of the page's option tables. */
function documentedKeys(text) {
  const names = new Set()
  const lines = text.split('\n')
  let fenced = false
  let inOptionTable = false
  for (let i = 0; i < lines.length; i++) {
    const line = lines[i]
    if (/^\s*(?:```|~~~)/.test(line)) fenced = !fenced
    if (fenced || !line.startsWith('|')) {
      inOptionTable = false
      continue
    }
    if (SEPARATOR.test(line)) continue
    const first = line.split('|')[1].trim()
    if (SEPARATOR.test(lines[i + 1] ?? '')) {
      inOptionTable = OPTION_HEADERS.has(first)
      continue
    }
    if (!inOptionTable) continue
    for (const m of first.matchAll(/`([A-Za-z_$][\w$]*)`/g)) names.add(m[1])
  }
  return names
}

/** The sentence listing the interaction operations: its count and its backticked names. */
function documentedOperations(text) {
  const line = text.split('\n').find((l) => /^(?:The \d+ operation names|\d+ の操作名)/.test(l))
  if (!line) return null
  return {
    count: Number(line.match(/\d+/)[0]),
    names: [...line.matchAll(/`([A-Za-z]+)`/g)].map((m) => m[1])
  }
}

function checkPages(doc) {
  const problems = []
  for (const [locale, page] of Object.entries(PAGES)) {
    const file = path.join(root, page)
    if (!fs.existsSync(file)) continue
    const documented = documentedOperations(fs.readFileSync(file, 'utf-8'))
    const expected = doc.interactionOperations ?? []
    if (!documented) {
      problems.push(`${locale}: ${page} has no sentence listing the interaction operations ("The N operation names are ...").`)
    } else if (documented.count !== expected.length) {
      problems.push(`${locale}: ${page} says ${documented.count} operation names but INTERACTION_OPERATIONS has ${expected.length}.`)
    } else if (documented.names.join() !== expected.join()) {
      problems.push(
        `${locale}: ${page} lists operations [${documented.names}] but INTERACTION_OPERATIONS is [${expected}].`
      )
    }
  }
  const expected = new Set(doc.keys.map((k) => k.name))
  for (const [locale, page] of Object.entries(PAGES)) {
    const file = path.join(root, page)
    if (!fs.existsSync(file)) {
      problems.push(`${page} is missing.`)
      continue
    }
    const documented = documentedKeys(fs.readFileSync(file, 'utf-8'))
    for (const name of expected)
      if (!documented.has(name))
        problems.push(`${locale}: \`${name}\` is not documented in ${page}.`)
    for (const name of documented)
      if (!expected.has(name))
        problems.push(`${locale}: \`${name}\` in ${page} is not a ${DECL_NAME} key.`)
  }
  return problems
}

const json = (doc) => `${JSON.stringify(doc, null, 2)}\n`

function parseArgs() {
  const args = process.argv.slice(2)
  let check = false
  let ref
  for (let i = 0; i < args.length; i++) {
    if (args[i] === '--check' && !check) check = true
    else if (args[i] === '--ref' && ref === undefined && args[i + 1]) ref = args[++i]
    else throw new Error(`Unknown or repeated argument: ${args[i]}`)
  }
  if (check && ref) throw new Error('Use --ref when generating a snapshot, not with --check.')
  if (ref !== undefined && !isCommit(ref))
    throw new Error('--ref requires a full 40-character lowercase commit hash.')
  return { check, ref }
}

function runCheck() {
  if (!fs.existsSync(OUT)) {
    console.error(`${path.relative(root, OUT)} is missing. Run \`yarn gen:cell-options\`.`)
    process.exit(1)
  }
  const committed = JSON.parse(fs.readFileSync(OUT, 'utf-8'))
  const problems = validateSnapshot(committed)
  if (commitExists(committed.ref)) {
    try {
      if (json(generate(committed.ref)) !== json(committed))
        problems.push(`snapshot differs from ${DECL_NAME} at the recorded ref ${committed.ref}.`)
    } catch (error) {
      problems.push(`could not regenerate from ${committed.ref}: ${error.message}`)
    }
  } else {
    console.log(
      `note: ${SRC} does not contain recorded ref ${committed.ref ?? '(missing)'}; source comparison skipped.`
    )
  }
  if (Array.isArray(committed.keys)) problems.push(...checkPages(committed))
  if (problems.length) {
    console.error(`\nCell options check failed (${problems.length} problem(s)):\n`)
    for (const p of problems) console.error(`  ${p}`)
    console.error(
      `\nDocument exactly the snapshot's keys in ${Object.values(PAGES).join(' and ')}, or run \`yarn gen:cell-options --ref <full commit>\`.\n`
    )
    process.exit(1)
  }
  console.log(
    `Cell options check passed (${committed.keys.length} keys at ${committed.ref.slice(0, 12)}).`
  )
}

function runGenerate(ref) {
  let commit = ref
  if (!commit) {
    commit = fs.existsSync(OUT) ? JSON.parse(fs.readFileSync(OUT, 'utf-8')).ref : undefined
    if (!isCommit(commit)) {
      console.error('No valid recorded ref. Pass --ref <full commit> to generate the snapshot.')
      process.exit(1)
    }
  }
  if (!commitExists(commit)) {
    console.error(
      `${SRC} does not contain commit ${commit}. Set FORMULON_CELL_SRC to the formulon-cell checkout with that commit.`
    )
    process.exit(1)
  }
  const doc = generate(commit)
  fs.writeFileSync(OUT, json(doc))
  console.log(
    `Wrote ${path.relative(root, OUT)} (${doc.keys.length} keys at ${commit.slice(0, 12)}).`
  )
}

try {
  const { check, ref } = parseArgs()
  if (check) runCheck()
  else runGenerate(ref)
} catch (error) {
  console.error(error.message)
  process.exit(1)
}
