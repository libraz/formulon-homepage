// Generates src/data/compat-cases.json, the Excel value every compatibility case returns under
// each measured profile, from the goldens in the engine checkout read through git (branch
// `develop`, or `--ref <commit>`).
//
// A case matches a golden when the formula is the same up to spacing, the golden sits in Z1, and
// every seed cell of the case is in the golden setup with the same input. Only measured targets
// are read; estimated profiles have no captures. `--check` validates the committed snapshot
// against the cases in src/components/demos/compatCases.ts, regenerates it from the recorded
// commit and compares it with `develop`. Without the checkout (CI builds the site alone) only the
// case-set comparison runs.
import { execFileSync } from 'node:child_process'
import fs from 'node:fs'
import path from 'node:path'
import { fileURLToPath } from 'node:url'
import { COMPAT_CASES, matchesExcel, caseKey } from '../src/components/demos/compatCases.ts'

const root = path.resolve(fileURLToPath(new URL('..', import.meta.url)))
const OUT = path.join(root, 'src/data/compat-cases.json')
const SRC = path.resolve(root, process.env.FORMULON_SRC ?? '../formulon')
const BRANCH = 'develop'
const TARGETS = 'tests/oracle/targets'

const isCommit = (ref) => typeof ref === 'string' && /^[a-f0-9]{40}$/.test(ref)

function git(args, input, encoding = 'utf-8') {
  return execFileSync('git', ['-C', SRC, ...args], {
    encoding,
    input,
    maxBuffer: 1024 * 1024 * 1024,
    stdio: [input === undefined ? 'ignore' : 'pipe', 'pipe', 'pipe']
  })
}

function resolveCommit(ref) {
  if (!fs.existsSync(SRC)) return null
  try {
    return git(['rev-parse', '--verify', '--quiet', `${ref}^{commit}`]).trim()
  } catch {
    return null
  }
}

const allCases = () => Object.values(COMPAT_CASES).flat()

/** Seed formulas that stand for an error constant typed into the cell. */
const ERROR_FORMULAS = { '=1/0': '#DIV/0!', '=NA()': '#N/A' }

/** Golden inputs a seed cell is equivalent to, in the setup schema. */
function seedSetups(input) {
  if (typeof input === 'number') return [{ kind: 'number', value: input }]
  if (!input.startsWith('=')) return [{ kind: 'text', value: input }]
  const forms = [{ kind: 'formula', formula: input }]
  if (ERROR_FORMULAS[input]) forms.push({ kind: 'error', code: ERROR_FORMULAS[input] })
  return forms
}

const sameInput = (cell, input) =>
  cell !== undefined &&
  seedSetups(input).some((form) => JSON.stringify(cell) === JSON.stringify(form))

/** Drops the spaces goldens keep around separators and operators, outside string literals. */
const normalize = (formula) =>
  formula
    .split(/("(?:[^"]|"")*")/)
    .map((part, i) => (i % 2 ? part : part.replace(/\s*([,;()=<>+\-*/&^:])\s*/g, '$1')))
    .join('')

/** A golden expectation in the display form `excel` uses; null when it has no single value. */
function display(expect) {
  switch (expect?.kind) {
    case 'number':
      return String(expect.value).replace('e', 'E')
    case 'bool':
      return expect.value ? 'TRUE' : 'FALSE'
    case 'text':
      return `"${expect.value}"`
    case 'error':
      return expect.code
    default:
      return null
  }
}

/** Measured targets: a directory whose goldens record a real Excel build. */
function measuredProfiles(commit) {
  const dirs = git(['ls-tree', '--name-only', `${commit}:${TARGETS}`])
    .split('\n')
    .filter(Boolean)
  return dirs.filter((dir) => {
    try {
      return git(['ls-tree', '--name-only', `${commit}:${TARGETS}/${dir}/golden`]).includes(
        '.golden.json'
      )
    } catch {
      return false
    }
  })
}

/** Reads every formula golden of one profile in a single `cat-file --batch` pass. */
function readGoldens(commit, profile) {
  const dir = `${TARGETS}/${profile}/golden`
  const files = git(['ls-tree', '--name-only', `${commit}:${dir}`])
    .split('\n')
    .filter((name) => name.endsWith('.golden.json'))
  const request = files.map((name) => `${commit}:${dir}/${name}\n`).join('')
  const out = git(['cat-file', '--batch'], request, null)
  const cases = []
  let at = 0
  while (at < out.length) {
    const eol = out.indexOf(0x0a, at)
    const size = Number(out.subarray(at, eol).toString().split(' ')[2])
    cases.push(...JSON.parse(out.subarray(eol + 1, eol + 1 + size).toString('utf-8')).cases)
    at = eol + 1 + size + 1
  }
  return cases
}

function matchCase(item, goldens) {
  const formula = normalize(item.formula)
  for (const c of goldens) {
    if (c.skipped || c.merges || c.names || normalize(c.formula) !== formula) continue
    if ((c.formula_cell ?? 'Z1') !== 'Z1') continue
    const setup = c.setup ?? {}
    if (!(item.cells ?? []).every(([address, input]) => sameInput(setup[address], input))) continue
    const shown = display(c.expect)
    if (shown !== null) return shown
  }
  return null
}

function generate(commit) {
  const profiles = measuredProfiles(commit)
  const values = Object.fromEntries(allCases().map((item) => [caseKey(item), {}]))
  for (const profile of profiles) {
    const goldens = readGoldens(commit, profile)
    for (const item of allCases()) {
      const shown = matchCase(item, goldens)
      if (shown !== null) values[caseKey(item)][profile] = shown
    }
  }
  return {
    $comment: `Generated by scripts/gen-compat-cases.mjs from the measured goldens (${BRANCH} branch of the formulon repo); do not edit.`,
    ref: commit,
    profiles,
    values
  }
}

/** Every case's own `excel` value must be what its own profile captured. */
function consistency(doc) {
  const problems = []
  for (const item of allCases()) {
    const captured = doc.values?.[caseKey(item)]?.[item.profile]
    if (captured === undefined)
      problems.push(`${item.formula} has no ${item.profile} capture; compatCases.ts cites one.`)
    else if (!matchesExcel(captured, item.excel))
      problems.push(
        `${item.formula} is ${item.excel} in compatCases.ts but ${captured} in the ${item.profile} golden.`
      )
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
  const rel = path.relative(root, OUT)
  if (!fs.existsSync(OUT)) {
    console.error(`${rel} is missing. Run \`yarn gen:compat-cases\`.`)
    process.exit(1)
  }
  const committed = JSON.parse(fs.readFileSync(OUT, 'utf-8'))
  const problems = []
  const want = [...new Set(allCases().map(caseKey))].sort()
  const have = Object.keys(committed.values ?? {}).sort()
  if (JSON.stringify(want) !== JSON.stringify(have))
    problems.push(
      `${rel} does not cover the cases in compatCases.ts. Run \`yarn gen:compat-cases\`.`
    )
  problems.push(...consistency(committed))
  if (!isCommit(committed.ref)) problems.push(`${rel} has no valid recorded ref.`)
  else if (resolveCommit(committed.ref) === committed.ref) {
    try {
      if (json(generate(committed.ref)) !== json(committed))
        problems.push(`${rel} differs from the goldens at its recorded ref ${committed.ref}.`)
      const tip = resolveCommit(BRANCH)
      if (
        tip &&
        tip !== committed.ref &&
        JSON.stringify(generate(tip).values) !== JSON.stringify(committed.values)
      )
        problems.push(
          `${rel} differs from the goldens at ${BRANCH} (${tip.slice(0, 12)}). Run \`yarn gen:compat-cases\`.`
        )
    } catch (error) {
      problems.push(`could not regenerate from the goldens: ${error.message}`)
    }
  } else {
    console.log(
      `note: ${SRC} does not contain recorded ref ${committed.ref}; golden comparison skipped.`
    )
  }
  if (problems.length) {
    console.error(`\nCompat case check failed (${problems.length} problem(s)):\n`)
    for (const p of problems) console.error(`  ${p}`)
    console.error('')
    process.exit(1)
  }
  console.log(
    `Compat case check passed (${want.length} cases, ${committed.profiles.length} profiles at ${committed.ref.slice(0, 12)}).`
  )
}

function runGenerate(ref) {
  const commit = resolveCommit(ref ?? BRANCH)
  if (!commit) {
    console.error(`${SRC} has no ${ref ?? BRANCH}. Set FORMULON_SRC to the formulon checkout.`)
    process.exit(1)
  }
  const doc = generate(commit)
  const problems = consistency(doc)
  if (problems.length) {
    for (const p of problems) console.error(`  ${p}`)
    process.exit(1)
  }
  fs.writeFileSync(OUT, json(doc))
  const captured = Object.values(doc.values).reduce((n, row) => n + Object.keys(row).length, 0)
  console.log(
    `Wrote ${path.relative(root, OUT)} (${captured} captures, ${doc.profiles.length} profiles at ${commit.slice(0, 12)}).`
  )
}

if (process.argv[1] === fileURLToPath(import.meta.url)) {
  try {
    const { check, ref } = parseArgs()
    if (check) runCheck()
    else runGenerate(ref)
  } catch (error) {
    console.error(error.message)
    process.exit(1)
  }
}
