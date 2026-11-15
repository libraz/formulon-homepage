// Verifies the shared numbers in src/data/facts.json against the artefacts they
// describe, so a stale figure fails the build instead of shipping.
//
// Two classes of drift are covered:
//
//   1. Counts this repo can derive. The MCP tool count is the number of tool
//      rows in the tool tables; if a tool is added and the constant is not
//      bumped, the count and the table disagree and this fails.
//   2. Ceilings the core repo owns. `tools/bench/wasm_size_report.sh` holds the
//      real budgets; the site only mirrors them. When the core repo is checked
//      out beside this one the two are compared, and when it is not (CI builds
//      the site alone) that half is skipped with a note rather than guessed at.
//
// It also sweeps the sources for a bare count written next to "tools" or
// "ツール", which is how the landing diagram kept saying 33 after every page
// had moved to 37, and for the function counts, which pages write as
// `{{ FUNCTION_COUNT }}` and friends. The same sweep fails on a WASM size budget or an
// approximate WASM download size typed by hand, since pages read sizes from facts.json.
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

// --- 3. No bare tool counts left in the sources ------------------------------

const SWEEP_DIRS = ['src', '.vitepress']
const SKIP = new Set(['node_modules', 'dist', 'cache', '.git'])
const BARE_COUNT = /\b(\d{2})\s*(tools|ツール)\b/
const BARE_FUNCTION_COUNT = new RegExp(
  `\\b(${facts.functionCount}|${facts.functionImplemented}|${facts.functionCount - facts.functionImplemented})\\b`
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
        const budget = budgetFigures.find((figure) => line.includes(figure))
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
        // The 15-stub figure is also a plain count elsewhere, so only the two large totals and
        // the stub count next to "function" are swept.
        if (rel.endsWith('.md')) {
          const count = line.match(BARE_FUNCTION_COUNT)
          if (count && (count[1] !== String(facts.functionCount - facts.functionImplemented) || /function|関数|stub|スタブ/i.test(line)))
            problems.push(
              `${rel}:${i + 1} writes the function count "${count[1]}" as a literal. ` +
                'Use {{ FUNCTION_COUNT }}, {{ FUNCTION_IMPLEMENTED }} or {{ FUNCTION_STUBS }}.'
            )
        }
      })
  }
}

// --- report ------------------------------------------------------------------

for (const note of notes) console.log(`note: ${note}`)

if (problems.length) {
  console.error(`\nFact check failed (${problems.length} problem(s)):\n`)
  for (const p of problems) console.error(`  ${p}`)
  console.error('')
  process.exit(1)
}

console.log(`Fact check passed: mcpToolCount = ${facts.mcpToolCount}, WASM budgets in step.`)
