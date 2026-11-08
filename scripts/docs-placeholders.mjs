// Numbers that appear on several pages are written as `{{ NAME }}` and expanded from
// src/data/facts.json while a page is rendered, code fences included. The expansion
// runs on the raw Markdown source, before Vue sees it, so a placeholder also works
// inside a component prop. Frontmatter is read before rendering and cannot use one.
import { readFileSync } from 'node:fs'
import { dirname, join, resolve } from 'node:path'
import { fileURLToPath } from 'node:url'

const root = resolve(dirname(fileURLToPath(import.meta.url)), '..')

export const factsPath = join(root, 'src/data/facts.json')

/** Placeholder name to value, derived from facts.json. */
export function docsPlaceholders(facts = JSON.parse(readFileSync(factsPath, 'utf-8'))) {
  return {
    DOCS_VERSION: facts.docsVersion,
    FUNCTION_COUNT: String(facts.functionCount),
    FUNCTION_IMPLEMENTED: String(facts.functionImplemented),
    FUNCTION_ENV_BOUND: String(facts.functionEnvironmentBound),
    FUNCTION_STUBS: String(facts.functionCount - facts.functionImplemented)
  }
}

const PLACEHOLDER = /\{\{\s*([A-Z][A-Z_]*)\s*\}\}/g

/** Expands the known placeholders in `text`; any other `{{ ... }}` is left for Vue. */
export function expandPlaceholders(text, values = docsPlaceholders()) {
  return text.replace(PLACEHOLDER, (whole, name) => values[name] ?? whole)
}
