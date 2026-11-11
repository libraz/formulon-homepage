import { existsSync, readdirSync, readFileSync } from 'node:fs'
import { dirname, extname, join, relative, resolve } from 'node:path'
import { fileURLToPath } from 'node:url'

const root = resolve(dirname(fileURLToPath(import.meta.url)), '..')
const source = join(root, 'src')
const output = join(root, '.vitepress/dist')
const walk = (directory, suffix) =>
  readdirSync(directory, { withFileTypes: true }).flatMap((entry) => {
    const path = join(directory, entry.name)
    return entry.isDirectory() ? walk(path, suffix) : path.endsWith(suffix) ? [path] : []
  })
const pages = walk(source, '.md').map((path) => relative(source, path))
const facts = JSON.parse(readFileSync(join(source, 'data/facts.json'), 'utf8'))
const english = new Set(pages.filter((path) => !path.startsWith('ja/')))
const japanese = new Set(
  pages.filter((path) => path.startsWith('ja/')).map((path) => path.slice(3))
)
const problems = []
for (const page of english) if (!japanese.has(page)) problems.push(`Missing Japanese page: ${page}`)
for (const page of japanese) if (!english.has(page)) problems.push(`Missing English page: ${page}`)

// Every page carries its own description; a page without one falls back to the site default in
// search results and link cards.
const descriptionLength = { en: [50, 160], ja: [30, 120] }
const descriptionOf = (page) => {
  const frontmatter = readFileSync(join(source, page), 'utf8').match(/^---\n([\s\S]*?)\n---\n/)
  const line = frontmatter?.[1].match(/^description:[ \t]*(.*)$/m)
  if (!line) return null
  const value = line[1].trim()
  if (value.startsWith("'")) return value.slice(1, -1).replaceAll("''", "'")
  if (value.startsWith('"')) return value.slice(1, -1)
  return value
}
const seenDescriptions = { en: new Map(), ja: new Map() }
for (const page of pages) {
  const locale = page.startsWith('ja/') ? 'ja' : 'en'
  const description = descriptionOf(page)
  if (!description) {
    problems.push(`Missing description: ${page}`)
    continue
  }
  const [min, max] = descriptionLength[locale]
  if (description.length < min || description.length > max)
    problems.push(`Description length ${description.length} outside ${min}-${max}: ${page}`)
  const other = seenDescriptions[locale].get(description)
  if (other) problems.push(`Duplicate description: ${page} and ${other}`)
  else seenDescriptions[locale].set(description, page)
}

// The documented Formulon version is written once, as `{{ DOCS_VERSION }}`; a literal copy goes
// stale at the next release. Other products' versions (formulon-cell, formulon-mcp) are theirs.
const escaped = facts.docsVersion.replaceAll('.', '\\.')
const hardCodedVersion = [
  new RegExp(`(?<![\\d.])${escaped}(?![\\d.])`),
  /@libraz\/formulon(?:\/[a-z-]+)?@\d/,
  /\bformulon==\d/,
  /\bformulon-\d+\.\d+\.\d+/,
  /libraz\/formulon\/releases\/download\/v\d/,
  /\bgit checkout v\d/
]
for (const page of pages) {
  readFileSync(join(source, page), 'utf8')
    .split('\n')
    .forEach((line, index) => {
      const hit = hardCodedVersion.find((pattern) => pattern.test(line))
      if (hit) problems.push(`Hard-coded version in ${page}:${index + 1}; write {{ DOCS_VERSION }}.`)
    })
}

// Executable fences carry one marker: `run`, `run:node-server` or `no-run`. The pages about other
// packages (cell, mcp) and the contributor pages (development) are exempt. Both languages carry the same markers in the same order, because the runner
// executes every page under src.
const EXECUTABLE = new Set(['js', 'mjs', 'ts', 'tsx', 'jsx', 'vue', 'html', 'python', 'py'])
const MARKERS = new Set(['run', 'run:node-server', 'no-run'])
const markersOf = (page) => {
  const found = []
  let fence = null
  readFileSync(join(source, page), 'utf8')
    .split('\n')
    .forEach((line, index) => {
      const open = /^(`{3,}|~{3,})(\S*)(?:[ \t]+(\S+))?/.exec(line)
      if (fence) {
        if (line.startsWith(fence)) fence = null
        return
      }
      if (!open) return
      fence = open[1]
      if (!EXECUTABLE.has(open[2])) return
      if (!MARKERS.has(open[3] ?? '')) {
        problems.push(`Fence without a run marker in ${page}:${index + 1} (run, run:node-server or no-run).`)
        return
      }
      found.push(`${open[2]} ${open[3]}`)
    })
  return found
}
for (const page of english) {
  if (/^(cell|mcp|development)\//.test(page)) continue
  const en = markersOf(page)
  const ja = japanese.has(page) ? markersOf(`ja/${page}`) : en
  if (en.join('|') !== ja.join('|'))
    problems.push(`Run markers differ between ${page} and ja/${page}: [${en}] against [${ja}].`)
}

if (!existsSync(output))
  throw new Error('Build the site before checking its rendered routes and anchors.')
const documents = new Map(walk(output, '.html').map((path) => [path, readFileSync(path, 'utf8')]))
const ids = new Map(
  [...documents].map(([path, html]) => [
    path,
    new Set([...html.matchAll(/\bid="([^"]+)"/g)].map((match) => match[1]))
  ])
)
const decode = (text) =>
  text.replaceAll('&amp;', '&').replaceAll('&#39;', "'").replaceAll('&quot;', '"')
let links = 0
for (const [path, html] of documents) {
  const pageUrl = new URL(relative(output, path), 'https://docs.invalid/')
  for (const match of html.matchAll(/\bhref="([^"]+)"/g)) {
    const href = decode(match[1])
    if (/^(?:[a-z][a-z0-9+.-]*:|\/\/)/i.test(href)) continue
    const target = new URL(href, pageUrl)
    let destination = join(output, decodeURIComponent(target.pathname))
    if (target.pathname.endsWith('/')) destination = join(destination, 'index.html')
    else if (!extname(destination)) destination += '.html'
    links += 1
    if (!existsSync(destination)) {
      problems.push(`${relative(output, path)}: missing target ${href}`)
    } else if (
      target.hash &&
      documents.has(destination) &&
      !ids.get(destination).has(decodeURIComponent(target.hash.slice(1)))
    ) {
      problems.push(`${relative(output, path)}: missing anchor ${href}`)
    }
  }
}
for (const page of pages) {
  const built = join(output, page.replace(/\.md$/, '.html'))
  if (!documents.has(built)) problems.push(`Missing rendered page: ${page}`)
}
if (problems.length) {
  console.error([...new Set(problems)].join('\n'))
  process.exitCode = 1
} else
  console.log(
    `Docs check passed: ${english.size} English / ${japanese.size} Japanese pages, ${documents.size} HTML routes, ${links} local links and anchors.`
  )
