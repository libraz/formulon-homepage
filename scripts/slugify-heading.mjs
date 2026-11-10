/**
 * Heading-to-anchor slug shared by the rendered pages (`markdown.anchor.slugify`) and the
 * search index, so a search hit links to the id the page carries. An explicit `{#id}` suffix
 * wins over the slug, as it does in the rendered page.
 */

const RE_SPECIAL = /[\s~`!@#$%^&*()\-_+=[\]{}|\\;:"'“”‘’<>,.?/]+/g
const RE_COMBINING = /[\u0300-\u036f]/g
const RE_EXPLICIT_ID = /\s*\{#([^}\s]+)\}\s*$/

/** Split a heading's raw text into its text and its explicit `{#id}`, when it has one. */
export function splitExplicitId(value) {
  const matched = value.match(RE_EXPLICIT_ID)
  return matched
    ? { text: value.slice(0, matched.index).trim(), id: matched[1] }
    : { text: value.trim(), id: null }
}

/**
 * Slug of a heading's rendered text. The VitePress default, recomposed to NFC at the end so a
 * voiced kana (`ド`) stays one character and matches a link written as typed.
 */
export function slugifyText(value) {
  return value
    .normalize('NFKD')
    .replace(RE_COMBINING, '')
    .replace(RE_SPECIAL, '-')
    .replace(/-{2,}/g, '-')
    .replace(/^-+|-+$/g, '')
    .replace(/^(\d)/, '_$1')
    .toLowerCase()
    .normalize('NFC')
}

/** Slug of a heading's Markdown source: inline markup is reduced to its text first. */
export function slugifyHeading(value) {
  return slugifyText(
    value
      // Code spans first: their angle brackets are text, not markup to drop.
      .replace(/`([^`]+)`/g, (_, code) => code.replace(/[<>]/g, ' '))
      .replace(/<[^>]*>/g, '')
      .replace(/\*\*([^*]+)\*\*/g, '$1')
      .replace(/\[([^\]]+)\]\([^)]*\)/g, '$1')
      .trim()
  )
}
