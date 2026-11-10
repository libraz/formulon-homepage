/**
 * Light English suffix stemmer for the search index.
 *
 * It only has to be deterministic: the generator and the browser apply it to both sides, so a
 * query and the text it should match meet at the same stem even where the stem is not a word.
 */

const RE_VOWEL = /[aeiouy]/
const RE_DOUBLED_TAIL = /([^aeiouylsz])\1$/

function trimVerbSuffix(word: string, suffix: string): string | null {
  if (!word.endsWith(suffix)) return null
  const stem = word.slice(0, -suffix.length)
  if (stem.length < 3 || !RE_VOWEL.test(stem)) return null
  return stem.replace(RE_DOUBLED_TAIL, '$1')
}

/** Reduce an English word to its search stem. Input is expected in lower case. */
export function stem(word: string): string {
  if (word.length <= 3) return word
  let out = word

  if (out.endsWith('ies') && out.length > 4) out = `${out.slice(0, -3)}y`
  else if (out.endsWith('sses')) out = out.slice(0, -2)
  else if (/(ch|sh|x|z|s)es$/.test(out)) out = out.slice(0, -2)
  else if (out.endsWith('s') && !/(ss|us|is)$/.test(out)) out = out.slice(0, -1)
  else {
    out = trimVerbSuffix(out, 'ing') ?? trimVerbSuffix(out, 'ed') ?? out
  }

  if (out.length > 4 && out.endsWith('e')) out = out.slice(0, -1)
  return out
}
