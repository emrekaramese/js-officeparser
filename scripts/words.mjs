// @ts-check
// The word comparisons of the oracle and of the corpus comparison: the multiset of words a text lacks against a
// reference, and the rules that take the known differences of LibreOffice's direct text and CSV export out of it
// (test/oracle/direct.test.ts, scripts/corpus-compare.mjs). Pure functions.
import { byCodeUnit } from './corpus-lib.mjs'

const WORD = /[\p{L}\p{N}][\p{L}\p{M}\p{N}]*/gu

/**
 * A list label at the start of a line, with the white space around it: a number, a letter or a Roman numeral followed
 * by `.` or `)`, or a bullet character (U+F0B7 and U+F0A7 are the Symbol and Wingdings bullets of Word).
 */
const LABEL = /^[ \t]*(?:\d{1,4}[.)]|[A-Za-z][.)]|[ivxlcdmIVXLCDM]{1,7}[.)]|[•◦▪○●■□–—‣⁃\uF0B7\uF0A7-])[ \t]+/

/** The anchor of a footnote or an endnote at the end of a word: a number or a lower-case Roman numeral. */
const ANCHOR = /(?:\d+|x{1,2}(?:ix|iv|v?i{0,3})|ix|iv|v?i{1,3}|v)$/

const LETTER = /\p{L}/u

/**
 * The words of `text`: NFC-normalized, lower-cased runs that start with a letter or a digit and go on with letters,
 * marks and digits.
 *
 * @param {string} text
 * @returns {string[]}
 */
export function words(text) {
  return text.normalize('NFC').toLowerCase().match(WORD) ?? []
}

/**
 * How many times each word occurs.
 *
 * @param {readonly string[]} list
 * @returns {Map<string, number>}
 */
function countsOf(list) {
  /** @type {Map<string, number>} */
  const counts = new Map()
  for (const w of list) counts.set(w, (counts.get(w) ?? 0) + 1)
  return counts
}

/**
 * Uses up one occurrence of `word` when one is left.
 *
 * @param {Map<string, number>} counts
 * @param {string} word
 * @returns {boolean} whether one was left
 */
function take(counts, word) {
  const n = counts.get(word) ?? 0
  if (n === 0) return false
  counts.set(word, n - 1)
  return true
}

/**
 * The words of `reference` that `native` lacks, as a multiset: both texts NFC-normalized and lower-cased, and each
 * word of `native` used up by one occurrence in `reference`. In the order of `reference`.
 *
 * @param {string} native
 * @param {string} reference
 * @returns {string[]}
 */
export function missingWords(native, reference) {
  const counts = countsOf(words(native))
  return words(reference).filter((w) => !take(counts, w))
}

/**
 * `list` with one occurrence taken out for each word of `allowed` (a multiset difference); the order is kept.
 *
 * @param {readonly string[]} list
 * @param {readonly string[]} allowed
 * @returns {string[]}
 */
export function without(list, allowed) {
  const counts = countsOf(allowed)
  return list.filter((w) => !take(counts, w))
}

/**
 * `text` without a leading byte order mark and without the list label that starts each line.
 *
 * @param {string} text
 * @returns {string}
 */
export function stripListLabels(text) {
  const body = text.startsWith('\uFEFF') ? text.slice(1) : text
  return body
    .split('\n')
    .map((line) => line.replace(LABEL, ''))
    .join('\n')
}

/**
 * `missingWords`, then once more for each word still missing without the note anchor at its end: when what is left
 * is a word, differs from the missing word and has an occurrence in `native` not yet used, that occurrence is used up
 * and the word is not missing. In the order of `reference`.
 *
 * @param {string} native
 * @param {string} reference
 * @returns {string[]}
 */
export function missingWordsLoose(native, reference) {
  const counts = countsOf(words(native))
  const missing = words(reference).filter((w) => !take(counts, w))
  return missing.filter((w) => {
    const root = w.replace(ANCHOR, '')
    return root === '' || root === w || !take(counts, root)
  })
}

/**
 * The words that hold a letter.
 *
 * @param {readonly string[]} list
 * @returns {string[]}
 */
export function lettered(list) {
  return list.filter((w) => LETTER.test(w))
}

/**
 * The words of LibreOffice's direct export that the native text lacks, once the known differences of that export are
 * taken out: list labels and note anchors, the text of tracked deletions (`deleted`, which the export keeps), and for
 * a spreadsheet the words without a letter (numbers are written as shown).
 *
 * @param {string} native
 * @param {string} direct
 * @param {{ family: 'writer' | 'calc', deleted?: string }} o
 * @returns {string[]}
 */
export function directGap(native, direct, o) {
  const gap = missingWordsLoose(`${native}\n${o.deleted ?? ''}`, stripListLabels(direct))
  return o.family === 'calc' ? lettered(gap) : gap
}

/**
 * The words that at least two of the lists hold, as a multiset: each written as many times as the second largest of
 * its counts in the lists. In code unit order.
 *
 * @param {ReadonlyArray<readonly string[]>} lists
 * @returns {string[]}
 */
export function agreed(lists) {
  /** @type {Map<string, number[]>} */
  const seen = new Map()
  for (const list of lists)
    for (const [w, n] of countsOf(list)) {
      const counts = seen.get(w)
      if (counts === undefined) seen.set(w, [n])
      else counts.push(n)
    }
  /** @type {string[]} */
  const out = []
  for (const [w, counts] of seen) {
    if (counts.length < 2) continue
    const second = /** @type {number} */ ([...counts].sort((a, b) => b - a)[1])
    for (let i = 0; i < second; i++) out.push(w)
  }
  return out.sort(byCodeUnit)
}
