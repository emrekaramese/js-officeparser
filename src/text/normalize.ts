import { detach } from '../core/strings'

/** CRLF and lone CR line breaks. */
const CR = /\r\n?/g

/**
 * Deleted characters: NUL, soft hyphen (U+00AD), zero-width space (U+200B), word joiner (U+2060) and the zero-width
 * no-break space / BOM (U+FEFF). ZWNJ (U+200C) and ZWJ (U+200D) are kept: deleting them breaks emoji sequences
 * (a family emoji would become three separate people) and Persian or Indic words. Every character is written as a
 * `\u` escape (the formatter keeps them): a literal invisible character could be lost by an editor unnoticed.
 */
// biome-ignore lint/suspicious/noControlCharactersInRegex: NUL is deleted on purpose (spec §8.1)
const DELETED = /[\u0000\u00AD\u200B\u2060\uFEFF]/g

/**
 * A run of blanks (tab, vertical tab, form feed and every Unicode space separator, U+0020 and NBSP included), except
 * a lone U+0020, which is already what the run becomes. `\n` is not a blank.
 */
const BLANKS = /(?! (?![\t\v\f\p{Zs}]))[\t\v\f\p{Zs}]+/gu

/** A line break with the single space a collapsed run left before or after it. */
const LINE_EDGE = / \n ?|\n /g

/** One or more line breaks inside a table cell. */
const NEWLINES = /\n+/g

/** Whether the UTF-16 code unit `c` is trimmed at the ends of the text: after collapsing only ' ' and '\n' remain. */
const isEdge = (c: number): boolean => c === 0x20 || c === 0x0a

/**
 * Applies the plain-text rules of spec §8.1 to the raw text of a block or a cell: CRLF and CR become `\n`; NUL, the
 * soft hyphen and the zero-width characters above are deleted; runs of tabs, form feeds and Unicode spaces (NBSP
 * included) become one space; each line is trimmed, then the whole text. `\n` is kept. Idempotent.
 *
 * The result is always a flat string that owns its memory (context.md, string ownership), so the output holds memory
 * proportional to its length: a `replace` result can be a view of its input (deleting a long run of soft hyphens) or
 * a rope costing many times its length (measured 17x for text with a tab every few characters), and so is raw text
 * joined from many runs. One copy (`detach`) per call buys that.
 */
export function normalizeText(raw: string): string {
  const s = raw.replace(CR, '\n').replace(DELETED, '').replace(BLANKS, ' ').replace(LINE_EDGE, '\n')
  let start = 0
  let end = s.length
  while (start < end && isEdge(s.charCodeAt(start))) start++
  while (end > start && isEdge(s.charCodeAt(end - 1))) end--
  return detach(start === 0 && end === s.length ? s : s.slice(start, end))
}

/**
 * The text line of one table row (spec §8.1): each cell is normalized and its line breaks become a space (`rows`
 * keep them), trailing empty cells are dropped, and the rest are joined with `' | '`. A row of empty cells gives ''.
 * Flat and owned like normalizeText's result (`join` returns a lone element as it is, so each element is flat).
 */
export function tableLine(cells: readonly string[]): string {
  const texts = cells.map((cell) => {
    const text = normalizeText(cell)
    return text.includes('\n') ? detach(text.replace(NEWLINES, ' ')) : text
  })
  let n = texts.length
  while (n > 0 && texts[n - 1] === '') n--
  texts.length = n
  return texts.join(' | ')
}
