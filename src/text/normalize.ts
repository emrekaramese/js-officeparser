import { detach, StringJoiner } from '../core/strings'

const TAB = 0x09
const LF = 0x0a
const VT = 0x0b
const FF = 0x0c
const CR = 0x0d
const SPACE = 0x20
const NBSP = 0xa0

/**
 * Whether the UTF-16 code unit `c` is a blank: tab, vertical tab, form feed or a Unicode space separator (\p{Zs}:
 * U+0020, NBSP, U+1680, U+2000–U+200A, U+202F, U+205F, U+3000). `\n` is not a blank.
 */
function isBlank(c: number): boolean {
  return (
    c === SPACE ||
    c === TAB ||
    c === VT ||
    c === FF ||
    c === NBSP ||
    c === 0x1680 ||
    (c >= 0x2000 && c <= 0x200a) ||
    c === 0x202f ||
    c === 0x205f ||
    c === 0x3000
  )
}

/**
 * Whether the UTF-16 code unit `c` is deleted: NUL, soft hyphen (U+00AD), zero-width space (U+200B), word joiner
 * (U+2060) or the zero-width no-break space / BOM (U+FEFF). ZWNJ (U+200C) and ZWJ (U+200D) are kept: deleting them
 * breaks emoji sequences (a family emoji would become three separate people) and Persian or Indic words.
 */
function isDeleted(c: number): boolean {
  return c === 0 || c === 0xad || c === 0x200b || c === 0x2060 || c === 0xfeff
}

/** Whether the UTF-16 code unit `c` is kept as it is: not a line break, a blank or a deleted character. */
function isKept(c: number): boolean {
  // The fast path: no character from '!' to U+009F is a line break, a blank or deleted.
  if (c > SPACE && c < NBSP) return true
  return c !== LF && c !== CR && !isBlank(c) && !isDeleted(c)
}

/**
 * Applies the plain-text rules of spec §8.1 to the raw text of a block or a cell: CRLF and CR become `\n`; NUL, the
 * soft hyphen and the zero-width characters above are deleted; runs of tabs, form feeds and Unicode spaces (NBSP
 * included) become one space; each line is trimmed, then the whole text. `\n` is kept. Idempotent.
 *
 * One pass over the code units, with no regular expression: the memory used while it runs is about the size of the
 * text and of the result, however many characters it changes (spec §5.2 memory model; whole-text global replaces kept
 * a record per match, about 30 times the text for a tab-dense paragraph). The result is always a flat string that owns
 * its memory (context.md, string ownership), so the output holds memory proportional to its length, even for raw text
 * joined from many runs or a result cut from a much longer text.
 */
export function normalizeText(raw: string): string {
  return normalize(raw, false)
}

/**
 * The text line of one table row (spec §8.1): each cell is normalized and its line breaks become a space (`rows`
 * keep them), trailing empty cells are dropped, and the rest are joined with `' | '`. A row of empty cells gives ''.
 * Flat and owned like normalizeText's result (`join` returns a lone element as it is, so each element is flat).
 */
export function tableLine(cells: readonly string[]): string {
  const texts = cells.map((cell) => normalize(cell, true))
  let n = texts.length
  while (n > 0 && texts[n - 1] === '') n--
  texts.length = n
  return texts.join(' | ')
}

/**
 * normalizeText, or with `oneLine` the text of a table cell, whose line breaks (with the spaces around them, which
 * normalizing removes) become one space: what normalizing and then replacing each run of `\n` with a space gives.
 *
 * Between two kept characters, the characters in between become the line breaks among them (CRLF counting as one),
 * else one space when there is a blank among them, else nothing (only deleted characters); before the first kept
 * character and after the last they are dropped. The runs of kept characters, a lone space between two of them
 * included, are copied as slices and joined once (StringJoiner).
 */
function normalize(raw: string, oneLine: boolean): string {
  const out = new StringJoiner()
  let pieces = 0
  /** Where the current run of kept characters starts, or -1 outside one. */
  let run = -1
  /** A character has been kept: what comes before the next kept character becomes a separator. */
  let started = false
  /** Line breaks since the last kept character. */
  let breaks = 0
  /** A blank since the last kept character. */
  let blank = false
  const length = raw.length
  for (let i = 0; i < length; i++) {
    const c = raw.charCodeAt(i)
    if (isKept(c)) {
      if (run !== -1) continue
      if (started && (breaks > 0 || blank)) {
        out.append(oneLine || breaks === 0 ? ' ' : '\n'.repeat(breaks))
        pieces++
      }
      run = i
      started = true
      breaks = 0
      blank = false
      continue
    }
    // A lone space between two kept characters stays as it is, inside the run.
    if (c === SPACE && run !== -1 && i + 1 < length && isKept(raw.charCodeAt(i + 1))) continue
    if (run !== -1) {
      out.append(raw.slice(run, i))
      pieces++
      run = -1
    }
    if (c === LF) {
      breaks++
    } else if (c === CR) {
      breaks++
      if (raw.charCodeAt(i + 1) === LF) i++
    } else if (!isDeleted(c)) {
      blank = true
    }
  }
  if (run !== -1) {
    out.append(raw.slice(run))
    pieces++
  }
  const text = out.take()
  // A lone piece is a slice of `raw`, which may be a view of it or `raw` itself; anything joined is a new flat string.
  return pieces === 1 ? detach(text) : text
}
