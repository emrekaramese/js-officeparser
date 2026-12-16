import type { Cell } from '../../api/types'
import { HELD } from '../../core/budget'
import { detach } from '../../core/strings'

// Number formats of spreadsheet cells (spec §8.1, §8.4): the kind of value a cell's format shows, and the value and
// text a cell's number is written as. Shared by the spreadsheet formats.

export type NumFmtKind = 'number' | 'percent' | 'date' | 'time' | 'duration'

/**
 * What a number format shows: the kind of value and, for a percentage, its decimals (0 for any other kind); for a
 * number whose format has one, the pattern its text is written by (XP-3).
 */
export interface NumFmt {
  readonly kind: NumFmtKind
  readonly decimals: number
  readonly pattern?: NumPattern
}

const NUMBER: NumFmt = Object.freeze({ kind: 'number', decimals: 0 })
const DATE: NumFmt = Object.freeze({ kind: 'date', decimals: 0 })
const TIME: NumFmt = Object.freeze({ kind: 'time', decimals: 0 })
const DURATION: NumFmt = Object.freeze({ kind: 'duration', decimals: 0 })

/** The most decimals a percentage format is given, and that a pattern section holds. */
const MAX_DECIMALS = 30

/** PERCENT[d]: a percentage with d decimals. */
const PERCENT: readonly NumFmt[] = Array.from(
  { length: MAX_DECIMALS + 1 },
  (_, decimals): NumFmt => Object.freeze({ kind: 'percent', decimals }),
)

/** A percentage with `decimals` (0 to MAX_DECIMALS) decimals. */
function percent(decimals: number): NumFmt {
  return PERCENT[decimals] as NumFmt
}

/** A section of a number format code as patternText writes it: the digits, with fixed text on either side. */
export interface NumSection {
  readonly prefix: string
  readonly suffix: string
  /** The integer placeholders from left to right: '0' or '#' ('?' is stored as '#'); '' when the section has none. */
  readonly integer: string
  readonly decimals: number
  readonly grouping: boolean
  /** False for a section without a digit placeholder. */
  readonly digits: boolean
}

/** The sections of a number format code for positive numbers, negative numbers and zero (see parsePattern). */
export interface NumPattern {
  readonly positive: NumSection
  readonly negative: NumSection | undefined
  readonly zero: NumSection | undefined
}

/** The most characters of fixed text a pattern section holds on either side of its digits. */
export const MAX_AFFIX = 64
/** The most integer placeholders a pattern section holds. */
export const MAX_PLACEHOLDERS = 64
/**
 * The most patterns the custom formats of one styles part are given. Excel writes some 250 custom formats at most; a
 * format past them shows the plain number, which loses nothing, so no warning is given.
 */
export const MAX_PATTERNS = 512

/** The patterns that the custom formats of a styles part may still be given; see classifyNumFmt. */
export interface PatternBudget {
  left: number
}

/** A budget of MAX_PATTERNS patterns, for the custom formats of one styles part. */
export function patternBudget(): PatternBudget {
  return { left: MAX_PATTERNS }
}

/** What a reader holding `pattern` is charged for it: HELD.numberPattern, plus 2 per UTF-16 code unit of its texts. */
export function patternBytes(pattern: NumPattern): number {
  let units = 0
  for (const s of [pattern.positive, pattern.negative, pattern.zero])
    if (s !== undefined) units += s.prefix.length + s.suffix.length + s.integer.length
  return HELD.numberPattern + 2 * units
}

/**
 * XP-3: the pattern of a number format code, the part of a format that patternText writes; undefined when the code
 * uses anything else. The code has at most four sections, split at each ';' outside quoted text, escapes and
 * brackets: for positive numbers, for negative numbers, for zero and for text. The text section is not read. Each
 * section is read from left to right:
 * - `"…"` (an unclosed quote runs to the end of the code), `\x`, `[$text-id]` and `[$text]` (a currency), a space,
 *   `$ - + / ( ) : ! ^ & ' ~ { } < > =` and every character from U+0080 up are fixed text;
 * - `_x` and `*x` (alignment and fill), `[$-id]`, other brackets (colors) and a last `\`, `_` or `*` give nothing;
 * - `0`, `#` and `?` are digit placeholders, a ',' between two integer placeholders groups thousands, and a '.' starts
 *   the decimals, which are '0's only.
 * Anything else has no pattern: a bracket that starts with `<`, `>`, `=`, `DBNum` or `NatNum` (any case), an unclosed
 * bracket, any other ',' (it scales the number), a second '.', a '.' with no decimal after it (Excel writes the point),
 * '#' or '?' among the decimals, a second group of placeholders (after fixed text or an item that gives nothing that
 * follows placeholders: `0 0` and `0_)0`), a fifth section, and every other character (`%`, `@`, `E`, letters, the
 * digits 1 to 9). The fixed text before the placeholders is the prefix, the text after them the suffix; each is at
 * most MAX_AFFIX characters, the integer placeholders at most MAX_PLACEHOLDERS and the decimals at most MAX_DECIMALS.
 * The pattern and its sections are frozen, their texts detached from the code.
 */
export function parsePattern(code: string): NumPattern | undefined {
  const sections: NumSection[] = []
  let end = -1 // the ';' that ends the last section read, or code.length
  do {
    const read = readSection(code, end + 1)
    if (read === undefined) return undefined
    sections.push(read[0])
    end = read[1]
  } while (end < code.length && sections.length < 3)
  // The text section is skipped up to the end of the code or a fifth section.
  if (end < code.length) {
    let i = end + 1
    while (i < code.length && code[i] !== ';') i = tokenEnd(code, i)
    if (i !== code.length) return undefined
  }
  const [positive, negative, zero] = sections as [NumSection, NumSection?, NumSection?]
  return Object.freeze({ positive, negative, zero })
}

/** The index after the token at `i`: a quoted text, an escape, a bracket (Infinity when unclosed) or one character. */
function tokenEnd(code: string, i: number): number {
  const c = code[i]
  if (c === '"') {
    const close = code.indexOf('"', i + 1)
    return close < 0 ? code.length : close + 1
  }
  // The character after it is a whole character: a surrogate pair is two code units.
  if (c === '\\' || c === '_' || c === '*')
    return Math.min(i + ((code.codePointAt(i + 1) ?? 0) > 0xffff ? 3 : 2), code.length)
  if (c === '[') {
    const close = code.indexOf(']', i + 1)
    return close < 0 ? Number.POSITIVE_INFINITY : close + 1
  }
  return i + 1
}

// Where a section's reader is: before its placeholders, in the integer ones, in the decimals, or after them.
const BEFORE = 0
const INTEGER = 1
const DECIMALS = 2
const AFTER = 3

/** The section of `code` that starts at `from`, and the index of the ';' that ends it or code.length (parsePattern). */
function readSection(code: string, from: number): readonly [NumSection, number] | undefined {
  let prefix = ''
  let suffix = ''
  let integer = ''
  let decimals = 0
  let grouping = false
  let state = BEFORE
  let i = from
  while (i < code.length && code[i] !== ';') {
    const c = code[i] as string
    const end = tokenEnd(code, i)
    if (end > code.length) return undefined // an unclosed bracket
    let text: string | undefined // the fixed text of the token; undefined for a placeholder, ',' or '.'
    if (c === '"') {
      const close = code.indexOf('"', i + 1)
      text = close < 0 ? code.slice(i + 1) : code.slice(i + 1, close)
    } else if (c === '\\') text = code.slice(i + 1, end)
    else if (c === '_' || c === '*') text = ''
    else if (c === '[') {
      text = bracketText(code.slice(i + 1, end - 1))
      if (text === undefined) return undefined
    } else if (c === '0' || c === '#' || c === '?') {
      if (state === DECIMALS && c === '0' && decimals < MAX_DECIMALS) decimals++
      // Else: '#' or '?' among the decimals, a decimal past MAX_DECIMALS, a second group, or too many placeholders.
      else if (state > INTEGER || integer.length === MAX_PLACEHOLDERS) return undefined
      else {
        integer += c === '0' ? '0' : '#'
        state = INTEGER
      }
    } else if (c === ',') {
      const next = code[i + 1]
      if (state !== INTEGER || (next !== '0' && next !== '#' && next !== '?')) return undefined
      grouping = true
    } else if (c === '.') {
      if (state > INTEGER) return undefined
      state = DECIMALS
    } else if (" $-+/():!^&'~{}<>=".includes(c) || c.charCodeAt(0) >= 0x80) text = c
    else return undefined
    if (text !== undefined) {
      if (state === DECIMALS && decimals === 0) return undefined
      if (state === BEFORE) prefix += text
      else {
        state = AFTER
        suffix += text
      }
      if (prefix.length > MAX_AFFIX || suffix.length > MAX_AFFIX) return undefined
    }
    i = end
  }
  if (state === DECIMALS && decimals === 0) return undefined
  const section: NumSection = Object.freeze({
    prefix: detach(prefix),
    suffix: detach(suffix),
    integer: detach(integer),
    decimals,
    grouping,
    digits: integer !== '' || decimals > 0,
  })
  return [section, i]
}

/**
 * The fixed text of the bracket whose content is `s`: the currency text of `[$text-id]` or `[$text]`, '' for `[$-id]`
 * and other brackets; undefined for a condition or a numeral system.
 */
function bracketText(s: string): string | undefined {
  if (s.startsWith('$')) {
    const dash = s.indexOf('-')
    return s.slice(1, dash < 0 ? s.length : dash)
  }
  return /^([<>=]|dbnum|natnum)/i.test(s) ? undefined : ''
}

/** The hyphen-minus, minus signs and dashes a section may write its sign with: '-', U+2012 to U+2015, U+2212, U+FE63 and
 * U+FF0D (Plan 16 decision 22). Others, such as the hyphen U+2010 or the superscript minus U+207B, are text. */
const DASH = /[-\u2012-\u2015\u2212\uFE63\uFF0D]/
/**
 * CR or DR, in any case, as a word: no letter, combining mark (part of the letter before it) or digit right before or
 * after it.
 */
const CREDIT_OR_DEBIT = /(?<![\p{L}\p{M}\p{N}])(?:cr|dr)(?![\p{L}\p{M}\p{N}])/iu

/**
 * Whether a negative section writes the number's sign itself (Plan 16 decisions 22 and 27): one of the characters of
 * DASH in its fixed text, parentheses that enclose the number, or CR or DR as a word. Alignment, fill and locale items
 * (`_-`, `*-`, `[$-409]`) are not part of the fixed text.
 */
function showsSign(s: NumSection): boolean {
  const { prefix, suffix } = s
  return (
    DASH.test(prefix) ||
    DASH.test(suffix) ||
    enclosesNumber(prefix, suffix) ||
    CREDIT_OR_DEBIT.test(prefix) ||
    CREDIT_OR_DEBIT.test(suffix)
  )
}

/**
 * Whether the parentheses of a section enclose its number: the text before the digits leaves a '(' open (no ')' after
 * it closes it there), and the text after them has a ')' that no '(' before it in that text opens. Text in
 * parentheses on either side, as in `"(USD) "0" (approx.)"`, does not.
 */
function enclosesNumber(prefix: string, suffix: string): boolean {
  let open = 0
  for (const c of prefix) {
    if (c === '(') open++
    else if (c === ')' && open > 0) open--
  }
  if (open === 0) return false
  open = 0
  for (const c of suffix) {
    if (c === '(') open++
    else if (c === ')') {
      if (open === 0) return true
      open--
    }
  }
  return false
}

/**
 * XP-3: the text of `n` by its section of `pattern`; undefined when the plain number is to be written instead: for a
 * number that is not finite or whose absolute value is 1e15 or more, for a section without placeholders, and for a
 * text without a digit. A negative number takes the negative section, or the positive one after a '-'; a negative
 * section that does not write the sign itself (showsSign) is written after a '-' too, since Excel shows the sign
 * there only by a color, if at all, and the text has no color (Plan 16 decisions 20 and 22). Zero takes the zero
 * section, or the positive one. The number is rounded half away from zero on its 15 significant digits (fixedDecimal)
 * to the section's decimals. The integer digits are written after a '0' for each '0' placeholder they leave free on
 * the left (a 0 integer part has no digit of its own), grouped in threes with ',' when the section groups; the
 * decimals follow a '.'.
 */
export function patternText(n: number, pattern: NumPattern): string | undefined {
  if (!(Math.abs(n) < 1e15)) return undefined
  let section = pattern.positive
  let sign = ''
  if (n < 0) {
    const negative = pattern.negative
    if (negative === undefined || !showsSign(negative)) sign = '-'
    if (negative !== undefined) section = negative
  } else if (n === 0) section = pattern.zero ?? section
  if (!section.digits) return undefined
  const { integer, decimals } = section
  const fixed = fixedDecimal(Number(Math.abs(n).toPrecision(15)), decimals)
  const whole = decimals > 0 ? fixed.slice(0, -decimals - 1) : fixed
  let digits = whole === '0' ? '' : whole
  for (let i = integer.length - digits.length - 1; i >= 0; i--) if (integer[i] === '0') digits = `0${digits}`
  if (section.grouping) digits = digits.replace(/\B(?=(\d{3})+$)/g, ',')
  const text = decimals > 0 ? digits + fixed.slice(-decimals - 1) : digits
  return text === '' ? undefined : sign + section.prefix + text + section.suffix
}

/** The format of a cell whose style is unknown: General. */
export const GENERAL: NumFmt = NUMBER

/** A number written by the pattern of `code`, a code that has one. */
function patterned(code: string): NumFmt {
  return Object.freeze({ kind: 'number', decimals: 0, pattern: parsePattern(code) as NumPattern })
}

/**
 * The built-in formats (ECMA-376 Part 1 §18.8.30) by id, from rows of a format and its ids; [first, last] is an
 * inclusive range. 1–4 have the patterns of their codes; the currency and accounting formats (5–8, 37–44) show the
 * currency of the reader's locale, which the file does not say, and have none. 32 and 33 are times in every CJK
 * locale; 34, 35, 55 and 56 are dates in some locales and times in others, and count as dates. The Thai ids (59–81)
 * take the kind of their ECMA-376 counterparts. 23–26, 63–66 and the ids from 82 up are not in the table.
 */
const BUILT_IN: ReadonlyMap<number, NumFmt> = table([
  [NUMBER, 0, [5, 8], [11, 13], [37, 44], 48, 49, [59, 62], 69, 70],
  [patterned('0'), 1],
  [patterned('0.00'), 2],
  [patterned('#,##0'), 3],
  [patterned('#,##0.00'), 4],
  [percent(0), 9, 67],
  [percent(2), 10, 68],
  [DATE, [14, 17], 22, [27, 31], [34, 36], [50, 58], [71, 74], 77, 81],
  [TIME, [18, 21], 32, 33, 45, 47, 75, 76, 78, 80],
  [DURATION, 46, 79],
])

function table(
  rows: ReadonlyArray<readonly [NumFmt, ...Array<number | readonly [number, number]>]>,
): ReadonlyMap<number, NumFmt> {
  const map = new Map<number, NumFmt>()
  for (const [fmt, ...ids] of rows) {
    for (const id of ids) {
      const [first, last] = typeof id === 'number' ? [id, id] : id
      for (let i = first; i <= last; i++) map.set(i, fmt)
    }
  }
  return map
}

/**
 * XLSX-04…06: the format of a cell by its format id and the format code written for it. A code written for the id
 * decides (see scanCode), whatever the id: writers reuse the ids of the built-in table for formats of their own. An id
 * without a code is classified by the built-in table, or as a number when the table does not have it.
 *
 * XP-3: a code that makes a number and has a pattern (parsePattern) with a section that writes digits gives a new
 * frozen format with that pattern while `budget` has one left, and spends it; without a budget, or once it is spent,
 * it gives the shared number. Every other format returned is a shared frozen constant. A reader that drops a pattern
 * (an id read again) gives it back to the budget, which so bounds the patterns held.
 */
export function classifyNumFmt(id: number, code: string | undefined, budget?: PatternBudget): NumFmt {
  if (code === undefined) return BUILT_IN.get(id) ?? NUMBER
  const fmt = scanCode(code)
  if (fmt.kind !== 'number' || budget === undefined || budget.left <= 0) return fmt
  const pattern = parsePattern(code)
  // A pattern none of whose sections writes digits would never be used.
  if (pattern === undefined || !(pattern.positive.digits || pattern.negative?.digits || pattern.zero?.digits))
    return fmt
  budget.left--
  return Object.freeze({ kind: 'number', decimals: 0, pattern })
}

/**
 * The format of a custom format code, in one pass over its first section: the text up to the first ';' outside quoted
 * text and escapes. Quoted text ("…"), the escapes (`\x`, `_x`, `*x`) and [..] groups are skipped; a [..] group whose
 * text is h+, m+ or s+ (ignoring case) is elapsed time and makes the format a duration. An unclosed quote runs to the
 * end of the code; an unclosed group ends the section. What is left, the bare text, is read by bareFormat.
 */
function scanCode(code: string): NumFmt {
  let bare = ''
  let run = 0 // where the current run of bare text starts
  let i = 0
  while (i < code.length) {
    const c = code[i]
    if (c === ';') break
    let next: number // the index after the skipped text
    if (c === '"') {
      const close = code.indexOf('"', i + 1)
      next = close < 0 ? code.length : close + 1
    } else if (c === '\\' || c === '_' || c === '*') {
      next = Math.min(i + 2, code.length)
    } else if (c === '[') {
      let close = i + 1
      while (close < code.length && code[close] !== ']' && code[close] !== ';') close++
      if (code[close] !== ']') break
      if (isElapsed(code, i + 1, close)) return DURATION
      next = close + 1
    } else {
      i++
      continue
    }
    bare += code.slice(run, i)
    i = run = next
  }
  return bareFormat((bare + code.slice(run, i)).toLowerCase())
}

/** Whether code[from, to) is h+, m+ or s+, ignoring case. */
function isElapsed(code: string, from: number, to: number): boolean {
  const unit = code[from]?.toLowerCase()
  if (unit !== 'h' && unit !== 'm' && unit !== 's') return false
  for (let i = from + 1; i < to; i++) if (code[i]?.toLowerCase() !== unit) return false
  return true
}

/**
 * The format of the bare text of a code's first section, lowercased. `general`, `am/pm` and `a/p` are left out. A '%'
 * makes it a percentage, with as many decimals (at most MAX_DECIMALS) as there are '0', '#' and '?' right after the
 * first '.'. Otherwise an 'e' followed by '+' or '-' is scientific notation and left out; then `y`, `d`, `e`, `g` or `b`
 * makes it a date, else `h` or `s` a time, else `m` a date (a month); anything else is a number.
 */
function bareFormat(s: string): NumFmt {
  let isPercent = false
  let isDate = false
  let isTime = false
  let isMonth = false
  let decimals = -1 // -1 until the first '.'
  for (let i = 0; i < s.length; i++) {
    switch (s[i]) {
      case 'g':
        if (s.startsWith('general', i)) i += 6
        else isDate = true
        break
      case 'a':
        if (s.startsWith('am/pm', i)) i += 4
        else if (s.startsWith('a/p', i)) i += 2
        break
      case '%':
        isPercent = true
        break
      case '.':
        if (decimals < 0) {
          decimals = 0
          while (decimals < MAX_DECIMALS && isDigitPlaceholder(s[i + 1 + decimals])) decimals++
        }
        break
      case 'e':
        if (s[i + 1] !== '+' && s[i + 1] !== '-') isDate = true
        break
      case 'y':
      case 'd':
      case 'b':
        isDate = true
        break
      case 'h':
      case 's':
        isTime = true
        break
      case 'm':
        isMonth = true
        break
    }
  }
  if (isPercent) return percent(Math.max(decimals, 0))
  if (isDate) return DATE
  if (isTime) return TIME
  return isMonth ? DATE : NUMBER
}

function isDigitPlaceholder(c: string | undefined): boolean {
  return c === '0' || c === '#' || c === '?'
}

// Seconds and milliseconds in a day.
const DAY_SECONDS = 86_400
const DAY_MS = 86_400_000

/**
 * XLSX-30: a serial date (days since the start of the workbook's date system, the fraction a time of day) as ISO text;
 * undefined when out of range (the caller keeps the number). Rounded to the second. `time` gives `HH:mm:ss`; `date`
 * gives `YYYY-MM-DD`, with `THH:mm:ss` when the time is not midnight. The 1900 system starts at serial 1 (1900-01-01)
 * and has Lotus 1-2-3's 1900-02-29 at 60; the 1904 system starts at serial 0 (1904-01-01). Both end at 9999-12-31.
 */
export function serialToIso(serial: number, date1904: boolean, kind: 'date' | 'time'): string | undefined {
  // The first serial out of range is 10000-01-01; the bound also keeps a huge serial from overflowing a Date.
  if (!Number.isFinite(serial) || serial < 0 || serial >= (date1904 ? 2_957_004 : 2_958_466)) return undefined
  // Rounding to the second may carry into the next day: 45292.999999999 is 2024-01-02.
  const total = Math.round(serial * DAY_SECONDS)
  const day = Math.floor(total / DAY_SECONDS)
  const sec = total - day * DAY_SECONDS
  const time = `${pad2(Math.floor(sec / 3600))}:${pad2(Math.floor(sec / 60) % 60)}:${pad2(sec % 60)}`
  if (kind === 'time') return time
  let date: string | undefined
  if (date1904) date = isoDate(Date.UTC(1904, 0, 1) + day * DAY_MS)
  else if (day === 0) return undefined
  else if (day === 60) date = '1900-02-29'
  else date = isoDate(Date.UTC(1899, 11, day < 60 ? 31 : 30) + day * DAY_MS)
  if (date === undefined) return undefined
  return sec === 0 ? date : `${date}T${time}`
}

/** `YYYY-MM-DD` of a UTC time in milliseconds; undefined after the year 9999. */
function isoDate(ms: number): string | undefined {
  const d = new Date(ms)
  const year = d.getUTCFullYear()
  return year > 9999 ? undefined : `${year}-${pad2(d.getUTCMonth() + 1)}-${pad2(d.getUTCDate())}`
}

function pad2(n: number): string {
  return String(n).padStart(2, '0')
}

/**
 * XLSX-28: the shortest text that reads back as `n` rounded to 15 significant digits. `n` itself when that rounding
 * overflows to infinity (near Number.MAX_VALUE).
 */
export function numberText(n: number): string {
  const r = Number(n.toPrecision(15))
  return Number.isFinite(r) ? String(r) : String(n)
}

/**
 * XLSX-31: `n` as a percentage with `decimals` decimals: `n × 100` rounded to 15 significant digits, then to `decimals`
 * decimals with halves away from zero (fixedDecimal), and '%'. numberText(n) when `n × 100` overflows to infinity.
 */
export function percentText(n: number, decimals: number): string {
  const p = Number((n * 100).toPrecision(15))
  return Number.isFinite(p) ? `${fixedDecimal(p, decimals)}%` : numberText(n)
}

/**
 * `p` (finite, already rounded to 15 significant digits) with `decimals` (0–30) decimals, rounded half away from
 * zero on its decimal digits: toFixed rounds the binary value, which is below the decimal one for a number such as
 * 20.005. The digits come from toExponential(14), which gives the 15 significant digits exactly.
 */
function fixedDecimal(p: number, decimals: number): string {
  if (p === 0 || Math.abs(p) >= 1e21) return p.toFixed(decimals)
  const [mantissa, exponent] = Math.abs(p).toExponential(14).split('e') as [string, string]
  const digits = mantissa.replace('.', '') // 15 digits
  const keep = Number(exponent) + 1 + decimals // how many of them the result keeps
  let kept = ''
  if (keep >= 15) kept = digits + '0'.repeat(keep - 15)
  else if (keep >= 0) {
    kept = digits.slice(0, keep)
    if (digits.charCodeAt(keep) >= 0x35) kept = increment(kept) // the first dropped digit is 5 or more
  }
  kept = kept.padStart(decimals + 1, '0')
  const whole = kept.slice(0, kept.length - decimals)
  return `${p < 0 ? '-' : ''}${whole}${decimals > 0 ? `.${kept.slice(-decimals)}` : ''}`
}

/** The decimal digits `d` plus one: '199' → '200', '99' → '100', '' → '1'. */
function increment(d: string): string {
  let i = d.length - 1
  while (i >= 0 && d[i] === '9') i--
  if (i < 0) return `1${'0'.repeat(d.length)}`
  return d.slice(0, i) + String.fromCharCode(d.charCodeAt(i) + 1) + '0'.repeat(d.length - 1 - i)
}

/**
 * XLSX-22, -28, -30, -31, -32 together: the value of a cell's number for `rows` and its text form. A date or time is
 * its ISO text (both value and text), or the number when out of range; a percentage is the number with its percent
 * text; a number is the number with the text of its pattern (patternText) when it has a pattern that writes it; any
 * other number, and a duration, is the number with its text.
 */
export function numberCell(
  n: number,
  fmt: NumFmt,
  date1904: boolean,
): { readonly value: Cell; readonly display: string } {
  if (fmt.kind === 'date' || fmt.kind === 'time') {
    const iso = serialToIso(n, date1904, fmt.kind)
    if (iso !== undefined) return { value: iso, display: iso }
  } else if (fmt.kind === 'percent') {
    return { value: n, display: percentText(n, fmt.decimals) }
  } else if (fmt.kind === 'number' && fmt.pattern !== undefined) {
    const text = patternText(n, fmt.pattern)
    if (text !== undefined) return { value: n, display: text }
  }
  return { value: n, display: numberText(n) }
}
