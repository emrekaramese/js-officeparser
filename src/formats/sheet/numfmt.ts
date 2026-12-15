import type { Cell } from '../../api/types'

// Number formats of spreadsheet cells (spec §8.1, §8.4): the kind of value a cell's format shows, and the value and
// text a cell's number is written as. Shared by the spreadsheet formats.

export type NumFmtKind = 'number' | 'percent' | 'date' | 'time' | 'duration'

/** What a number format shows: the kind of value and, for a percentage, its decimals (0 for any other kind). */
export interface NumFmt {
  readonly kind: NumFmtKind
  readonly decimals: number
}

const NUMBER: NumFmt = Object.freeze({ kind: 'number', decimals: 0 })
const DATE: NumFmt = Object.freeze({ kind: 'date', decimals: 0 })
const TIME: NumFmt = Object.freeze({ kind: 'time', decimals: 0 })
const DURATION: NumFmt = Object.freeze({ kind: 'duration', decimals: 0 })

/** The most decimals a percentage format is given. */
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

/** The format of a cell whose style is unknown: General. */
export const GENERAL: NumFmt = NUMBER

/**
 * The built-in formats (ECMA-376 Part 1 §18.8.30) by id, from rows of a format and its ids; [first, last] is an
 * inclusive range. 32 and 33 are times in every CJK locale; 34, 35, 55 and 56 are dates in some locales and times in
 * others, and count as dates. The Thai ids (59–81) take the kind of their ECMA-376 counterparts. 23–26, 63–66 and the
 * ids from 82 up are not in the table.
 */
const BUILT_IN: ReadonlyMap<number, NumFmt> = table([
  [NUMBER, [0, 8], [11, 13], [37, 44], 48, 49, [59, 62], 69, 70],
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
 * without a code is classified by the built-in table, or as a number when the table does not have it. The returned
 * formats are shared frozen constants.
 */
export function classifyNumFmt(id: number, code: string | undefined): NumFmt {
  return code === undefined ? (BUILT_IN.get(id) ?? NUMBER) : scanCode(code)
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
 * text; a number or duration is the number with its text.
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
  }
  return { value: n, display: numberText(n) }
}
