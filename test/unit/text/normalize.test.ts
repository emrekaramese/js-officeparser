import fc from 'fast-check'
import { normalizeText, tableLine } from '../../../src/text/normalize.ts'

// Invisible characters are named, as the formatter would write their escapes literally.
const char = (code: number): string => String.fromCharCode(code)
const NBSP = char(0xa0)
const SHY = char(0xad) // soft hyphen
const ZWSP = char(0x200b)
const WJ = char(0x2060) // word joiner
const BOM = char(0xfeff)
const EMSP = char(0x2003) // em space
const IDSP = char(0x3000) // ideographic space
const ZWNJ = char(0x200c)
const ZWJ = char(0x200d)
const LSEP = char(0x2028) // line separator

it.each([
  ['  a \t b  ', 'a b'],
  ['a\r\nb\rc', 'a\nb\nc'],
  [`x${NBSP}y`, 'x y'],
  [`co${SHY}op${ZWSP}${WJ}${BOM}`, 'coop'],
  ['a\u0000b', 'ab'],
  ['  line1  \n   line2 ', 'line1\nline2'],
  [`a${EMSP}b`, 'a b'],
  [`👨${ZWJ}👩${ZWJ}👧`, `👨${ZWJ}👩${ZWJ}👧`], // ZWJ is kept
  [`می${ZWNJ}خواهم`, `می${ZWNJ}خواهم`], // ZWNJ is kept
])('normalizeText(%j) = %j', (i, o) => expect(normalizeText(i)).toBe(o))

it.each([
  ['\n\n a \n\n\n b \n', 'a\n\n\nb'], // inner empty lines stay, outer ones go
  [`a${ZWSP} ${NBSP}\t\v\f${IDSP}b`, 'a b'], // a deleted character does not split a run of blanks
  [` ${ZWSP} \n ${SHY}\r\n`, ''],
  [`a ${LSEP} b`, `a ${LSEP} b`], // U+2028 is not a blank (the spec lists \p{Zs})
  ['already clean', 'already clean'],
])('normalizeText(%j) = %j (edges)', (i, o) => expect(normalizeText(i)).toBe(o))

it('normalizeText is idempotent', () => {
  for (const s of ['  a \t b  ', ` x \n\n  y${NBSP} `, `\r\n${ZWSP}z\r`, `p${EMSP}${EMSP}q\n \n r`])
    expect(normalizeText(normalizeText(s))).toBe(normalizeText(s))
})

it('tableLine drops trailing empties and flattens newlines', () =>
  expect(tableLine(['a', '', 'b\nc', '', ''])).toBe('a |  | b c'))

it('tableLine normalizes each cell and turns a run of newlines into one space', () => {
  expect(tableLine([` a${NBSP} b `, 'x\n\n y', ` ${ZWSP} `])).toBe('a b | x y')
  expect(tableLine(['', ' '])).toBe('')
  expect(tableLine([])).toBe('')
})

describe('the one-pass implementation equals the former regular-expression one', () => {
  // The former normalizeText and tableLine, kept as the reference oracle: four global replaces over the whole text,
  // which cost about 30 times the text in memory while they ran (a tab-dense paragraph could exhaust the heap).
  // biome-ignore lint/suspicious/noControlCharactersInRegex: NUL is deleted on purpose (spec §8.1)
  const DELETED = /[\u0000­​⁠﻿]/g
  const BLANKS = /(?! (?![\t\v\f\p{Zs}]))[\t\v\f\p{Zs}]+/gu
  const isEdge = (c: number): boolean => c === 0x20 || c === 0x0a
  const oracle = (raw: string): string => {
    const s = raw
      .replace(/\r\n?/g, '\n')
      .replace(DELETED, '')
      .replace(BLANKS, ' ')
      .replace(/ \n ?|\n /g, '\n')
    let start = 0
    let end = s.length
    while (start < end && isEdge(s.charCodeAt(start))) start++
    while (end > start && isEdge(s.charCodeAt(end - 1))) end--
    return s.slice(start, end)
  }
  const oracleLine = (cells: readonly string[]): string => {
    const texts = cells.map((cell) => oracle(cell).replace(/\n+/g, ' '))
    let n = texts.length
    while (n > 0 && texts[n - 1] === '') n--
    texts.length = n
    return texts.join(' | ')
  }

  /** Code units the rules treat specially, letters, and characters next to the special ones. */
  const SPECIAL = [
    'a',
    'b',
    'xyz',
    ' ',
    '  ',
    '\t',
    '\n',
    '\r',
    '\r\n',
    '\v',
    '\f',
    NBSP,
    SHY,
    ZWSP,
    WJ,
    BOM,
    EMSP,
    IDSP,
    ZWNJ,
    ZWJ,
    LSEP,
    ...[0x0, 0x1, 0x1f, 0x7f, 0x85, 0x9f, 0x1680, 0x180e, 0x2000, 0x200a, 0x2029, 0x202f, 0x205f].map(char),
    ...[0xd800, 0xdbff, 0xdc00, 0xdfff].map(char), // lone surrogates
    '😀',
    '𝄞',
  ]
  const piece = fc.oneof(
    { weight: 6, arbitrary: fc.constantFrom(...SPECIAL) },
    { weight: 1, arbitrary: fc.integer({ min: 0, max: 0xffff }).map(char) }, // any code unit, lone surrogates included
    { weight: 1, arbitrary: fc.integer({ min: 0, max: 0x10ffff }).map((c) => String.fromCodePoint(c)) },
  )
  const text = fc.array(piece, { maxLength: 40 }).map((pieces) => pieces.join(''))

  it('normalizeText, on random text of whitespace, controls, deleted characters and surrogates', () => {
    fc.assert(
      fc.property(text, (raw) => {
        expect(normalizeText(raw)).toBe(oracle(raw))
      }),
      { numRuns: 20_000 },
    )
  })
  it('tableLine, on random rows of such cells', () => {
    fc.assert(
      fc.property(fc.array(text, { maxLength: 6 }), (cells) => {
        expect(tableLine(cells)).toBe(oracleLine(cells))
      }),
      { numRuns: 5_000 },
    )
  })
  it('normalizeText and tableLine, for every UTF-16 code unit in runs, at the edges and next to line breaks', () => {
    for (let code = 0; code <= 0xffff; code++) {
      const c = char(code)
      const raw = `${c}a${c}${c}b ${c}\n${c}c${c}\r\n ${c}d${c}`
      expect(normalizeText(raw), `U+${code.toString(16)}`).toBe(oracle(raw))
      expect(tableLine([raw, c]), `U+${code.toString(16)}`).toBe(oracleLine([raw, c]))
    }
  })
})
