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
