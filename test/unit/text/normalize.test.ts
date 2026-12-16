import fc from 'fast-check'
import {
  CELL_SEPARATORS,
  cellLine,
  extraChars,
  hasText,
  NESTED_SEPARATOR,
  normalizeCellText,
  normalizeText,
  TextBuffer,
  type TextKind,
  tableLine,
} from '../../../src/text/normalize.ts'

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
const NEL = char(0x85) // next line
const LSEP = char(0x2028) // line separator
const PSEP = char(0x2029) // paragraph separator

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
  [`a ${LSEP} b`, 'a\nb'], // U+2028 is a line break, not a blank (D05; the spec lists \p{Zs} as blanks)
  ['already clean', 'already clean'],
])('normalizeText(%j) = %j (edges)', (i, o) => expect(normalizeText(i)).toBe(o))

describe('D05: NEL, LS and PS are line breaks', () => {
  it.each(['\u0085', '\u2028', '\u2029'])('%j', (c) => {
    expect(normalizeText(`a${c}b`)).toBe('a\nb')
    expect(normalizeText(`a ${c} b`)).toBe('a\nb')
    expect(normalizeText(`a${c}${c}b`)).toBe('a\n\nb')
    expect(normalizeText(`${c}a${c}`)).toBe('a')
    expect(tableLine([`a${c}b`, 'c'], 'tab')).toBe('a b\tc')
    const buf = new TextBuffer(100, 'block')
    buf.append(`a${c}`)
    buf.append('b')
    expect(normalizeText(buf.take())).toBe('a\nb')
  })
  it('a CR before a NEL makes two line breaks', () => {
    expect(normalizeText('a\r\u0085b')).toBe('a\n\nb')
  })
})

it('normalizeText is idempotent', () => {
  for (const s of ['  a \t b  ', ` x \n\n  y${NBSP} `, `\r\n${ZWSP}z\r`, `p${EMSP}${EMSP}q\n \n r`])
    expect(normalizeText(normalizeText(s))).toBe(normalizeText(s))
})

it('tableLine drops trailing empties and flattens newlines', () =>
  expect(tableLine(['a', '', 'b\nc', '', ''], 'tab')).toBe('a\t\tb c'))

it('tableLine normalizes each cell and turns a run of newlines into one space', () => {
  expect(tableLine([` a${NBSP} b `, 'x\n\n y', ` ${ZWSP} `], 'tab')).toBe('a b\tx y')
  expect(tableLine(['', ' '], 'tab')).toBe('')
  expect(tableLine([], 'tab')).toBe('')
})

it('names the separator of each table text format, and the fixed one of a flattened table', () => {
  expect(CELL_SEPARATORS).toEqual({ tab: '\t', pipe: ' | ', csv: ',' })
  expect(NESTED_SEPARATOR).toBe(' | ')
})
it('cellLine gives the one-line text of a cell: normalized, line breaks as one space, never a tab', () => {
  expect([cellLine(' x\ty \r\n z '), cellLine('a\tb'), cellLine('\n')]).toEqual(['x y z', 'a b', ''])
})
it('tableLine joins the cells by the format, drops trailing empty cells and escapes what the format needs', () => {
  const cells = ['a', '', 'b | c', 'd, "e"', '', '']
  expect(tableLine(cells, 'tab')).toBe('a\t\tb | c\td, "e"')
  expect(tableLine(cells, 'pipe')).toBe('a |  | b \\| c | d, "e"')
  expect(tableLine(cells, 'csv')).toBe('a,,b | c,"d, ""e"""')
})
it('tableLine keeps leading empty cells and gives an empty line for a row of empty cells, in every format', () => {
  const lines = (['tab', 'pipe', 'csv'] as const).map((f) => [
    tableLine(['', '', 'x'], f),
    tableLine(['', ' '], f),
    tableLine([], f),
  ])
  expect(lines).toEqual([
    ['\t\tx', '', ''],
    [' |  | x', '', ''],
    [',,x', '', ''],
  ])
})
// Review Focus 1
it('a cell that holds the separator of its format stays one cell: tab never, pipe escaped, csv quoted', () => {
  const cells = ['a\\', 'b|c', '\\|', '"', ',', 'x\ty']
  const plain = ['a\\', 'b|c', '\\|', '"', ',', 'x y']
  expect(tableLine(cells, 'tab')).toBe('a\\\tb|c\t\\|\t"\t,\tx y')
  expect(tableLine(cells, 'pipe')).toBe('a\\ | b\\|c | \\\\| | " | , | x y')
  expect(tableLine(cells, 'csv')).toBe('a\\,b|c,\\|,"""",",",x y')
  expect(tableLine(cells, 'tab').split('\t')).toEqual(plain)
  expect(
    tableLine(cells, 'pipe')
      .split(' | ')
      .map((cell) => cell.replaceAll('\\|', '|')),
  ).toEqual(plain)
  expect(csvCells(tableLine(cells, 'csv'))).toEqual(plain)
})
/** The fields of a CSV line (RFC 4180): a quoted field ends at a lone '"', and '""' in it is one '"'. */
function csvCells(line: string): string[] {
  const cells: string[] = []
  let i = 0
  let more = true
  while (more) {
    let cell = ''
    if (line[i] === '"') {
      for (i++; i < line.length; i++) {
        if (line[i] !== '"') cell += line[i]
        else if (line[i + 1] === '"') {
          cell += '"'
          i++
        } else {
          i++
          break
        }
      }
    } else while (i < line.length && line[i] !== ',') cell += line[i++]
    cells.push(cell)
    more = i < line.length
    i++
  }
  return cells
}
it('a line splits back into the lines of its cells in every format, empty cells at the end left out', () => {
  const cell = fc
    .array(fc.constantFrom('a', 'b', '|', ',', '"', '\\', ' ', '\t', '\n', '\r\n', NBSP), { maxLength: 8 })
    .map((pieces) => pieces.join(''))
  fc.assert(
    fc.property(fc.array(cell, { maxLength: 6 }), (cells) => {
      const lines = cells.map(cellLine)
      while (lines.length > 0 && lines.at(-1) === '') lines.pop()
      const back = (line: string, split: (line: string) => string[]): string[] => (line === '' ? [] : split(line))
      expect(back(tableLine(cells, 'tab'), (line) => line.split('\t'))).toEqual(lines)
      expect(back(tableLine(cells, 'pipe'), (line) => line.split(' | ').map((c) => c.replaceAll('\\|', '|')))).toEqual(
        lines,
      )
      expect(back(tableLine(cells, 'csv'), csvCells)).toEqual(lines)
    }),
    { numRuns: 3_000 },
  )
})

describe('the one-pass implementation equals the former regular-expression one', () => {
  // The former normalizeText and tableLine, kept as the reference oracle: four global replaces over the whole text,
  // which cost about 30 times the text in memory while they ran (a tab-dense paragraph could exhaust the heap).
  // biome-ignore lint/suspicious/noControlCharactersInRegex: NUL is deleted on purpose (spec §8.1)
  const DELETED = /[\u0000­​⁠﻿]/g
  const BLANKS = /(?! (?![\t\v\f\p{Zs}]))[\t\v\f\p{Zs}]+/gu
  const isEdge = (c: number): boolean => c === 0x20 || c === 0x0a
  // Since EXTRACTOR_VERSION 2 NEL, LS and PS are line breaks too (D05), which do not pair with a CR as LF does.
  const oracle = (raw: string): string => {
    const s = raw
      .replace(/\r\n?/g, '\n')
      .replace(/[\u0085\u2028\u2029]/g, '\n')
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
    return texts.join('\t')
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
        expect(tableLine(cells, 'tab')).toBe(oracleLine(cells))
      }),
      { numRuns: 5_000 },
    )
  })
  it('hasText tells whether normalizeText gives any text: on random text, and for every UTF-16 code unit', () => {
    fc.assert(
      fc.property(text, (raw) => {
        expect(hasText(raw)).toBe(normalizeText(raw) !== '')
      }),
      { numRuns: 20_000 },
    )
    for (let code = 0; code <= 0xffff; code++) {
      const raw = ` ${char(code)}\n`
      expect(hasText(raw), `U+${code.toString(16)}`).toBe(normalizeText(raw) !== '')
    }
  })
  it('normalizeText and tableLine, for every UTF-16 code unit in runs, at the edges and next to line breaks', () => {
    for (let code = 0; code <= 0xffff; code++) {
      const c = char(code)
      const raw = `${c}a${c}${c}b ${c}\n${c}c${c}\r\n ${c}d${c}`
      expect(normalizeText(raw), `U+${code.toString(16)}`).toBe(oracle(raw))
      expect(tableLine([raw, c], 'tab'), `U+${code.toString(16)}`).toBe(oracleLine([raw, c]))
    }
  })
})

describe('TextBuffer holds a text as far as an output could show it', () => {
  /** Characters of every class the rules know, line breaks weighted up: they are what joins and edges are made of. */
  const PIECES = [
    'a',
    'bc',
    'wxyz0123456789',
    ' ',
    '\t',
    NBSP,
    SHY,
    ZWSP,
    '\n',
    '\r',
    '\r\n',
    '\n\r',
    NEL,
    LSEP,
    PSEP,
    '😀',
    '𝄞',
  ]
  const piece = fc.constantFrom(...PIECES)
  const raw = fc.array(piece, { maxLength: 30 }).map((p) => p.join(''))
  /** A text cut into pieces as it is appended, so that runs, CRLFs and surrogate pairs straddle two appends. */
  const appended = fc.tuple(raw, fc.array(fc.nat(), { maxLength: 4 })).map(([text, cuts]) => {
    const at = [...new Set(cuts.map((c) => c % (text.length + 1)))].sort((x, y) => x - y)
    return [0, ...at].map((start, i) => text.slice(start, at[i] ?? text.length))
  })
  const max = fc.oneof(fc.integer({ min: 0, max: 24 }), fc.constant(Infinity))

  const hold = (pieces: readonly string[], limit: number, kind: TextKind): { held: string; full: boolean } => {
    const buffer = new TextBuffer(limit, kind)
    for (const p of pieces) buffer.append(p)
    const full = buffer.full
    return { held: buffer.take(), full }
  }

  it('a block: normalizeText gives the same result, alone or joined with any text, until it is full', () => {
    fc.assert(
      fc.property(appended, max, raw, raw, (pieces, limit, before, after) => {
        const text = pieces.join('')
        const { held, full } = hold(pieces, limit, 'block')
        const given = normalizeText(before + text + after)
        const got = normalizeText(before + held + after)
        if (full) {
          // No output can show it: nor any text it is joined into.
          expect(normalizeText(text).length).toBeGreaterThan(limit)
          expect(got.length).toBeGreaterThan(limit)
          expect(given.length).toBeGreaterThan(limit)
        } else if (got !== given) {
          // A run of more than limit + 1 line breaks, held as limit + 1: only where it is between two kept characters.
          expect([got.length, given.length].every((n) => n > limit)).toBe(true)
        }
        if (!full) expect(normalizeText(held)).toBe(normalizeText(text))
        // About three times the limit at most, and never more than the text and one space.
        expect(held.length).toBeLessThanOrEqual(Math.min(3 * limit + 5, text.length + 1))
      }),
      { numRuns: 20_000 },
    )
  })
  it('a cell: normalizeText and tableLine give the same results, alone or joined with any text, until it is full', () => {
    fc.assert(
      fc.property(appended, max, raw, raw, (pieces, limit, before, after) => {
        const text = pieces.join('')
        const { held, full } = hold(pieces, limit, 'cell')
        if (full) {
          expect(cellLine(text).length).toBeGreaterThan(limit)
          expect(cellLine(before + held + after).length).toBeGreaterThan(limit)
          expect(cellLine(before + text + after).length).toBeGreaterThan(limit)
        } else {
          // Line breaks are kept: `rows` shows them all.
          expect(normalizeText(before + held + after)).toBe(normalizeText(before + text + after))
          expect(cellLine(before + held + after)).toBe(cellLine(before + text + after))
        }
        expect(held.length).toBeLessThanOrEqual(text.length + 1)
      }),
      { numRuns: 20_000 },
    )
  })
  it('texts joined from held texts are held the same way (a title of paragraphs, a cell of paragraphs)', () => {
    fc.assert(
      fc.property(fc.array(raw, { maxLength: 4 }), fc.constantFrom(' ', '\n', ''), (paragraphs, join) => {
        const outer = new TextBuffer(Infinity, 'block')
        paragraphs.forEach((p, i) => {
          if (i > 0) outer.append(join)
          outer.append(hold([p], Infinity, 'block').held)
        })
        expect(normalizeText(outer.take())).toBe(normalizeText(paragraphs.join(join)))
      }),
      { numRuns: 5_000 },
    )
  })
  it('a buffer that takes in others (absorb) holds what appending their texts would, nested to any depth', () => {
    /** A text appended as it is, or held in a buffer of its own (itself made of such parts) and taken in whole. */
    type Part = string | Part[]
    const part: fc.Arbitrary<Part> = fc.letrec<{ part: Part }>((tie) => ({
      part: fc.oneof({ depthSize: 'small', withCrossShrink: true }, raw, fc.array(tie('part'), { maxLength: 4 })),
    })).part
    const flat = (p: Part): string => (typeof p === 'string' ? p : p.map(flat).join(''))
    fc.assert(
      fc.property(
        fc.array(part, { maxLength: 5 }),
        max,
        fc.constantFrom<TextKind>('block', 'cell'),
        (parts, limit, kind) => {
          const fill = (buffer: TextBuffer, p: Part): TextBuffer => {
            if (typeof p === 'string') buffer.append(p)
            else for (const q of p) buffer.absorb(fill(new TextBuffer(limit, kind), q))
            return buffer
          }
          const nested = fill(new TextBuffer(limit, kind), parts)
          const whole = new TextBuffer(limit, kind)
          whole.append(flat(parts))
          // Full the same way; else the same text, to the character.
          expect(nested.full).toBe(whole.full)
          expect(nested.empty).toBe(flat(parts) === '')
          if (!whole.full) {
            expect(nested.length).toBe(whole.length)
            expect(nested.take()).toBe(whole.take())
          }
        },
      ),
      { numRuns: 20_000 },
    )
  })
  it('a line: holds each run of line breaks between two characters as the one space tableLine makes of it', () => {
    const line = new TextBuffer(Infinity, 'line')
    line.append('\n a\n\nb \r\n c\td')
    line.append('\n')
    expect([line.length, line.take()]).toEqual([7, '\na b c d\n'])
    fc.assert(
      fc.property(appended, max, (pieces, limit) => {
        const text = pieces.join('')
        const buffer = new TextBuffer(limit, 'line')
        for (const p of pieces) buffer.append(p)
        const given = cellLine(text)
        if (buffer.full) expect(given.length).toBeGreaterThan(limit)
        else {
          // Its length is that of its line, and no line break is left between two characters of what it holds.
          expect(buffer.length).toBe(given.length)
          const held = buffer.take()
          expect(cellLine(held)).toBe(given)
          expect(normalizeText(held)).toBe(given)
        }
      }),
      { numRuns: 20_000 },
    )
  })
  it('a table text that takes in the lines of cells (absorbLine) holds what appending each line would', () => {
    const cell = fc.record({ between: raw, pieces: appended })
    fc.assert(
      fc.property(
        fc.array(cell, { maxLength: 5 }),
        max,
        fc.constantFrom<TextKind>('block', 'cell', 'line'),
        (cells, limit, kind) => {
          const taken = new TextBuffer(limit, kind)
          const scanned = new TextBuffer(limit, kind)
          for (const c of cells) {
            // What a flattened table writes between two cells or rows, then the cell.
            taken.append(c.between)
            scanned.append(c.between)
            const fill = (): TextBuffer => {
              const buffer = new TextBuffer(Infinity, 'line')
              for (const p of c.pieces) buffer.append(p)
              return buffer
            }
            taken.absorbLine(fill())
            scanned.append(cellLine(fill().take()))
          }
          // Full the same way; else the same text, to the character.
          expect(taken.full).toBe(scanned.full)
          if (!scanned.full) {
            expect(taken.length).toBe(scanned.length)
            expect(taken.take()).toBe(scanned.take())
          }
        },
      ),
      { numRuns: 20_000 },
    )
  })
  it('a buffer that takes in a full one is full only past its own limit, as appending the text that one holds', () => {
    const cut = (): TextBuffer => {
      const buffer = new TextBuffer(3, 'cell')
      buffer.append('abcdefgh')
      return buffer
    }
    expect([cut().full, cut().length, cut().take()]).toEqual([true, 4, 'abcd'])
    // Room for it: not full, and what comes after is still held.
    const roomy = new TextBuffer(10, 'cell')
    roomy.append('x ')
    roomy.absorb(cut())
    expect([roomy.full, roomy.length]).toEqual([false, 6])
    roomy.append(' yz')
    expect([roomy.full, roomy.take()]).toEqual([false, 'x abcd yz'])
    // No room for it: full, as before.
    const tight = new TextBuffer(5, 'cell')
    tight.append('x ')
    tight.absorb(cut())
    expect([tight.full, tight.length]).toEqual([true, 6])
  })
  it('keeps a CR last and a LF first at its edges, so a CRLF across two texts stays one line break', () => {
    const held = (text: string) => hold([text], 3, 'block').held
    expect(normalizeText(`x${held('a\r')}${held('\nb')}`)).toBe('xa\nb')
    expect(normalizeText(`x${held('a\r')}${held(' \nb')}`)).toBe('xa\n\nb')
    expect(normalizeText(`a${held('\r')}${held(SHY)}${held('\n')}b`)).toBe('a\n\nb')
    // Too many line breaks to show are held as limit + 1, a CR still last.
    expect(held(`a${'\n'.repeat(50)}\r`)).toBe(`a${'\n'.repeat(3)}\r`)
    expect(held(`${'\r'.repeat(50)}b`)).toBe(` ${'\n'.repeat(4)}b`)
  })
  it('stops at the first character past the limit, keeping a surrogate pair whole, and ignores what follows', () => {
    const buffer = new TextBuffer(5, 'block')
    buffer.append('ab cd')
    expect(buffer.full).toBe(false)
    buffer.append('😀 tail')
    expect(buffer.full).toBe(true)
    buffer.append('more')
    expect(buffer.take()).toBe('ab cd😀')
    // take() starts again empty.
    buffer.append(' x ')
    expect([buffer.full, buffer.take()]).toEqual([false, ' x '])
  })
})

it('normalizeCellText keeps the line breaks before the first kept character, and nothing else of the edges', () => {
  expect(normalizeCellText('\nGross Income\nTax')).toBe('\nGross Income\nTax')
  expect(normalizeCellText(` \r\n\r ${LSEP} a  b \n\n`)).toBe('\n\n\na b')
  expect(normalizeCellText('a\n\nb\n')).toBe('a\n\nb')
  expect([normalizeCellText('\n\n'), normalizeCellText(' \t '), normalizeCellText('')]).toEqual(['', '', ''])
  expect(normalizeCellText(normalizeCellText('\n\nx  y'))).toBe('\n\nx y')
})

it('extraChars counts the characters of a cell value that its line in the table text does not show', () => {
  // A value normalizeCellText gives: the line breaks before its first character, and all but the one cellLine makes a
  // space in each run between two characters.
  expect(extraChars('\n\nGross Income\nTax')).toBe(2)
  expect(extraChars('a\n\n\nb c')).toBe(2)
  // A raw value (TableInput.rawStrings) keeps the rest too: blanks and deleted characters around and between its
  // characters, the LF of a CRLF, the line breaks after its last character.
  expect(extraChars(` \r\n a \r\n${LSEP} ${NEL}b\r\n\n`)).toBe(12)
  const far = [`a${' '.repeat(90)}b`, `c${'\t'.repeat(90)}d`, `e${ZWSP.repeat(60)}f`, `g${SHY}${NBSP}h`]
  expect(far.map(extraChars)).toEqual([89, 89, 60, 1])
  expect([extraChars(''), extraChars('a b'), extraChars('\n\n'), extraChars(' \t ')]).toEqual([0, 0, 2, 3])
  // Any value: its length less that of its line. For a value normalizeCellText gives, that is its line breaks less one
  // for each run of them after its first character (it has none after its last).
  const blanks = [' ', '\t', '\v', '\f', NBSP, EMSP, IDSP]
  const deleted = [char(0), SHY, ZWSP, WJ, BOM]
  // Kept: a joiner, a C1 control character, a pair and its halves on their own.
  const kept = ['a', 'b c', ZWNJ, char(0x84), '\u{1F600}', char(0xd83d), char(0xde00)]
  const piece = fc.constantFrom(...kept, ...blanks, ...deleted, '\n', '\r', '\r\n', NEL, LSEP, PSEP)
  fc.assert(
    fc.property(fc.array(piece, { maxLength: 30 }), (pieces) => {
      const raw = pieces.join('')
      expect(extraChars(raw)).toBe(raw.length - cellLine(raw).length)
      const value = normalizeCellText(raw)
      const breaks = value.split('\n').length - 1
      const runs = value.replace(/^\n+/, '').match(/\n+/g)?.length ?? 0
      expect([extraChars(value), value.length - cellLine(raw).length]).toEqual([breaks - runs, breaks - runs])
    }),
    { numRuns: 20_000 },
  )
})
