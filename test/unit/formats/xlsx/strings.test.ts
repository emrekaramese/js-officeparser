import { DEFAULT_LIMITS } from '../../../../src/api/limits.ts'
import { HeldBudget } from '../../../../src/core/budget.ts'
import { CellText, decodeCellText, SharedStringsReader } from '../../../../src/formats/xlsx/strings.ts'
import { normalizeText } from '../../../../src/text/normalize.ts'
import { parseXml, type XmlHandler } from '../../../../src/xml/parse.ts'
import { ctx, enc } from '../../../helpers/common.ts'

const X = 'xmlns="http://schemas.openxmlformats.org/spreadsheetml/2006/main"'
const parse = async (handler: XmlHandler, xml: string) => {
  async function* one() {
    yield enc(xml)
  }
  await parseXml(one(), handler, ctx(), 'xl/sharedStrings.xml')
}
const sst = async (body: string, maxChars = Number.POSITIVE_INFINITY) => {
  const reader = new SharedStringsReader('xl/sharedStrings.xml', maxChars, new HeldBudget(DEFAULT_LIMITS))
  await parse(reader, `<sst ${X} count="4294967296" uniqueCount="99">${body}</sst>`)
  return reader.strings
}

it.each([
  ['a_x000D_b', 'a\nb'],
  ['a_x000D_\nb', 'a\nb'],
  ['_x005F_x0041_', '_x0041_'],
  ['_x0041__x0042_', 'AB'],
  ['_x00e9_', 'é'],
  ['_x41_', '_x41_'],
  ['_xZZZZ_', '_xZZZZ_'],
  ['a\r\nb\rc', 'a\nb\nc'],
  ['_x000d__x000a_', '\n'],
  ['', ''],
])('decodeCellText(%j) is %j (XLSX-02)', (raw, text) => {
  expect(decodeCellText(raw)).toBe(text)
})

it('reads plain and rich text, skips phonetic runs, keeps empty entries in place and ignores count (XLSX-02)', async () => {
  expect(
    await sst(
      '<si><t>Ürün</t></si>' +
        '<si><r><rPr><b/></rPr><t>Kalın</t></r><r><t xml:space="preserve"> ve  normal </t></r></si>' +
        '<si/>' +
        '<si><t>東京</t><rPh sb="0" eb="2"><t>トウキョウ</t></rPh><phoneticPr fontId="1"/></si>' +
        '<si><t>satır_x000D_\nsonu</t></si>' +
        '<si><t xml:space="preserve">  baş ve son  </t></si>' +
        '<si><t>_x005F_x0041_</t></si>',
    ),
  ).toEqual(['Ürün', 'Kalın ve normal', '', '東京', 'satır\nsonu', 'baş ve son', '_x0041_'])
})

it('bounds an entry by maxChars', async () => {
  const [s] = await sst(`<si><t>${'ab '.repeat(10_000)}</t></si>`, 10)
  expect([(s ?? '').length <= 12, (s ?? '').startsWith('ab ab ab')]).toEqual([true, true])
})

it('a root other than sst is CORRUPT', async () => {
  await expect(
    parse(new SharedStringsReader('xl/sharedStrings.xml', 100, new HeldBudget(DEFAULT_LIMITS)), `<worksheet ${X}/>`),
  ).rejects.toMatchObject({
    code: 'CORRUPT',
    message: 'Unexpected root element <x:worksheet>',
    part: 'xl/sharedStrings.xml',
  })
})

it('CellText keeps raw text up to maxChars + 1, then only the normalized form', () => {
  const a = new CellText(100)
  expect(a.empty).toBe(true)
  a.append('  a  ')
  a.append('_x000D_\nb ')
  expect([a.empty, a.take(), a.empty]).toEqual([false, '  a  \nb ', true])
  const b = new CellText(10)
  b.append(' x'.repeat(1_000))
  const t = b.take()
  expect([t.length <= 13, normalizeText(t).startsWith('x x x')]).toEqual([true, true])
})

describe('beyond the brief', () => {
  it.each([
    ['_x00E9_ _x00e9_', 'é é'],
    ['_X0041_', '_X0041_'],
    ['__x0041_', '_A'],
    ['_x0041', '_x0041'],
    ['_x004G_', '_x004G_'],
    ['_x00410_', '_x00410_'],
    ['_xD83D__xDE00_', '😀'],
    ['a\r', 'a\n'],
    ['\r\r\n', '\n\n'],
    ['a\r_x000A_b', 'a\nb'],
    ['a\rb\nc_x000D_d\ne', 'a\nb\nc\nd\ne'],
    ['a_x000D__x000D_\nb', 'a\n\nb'],
    ['_x000A__x000D_', '\n\n'],
    ['plain text with no escapes', 'plain text with no escapes'],
  ])('decodeCellText(%j) is %j: escapes of exactly four hex digits, one pass, CR and CRLF as LF', (raw, text) => {
    expect(decodeCellText(raw)).toBe(text)
  })

  it('stores a whitespace-only entry as an empty string, however long (controller ruling, Task 4 review)', async () => {
    expect(
      await sst(
        '<si><t xml:space="preserve">   \t  </t></si>' +
          '<si><t xml:space="preserve"> \t_x000D_\n _x0009_ _x00A0_ </t></si>' +
          '<si><r><t xml:space="preserve">  </t></r><r><t xml:space="preserve">_x000A_\t</t></r></si>' +
          `<si><t xml:space="preserve">${' \t\n_x000D_'.repeat(50_000)}</t></si>`,
      ),
    ).toEqual(['', '', '', ''])
  })

  it('reads x:t inside an unknown wrapper of x:si, but not inside x:rPr, x:rPh or x:phoneticPr', async () => {
    expect(
      await sst(
        `<si xmlns:e="urn:e"><e:wrap><t>a</t><r><t>b</t></r></e:wrap><r><rPr><t>no</t></rPr><t>c</t></r>` +
          '<rPh><e:wrap><t>no</t></e:wrap></rPh><phoneticPr><t>no</t></phoneticPr><e:t>no</e:t></si>' +
          '<si xmlns:e="urn:e"><t>d<e:i>no</e:i>e</t></si>',
      ),
    ).toEqual(['abc', 'de'])
  })

  it('counts only x:si children of the root as entries', async () => {
    expect(
      await sst(
        `<si><t>a</t><si><t>b</t></si></si><e:si xmlns:e="urn:e"><t>no</t></e:si><x/><si><t>c</t></si>` +
          '<e:w xmlns:e="urn:e"><si><t>no</t></si></e:w>',
      ),
    ).toEqual(['ab', 'c'])
  })
})

describe('CellText beyond the brief', () => {
  it('keeps exactly maxChars + 1 code units raw; one more, across appends, and only the normalized form is kept', () => {
    const c = new CellText(5)
    c.append('  a')
    c.append('   ')
    expect(c.take()).toBe('  a   ')
    c.append('  a')
    c.append('    ')
    expect(c.take()).toBe(' a ')
    c.append(' b  ')
    expect(c.take()).toBe(' b  ')
  })

  it('says when take gave the held form of a text longer than maxChars + 1 once decoded; shorter decoded, it is whole', () => {
    const c = new CellText(5)
    c.append('a    b')
    expect([c.take(), c.long]).toEqual(['a    b', false])
    c.append('a ')
    c.append('    b')
    expect([c.take(), c.long]).toEqual(['a b', true])
    // 16 code units as written, 4 decoded: whole, in pieces split anywhere.
    for (const pieces of [['_x0041_  _x0042_'], ['_x00', '41_  _x', '0042_']]) {
      for (const piece of pieces) c.append(piece)
      expect([c.take(), c.long]).toEqual(['A  B', false])
    }
    // The text that reaches maxChars + 1 only once what it carries is written at take.
    c.append('a    _xD83D_')
    expect([c.take(), c.long]).toEqual(['a    \ufffd', false])
    c.append('a     _xD83D_')
    expect([c.take(), c.long]).toEqual(['a \ufffd', true])
    expect([c.take(), c.long]).toEqual(['', false])
  })

  it('stays empty after appending only empty strings', () => {
    const c = new CellText(5)
    c.append('')
    expect([c.empty, c.take(), c.empty]).toEqual([true, '', true])
    c.append(' ')
    expect([c.empty, c.take()]).toEqual([false, ' '])
  })

  it('decodes escapes and line breaks of the text it holds once it is past maxChars + 1', () => {
    const c = new CellText(20)
    c.append(`a_x000D_\nb${' '.repeat(30)}c_x0041_`)
    expect(normalizeText(c.take())).toBe('a\nb cA')
  })

  it('holds raw text without a bound when maxChars is Infinity', () => {
    const c = new CellText(Number.POSITIVE_INFINITY)
    const raw = `  ${'x  '.repeat(50_000)}`
    c.append(raw)
    expect(c.take()).toBe(raw)
  })
})

describe('fix round 1: decoding in front of the TextBuffer, so it cuts only what no output shows (spec §9)', () => {
  const S = 'http://schemas.openxmlformats.org/spreadsheetml/2006/main'
  const lines = Array.from({ length: 30 }, (_, k) => `line${k}`)

  it('keeps escaped text that fits maxChars whole: shared strings and CellText', async () => {
    expect(await sst('<si><t>_x0041__x0042__x0043_</t></si>', 10)).toEqual(['ABC'])
    const c = new CellText(10)
    c.append('_x0041__x0042__x0043_')
    expect(c.take()).toBe('ABC')
  })

  it('keeps all 199 characters of 30 lines joined by _x000D_\\n at maxChars 300', async () => {
    const decoded = lines.join('\n')
    expect(decoded.length).toBe(199)
    expect(await sst(`<si><t>${lines.join('_x000D_\n')}</t></si>`, 300)).toEqual([decoded])
    const c = new CellText(300)
    c.append(lines.join('_x000D_\n'))
    expect(c.take()).toBe(decoded)
  })

  it('a deleted character inside an escape-like text does not make it an escape; &#13; before _x000A_ is one break', async () => {
    expect(await sst('<si><t>_x00&#x200B;41_</t></si><si><t>a&#13;_x000A_b</t></si>', 100)).toEqual(['_x0041_', 'a\nb'])
    const c = new CellText(10)
    c.append(`_x00\u200b41_${' '.repeat(10)}`)
    expect(normalizeText(c.take())).toBe('_x0041_')
    c.append(`a\r_x000A_b${' '.repeat(10)}`)
    expect(normalizeText(c.take())).toBe('a\nb')
  })

  it('decodes an escape or a CRLF split between runs, as the runs are joined before decoding', async () => {
    expect(
      await sst(
        '<si><r><t>_x00</t></r><r><t>41_</t></r></si>' +
          '<si><r><t>a_x000D_</t></r><r><t>\nb</t></r></si>' +
          '<si><t>_</t><rPh><t>z</t></rPh><t>x0042_</t></si>',
        100,
      ),
    ).toEqual(['A', 'a\nb', 'B'])
  })

  it('decodes escapes split between the text events of one long x:t', async () => {
    const reader = new SharedStringsReader('xl/sharedStrings.xml', 6000, new HeldBudget(DEFAULT_LIMITS))
    /** The length of the text sent before each text event ends. */
    const ends: number[] = []
    const counting: XmlHandler = {
      start: (name) => reader.start(name),
      end: () => reader.end(),
      text: (text) => {
        ends.push((ends.at(-1) ?? 0) + text.length)
        reader.text(text)
      },
    }
    // In chunks, so that the text reaches the handler as several events of about 16 Ki.
    const bytes = enc(`<sst ${X}><si><t>${'_x0041_'.repeat(6000)}</t></si></sst>`)
    async function* chunks() {
      for (let at = 0; at < bytes.length; at += 1001) yield bytes.subarray(at, at + 1001)
    }
    await parseXml(chunks(), counting, ctx(), 'xl/sharedStrings.xml')
    expect(ends.slice(0, -1).some((n) => n % 7 !== 0)).toBe(true)
    expect(reader.strings).toEqual(['A'.repeat(6000)])
  })

  it('CellText past maxChars + 1 decodes the same wherever the text is split', () => {
    const s = 'x_x0041_y_x000D_\nz_xD83D__xDE00_'
    for (let k = 0; k <= s.length; k++) {
      const c = new CellText(7)
      c.append(s.slice(0, k))
      c.append(s.slice(k))
      expect(c.take()).toBe('xAy\nz😀')
    }
    const c = new CellText(7)
    for (const ch of s) c.append(ch)
    expect(c.take()).toBe('xAy\nz😀')
  })

  it('CellText past maxChars + 1 writes what it carries at take, and the next cell starts afresh', () => {
    const c = new CellText(6)
    c.append(`a${' '.repeat(5)}_x0`)
    expect(c.take()).toBe('a _x0')
    c.append(`b${' '.repeat(6)}_xD83D_`)
    expect(c.take()).toBe('b \ufffd')
    c.append(`a${' '.repeat(6)}_x000D_`)
    expect(c.take()).toBe('a\n')
    c.append(`\nb${' '.repeat(6)}`)
    expect(c.take()).toBe('\nb ')
  })

  it.each([
    ['_xD800_', '\ufffd'],
    ['_xDC00_', '\ufffd'],
    ['_x0001_', '\ufffd'],
    ['_x0000_', '\ufffd'],
    ['_x001F_', '\ufffd'],
    ['_xFFFE__xFFFF_', '\ufffd\ufffd'],
    ['_x0009_', '\t'],
    ['_xFFFD_', '\ufffd'],
    ['_xD83D__xDE00_', '😀'],
    ['_xD83D_\ude00', '😀'],
    ['\ud83d_xDE00_', '😀'],
    ['_xD83D_a', '\ufffda'],
    ['a_xD83D_', 'a\ufffd'],
    ['_xD83D__xD83D__xDE00_', '\ufffd😀'],
    ['😀_xDE00_', '😀\ufffd'],
    ['_xD83D_\r\nb', '\ufffd\nb'],
  ])('decodeCellText(%j) is %j: characters XML does not allow become U+FFFD, a surrogate pair stays', (raw, text) => {
    expect(decodeCellText(raw)).toBe(text)
  })

  it('U+FFFD reaches rows and shared strings, and a pair split between pieces stays a pair', async () => {
    const raw = new CellText(100)
    raw.append('a_x0001_b_xD800_')
    expect(raw.take()).toBe('a\ufffdb\ufffd')
    const buffered = new CellText(3)
    buffered.append('_xD83D_')
    buffered.append(`_xDE00_${' '.repeat(5)}_xDC00_`)
    expect(normalizeText(buffered.take())).toBe('😀 \ufffd')
    expect(await sst('<si><t>_x0001_x</t></si><si><r><t>_xD83D_</t></r><r><t>_xDE00_</t></r></si>')).toEqual([
      '\ufffdx',
      '😀',
    ])
  })

  it.each([
    ['a prefixed root', `<x:sst xmlns:x="${S}"><x:si><x:t>a</x:t></x:si><x:si><x:r><x:t>b</x:t></x:r></x:si></x:sst>`],
    [
      'the Strict namespace (XLSX-39)',
      '<sst xmlns="http://purl.oclc.org/ooxml/spreadsheetml/main"><si><t>a</t></si><si><r><t>b</t></r></si></sst>',
    ],
  ])('reads %s', async (_, xml) => {
    const reader = new SharedStringsReader('xl/sharedStrings.xml', 100, new HeldBudget(DEFAULT_LIMITS))
    await parse(reader, xml)
    expect(reader.strings).toEqual(['a', 'b'])
  })
})
