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
  const reader = new SharedStringsReader('xl/sharedStrings.xml', maxChars)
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
  await expect(parse(new SharedStringsReader('xl/sharedStrings.xml', 100), `<worksheet ${X}/>`)).rejects.toMatchObject({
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
