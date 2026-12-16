import { DEFAULT_LIMITS } from '../../../../src/api/limits.ts'
import { HeldBudget } from '../../../../src/core/budget.ts'
import { MAX_PATTERNS, type NumFmt, parsePattern } from '../../../../src/formats/sheet/numfmt.ts'
import { StylesReader } from '../../../../src/formats/xlsx/styles.ts'
import { parseXml } from '../../../../src/xml/parse.ts'
import { ctx, enc } from '../../../helpers/common.ts'

const X = 'xmlns="http://schemas.openxmlformats.org/spreadsheetml/2006/main"'
const styles = async (xml: string) => {
  const reader = new StylesReader('xl/styles.xml', new HeldBudget(DEFAULT_LIMITS))
  async function* one() {
    yield enc(xml)
  }
  await parseXml(one(), reader, ctx(), 'xl/styles.xml')
  return reader.formats()
}
const f = (kind: NumFmt['kind'], decimals = 0): NumFmt => ({ kind, decimals })

it('maps each cellXfs entry to its number format (XLSX-04…06)', async () => {
  expect(
    await styles(
      `<styleSheet ${X}><numFmts count="3"><numFmt numFmtId="164" formatCode="dd.mm.yyyy"/>` +
        '<numFmt numFmtId="165" formatCode="[h]:mm"/><numFmt numFmtId="166" formatCode="0.0%"/></numFmts>' +
        '<cellStyleXfs count="1"><xf numFmtId="14"/></cellStyleXfs>' +
        '<cellXfs count="99"><xf numFmtId="0"/><xf numFmtId="14" applyNumberFormat="0"/><xf numFmtId="164"/>' +
        '<xf numFmtId="165"/><xf numFmtId="166"/><xf/><xf numFmtId="abc"/><xf numFmtId="200"/><xf numFmtId="9"/></cellXfs>' +
        '<dxfs count="1"><dxf><numFmt numFmtId="164" formatCode="0.00"/></dxf></dxfs></styleSheet>',
    ),
  ).toEqual([
    f('number'),
    f('date'),
    f('date'),
    f('duration'),
    f('percent', 1),
    f('number'),
    f('number'),
    f('number'),
    f('percent'),
  ])
})

it('a styles part without cellXfs gives no formats; a root other than styleSheet is CORRUPT', async () => {
  expect(
    await styles(`<styleSheet ${X}><numFmts><numFmt numFmtId="164" formatCode="yyyy"/></numFmts></styleSheet>`),
  ).toEqual([])
  await expect(styles(`<sst ${X}/>`)).rejects.toMatchObject({
    code: 'CORRUPT',
    message: 'Unexpected root element <x:sst>',
  })
})

describe('beyond the brief', () => {
  it('reads a format id as xsd:unsignedInt; anything else is 0 in an xf and drops a numFmt', async () => {
    expect(
      await styles(
        `<styleSheet ${X}><numFmts><numFmt numFmtId=" 164 " formatCode="yyyy"/><numFmt numFmtId="+165" formatCode="hh:mm"/>` +
          '<numFmt numFmtId="4294967295" formatCode="0%"/><numFmt numFmtId="4294967296" formatCode="yyyy"/>' +
          '<numFmt numFmtId="-0" formatCode="yyyy"/><numFmt numFmtId="167"/></numFmts>' +
          '<cellXfs><xf numFmtId="164"/><xf numFmtId="165"/><xf numFmtId="4294967295"/><xf numFmtId="4294967296"/>' +
          '<xf numFmtId="-14"/><xf numFmtId="1.0"/><xf numFmtId=""/><xf numFmtId=" "/><xf numFmtId="+"/>' +
          '<xf numFmtId="14abc"/><xf numFmtId="0x0E"/><xf numFmtId="014"/><xf numFmtId="167"/></cellXfs></styleSheet>',
      ),
    ).toEqual([
      f('date'),
      f('time'),
      f('percent'),
      f('number'),
      f('number'),
      f('number'),
      f('number'),
      f('number'),
      f('number'),
      f('number'),
      f('number'),
      f('date'),
      f('number'),
    ])
  })

  it('the code written for an id decides its kind, a built-in id too; of numFmts with the same id the last counts', async () => {
    expect(
      await styles(
        `<styleSheet ${X}><numFmts><numFmt numFmtId="14" formatCode="0.00"/><numFmt numFmtId="170" formatCode="yyyy"/>` +
          '<numFmt numFmtId="170" formatCode="0.00%"/></numFmts>' +
          '<cellXfs><xf numFmtId="14"/><xf numFmtId="170"/></cellXfs></styleSheet>',
      ),
    ).toEqual([{ ...f('number'), pattern: parsePattern('0.00') }, f('percent', 2)])
  })

  it('reads numFmts written after cellXfs, ignores elements outside the two paths and keeps the order', async () => {
    expect(
      await styles(
        `<styleSheet ${X} xmlns:e="urn:e"><cellXfs><xf numFmtId="164"/><e:xf numFmtId="14"/><e:w><xf numFmtId="14"/></e:w>` +
          '<xf numFmtId="171"><numFmt numFmtId="171" formatCode="yyyy"/></xf></cellXfs>' +
          '<e:cellXfs><xf numFmtId="14"/></e:cellXfs><e:numFmts><numFmt numFmtId="164" formatCode="0%"/></e:numFmts>' +
          '<numFmts><e:numFmt numFmtId="164" formatCode="0%"/><numFmt numFmtId="164" formatCode="mmm"/></numFmts>' +
          '<cellXfs><xf numFmtId="164"/></cellXfs></styleSheet>',
      ),
    ).toEqual([f('date'), f('number'), f('date')])
  })

  it('formats() gives the same result on every call', async () => {
    const reader = new StylesReader('xl/styles.xml', new HeldBudget(DEFAULT_LIMITS))
    async function* one() {
      yield enc(
        `<styleSheet ${X}><cellXfs><xf numFmtId="14"/><xf numFmtId="14"/><xf numFmtId="300"/></cellXfs></styleSheet>`,
      )
    }
    await parseXml(one(), reader, ctx(), 'xl/styles.xml')
    const first = reader.formats()
    expect(reader.formats()).toEqual(first)
    expect(first).toEqual([f('date'), f('date'), f('number')])
    expect(first[0]).toBe(first[1])
  })
})

describe('fix round 1: namespaces', () => {
  it.each([
    [
      'a prefixed root',
      '<x:styleSheet xmlns:x="http://schemas.openxmlformats.org/spreadsheetml/2006/main"><x:numFmts>' +
        '<x:numFmt numFmtId="164" formatCode="yyyy"/></x:numFmts><x:cellXfs><x:xf numFmtId="164"/><x:xf numFmtId="10"/>' +
        '</x:cellXfs></x:styleSheet>',
    ],
    [
      'the Strict namespace (XLSX-39)',
      '<styleSheet xmlns="http://purl.oclc.org/ooxml/spreadsheetml/main"><numFmts><numFmt numFmtId="164" formatCode="yyyy"/>' +
        '</numFmts><cellXfs><xf numFmtId="164"/><xf numFmtId="10"/></cellXfs></styleSheet>',
    ],
  ])('reads %s', async (_, xml) => {
    expect(await styles(xml)).toEqual([f('date'), f('percent', 2)])
  })
})

it('gives at most MAX_PATTERNS patterns to the custom formats of the part; a format read again gives its own back (XP-3)', async () => {
  // 164 is read MAX_PATTERNS times, ';;;' cannot write a digit, then MAX_PATTERNS - 1 more formats, then 165.
  const numFmts: Array<[number, string]> = [
    ...Array.from({ length: MAX_PATTERNS }, (): [number, string] => [164, '0.00']),
    [166, ';;;'],
    ...Array.from({ length: MAX_PATTERNS - 1 }, (_, i): [number, string] => [200 + i, `0" u${i}"`]),
    [165, '#,##0.00'],
  ]
  const xml =
    `<styleSheet ${X}><numFmts>` +
    numFmts.map(([id, code]) => `<numFmt numFmtId="${id}" formatCode="${code.replaceAll('"', '&quot;')}"/>`).join('') +
    `</numFmts><cellXfs>${[164, 166, 200, 200 + MAX_PATTERNS - 2, 165].map((id) => `<xf numFmtId="${id}"/>`).join('')}` +
    '</cellXfs></styleSheet>'
  expect((await styles(xml)).map((fmt) => fmt.pattern !== undefined)).toEqual([true, false, true, true, false])
})
