import { readStyles, StyleSheet } from '../../../../src/formats/docx/styles.ts'
import { toSource } from '../../../../src/io/source.ts'
import { openPackage } from '../../../../src/opc/package.ts'
import { readZip } from '../../../../src/zip/archive.ts'
import { ctx } from '../../../helpers/common.ts'
import { buildDocx, w } from '../../../helpers/docx.ts'

const sheet = async (styles: string) => {
  const c = ctx()
  const pkg = await openPackage(await readZip(await toSource(buildDocx({ body: '', styles }), 1e9), c), c)
  return readStyles(pkg, 'word/styles.xml')
}
const numPr = (numId?: string, ilvl?: string) =>
  `<w:pPr><w:numPr>${ilvl === undefined ? '' : `<w:ilvl w:val="${ilvl}"/>`}${numId === undefined ? '' : `<w:numId w:val="${numId}"/>`}</w:numPr></w:pPr>`
const basedOn = (id: string) => `<w:basedOn w:val="${id}"/>`

it("EMPTY has no styles: only the paragraph's own outline level gives a heading", () => {
  const empty = StyleSheet.EMPTY
  expect([0, 3, 8, 9, 10, -1, 1.5, undefined].map((own) => empty.headingLevel(undefined, own))).toEqual([
    1,
    4,
    9,
    undefined,
    undefined,
    undefined,
    undefined,
    undefined,
  ])
  expect([empty.headingLevel('B1', undefined), empty.paragraphNumbering('B1'), empty.styleNumbering('B1')]).toEqual([
    undefined,
    undefined,
    undefined,
  ])
})
it('an own outline level outside 0–9 leaves the decision to the chain', async () => {
  const s = await sheet(w.style('paragraph', 'B1', '<w:name w:val="heading 1"/>'))
  expect([s.headingLevel('B1', 12), s.headingLevel('B1', 9), s.headingLevel('B1', 2)]).toEqual([1, undefined, 3])
})

describe('choices the rules leave open', () => {
  it('paragraphNumbering: the nearest numId and the nearest ilvl of the chain, each on its own', async () => {
    const s = await sheet(
      w.style('paragraph', 'Ana', numPr('5', '2')) +
        w.style('paragraph', 'Orta', numPr(undefined, '4') + basedOn('Ana')) +
        w.style('paragraph', 'Alt', basedOn('Orta')) +
        w.style('paragraph', 'Kaldir', numPr('0') + basedOn('Ana')) +
        w.style('paragraph', 'Sadece', numPr(undefined, '6')) +
        w.style('paragraph', 'Varsayilan', numPr(' 7 ', ' 3 '), true) +
        w.style('paragraph', 'Yok', '<w:name w:val="Yok"/>'),
    )
    const ids = ['Ana', 'Orta', 'Alt', 'Kaldir', 'Sadece', undefined, 'Bilinmeyen', 'Yok']
    expect(ids.map((id) => s.paragraphNumbering(id))).toEqual([
      { numId: '5', ilvl: 2 },
      { numId: '5', ilvl: 4 },
      { numId: '5', ilvl: 4 },
      { numId: '0', ilvl: 2 },
      { numId: undefined, ilvl: 6 },
      { numId: ' 7 ', ilvl: 3 },
      { numId: ' 7 ', ilvl: 3 },
      undefined,
    ])
  })
  it('styleNumbering: the numbering style of the id, through its basedOn; other types do not count', async () => {
    const s = await sheet(
      w.style('numbering', 'Madde', numPr('8', '1')) +
        w.style('numbering', 'Bagli', basedOn('Madde')) +
        w.style('paragraph', 'Para', numPr('9')),
    )
    expect(['Madde', 'Bagli', 'Para', 'Yok'].map((id) => s.styleNumbering(id))).toEqual([
      { numId: '8', ilvl: 1 },
      { numId: '8', ilvl: 1 },
      undefined,
      undefined,
    ])
  })
  it("a style's ilvl is an xsd:integer as written, any value (numbering clamps it); one that is not an integer is 0", async () => {
    const s = await sheet(
      w.style('paragraph', 'A', numPr('1', '12')) +
        w.style('paragraph', 'B', numPr('1', '-3')) +
        w.style('paragraph', 'C', numPr('1', 'x')) +
        w.style(
          'paragraph',
          'D',
          '<w:pPr><w:numPr><w:ilvl/><w:ilvl w:val="1.5"/><w:ilvl w:val="2"/></w:numPr></w:pPr>',
        ),
    )
    expect(['A', 'B', 'C', 'D'].map((id) => s.paragraphNumbering(id)?.ilvl)).toEqual([12, -3, 0, 0])
  })
})
