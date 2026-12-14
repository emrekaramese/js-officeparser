// "The same pattern in every reader" (roadmap v2 §6.9, CEK-1): many references to one relationship with a long target,
// through each path that follows relationships. The work is counted, not timed: every resolution of a target goes
// through resolveTarget, which is spied on.
import type { ExtractOptions, ExtractSuccess } from '../../src/api/types.ts'
import { extract } from '../../src/index.ts'
import { resolveTarget } from '../../src/opc/part-name.ts'
import { asSuccess } from '../helpers/common.ts'
import { buildDocx, DOCX_REL, w } from '../helpers/docx.ts'
import { buildPptx, dataModelXml, REL, relsXml, shape, smartArtDeck } from '../helpers/pptx.ts'
import { brt, buildXlsb, join, rec } from '../helpers/xlsb.ts'
import { buildXlsx, smartArtParts, xdr } from '../helpers/xlsx.ts'

vi.mock(import('../../src/opc/part-name.ts'), { spy: true })
beforeEach(() => {
  vi.mocked(resolveTarget).mockClear()
})

const R = 'http://schemas.openxmlformats.org/officeDocument/2006/relationships'
const SML = 'http://schemas.openxmlformats.org/spreadsheetml/2006/main'
const PML = 'http://schemas.openxmlformats.org/presentationml/2006/main'
const WML = 'http://schemas.openxmlformats.org/wordprocessingml/2006/main'
const DGM = 'http://schemas.openxmlformats.org/drawingml/2006/diagram'
/** References to one relationship in each document. */
const N = 2000
/** A target of 900 characters of `a/../` before `tail`: it resolves to what `tail` alone does. */
const dotted = (tail: string) => `${'a/../'.repeat(180)}${tail}`
/** How often `target`, as written, was resolved. */
const resolutions = (target: string) => vi.mocked(resolveTarget).mock.calls.filter(([, t]) => t === target).length
const read = async (bytes: Uint8Array, opts?: ExtractOptions): Promise<ExtractSuccess> =>
  asSuccess(await extract(bytes, opts))

type Rel = { id: string; type: string; target: string }
const STRINGS: Rel = { id: 'rIdSst', type: `${R}/sharedStrings`, target: 'sharedStrings.xml' }
const sheetXml = (name: string, id: string, state = '') => `<sheet name="${name}" sheetId="1"${state} r:id="${id}"/>`
/** A workbook of two worksheet parts ('x' and 'y') whose sheet list is `sheets` and whose relationships are `rels`. */
const xlsxOf = (sheets: string, rels: Rel[], packageRels?: string) =>
  buildXlsx({
    sheets: [
      { name: 'S', rows: [['x']] },
      { name: 'T', rows: [['y']] },
    ],
    extra: {
      'xl/workbook.xml': `<workbook xmlns="${SML}" xmlns:r="${R}"><sheets>${sheets}</sheets></workbook>`,
      'xl/_rels/workbook.xml.rels': relsXml(rels),
      ...(packageRels === undefined ? {} : { '_rels/.rels': packageRels }),
    },
  })
/** N sheets that all name rIdS1, a worksheet relationship to `target`. */
const xlsxSheets = (target: string) =>
  xlsxOf(Array.from({ length: N }, (_, i) => sheetXml(`S${i}`, 'rIdS1')).join(''), [
    { id: 'rIdS1', type: `${R}/worksheet`, target },
    STRINGS,
  ])
/**
 * The same as XLSB: BrtBeginBook, BrtBeginBundleShs, N BrtBundleSh (hsState, iTabID, strRelID 'rId1', strName),
 * BrtEndBundleShs, BrtEndBook; one worksheet part with 'x'.
 */
const xlsbSheets = (target: string) =>
  buildXlsb({
    sheets: [{ name: 'S', rows: [{ r: 1, cells: [{ c: 1, t: 'st', v: 'x' }] }] }],
    rels: [{ id: 'rId1', type: `${R}/worksheet`, target }],
    extra: {
      'xl/workbook.bin': join([
        rec(131),
        rec(143),
        ...Array.from({ length: N }, (_, i) =>
          rec(156, brt.u32(0), brt.u32(i + 1), brt.nullableWide('rId1'), brt.wide(`S${i}`)),
        ),
        rec(144),
        rec(132),
      ]),
    },
  })
/** A deck of one slide ('A') whose N slide ids all name rId1, a slide relationship to `target`. */
const pptxSlides = (target: string) =>
  buildPptx({
    slides: [{ shapes: shape.title('A') }],
    extra: {
      'ppt/presentation.xml': `<p:presentation xmlns:p="${PML}" xmlns:r="${R}"><p:sldIdLst>${Array.from({ length: N }, (_, i) => `<p:sldId id="${256 + i}" r:id="rId1"/>`).join('')}</p:sldIdLst></p:presentation>`,
      'ppt/_rels/presentation.xml.rels': relsXml([{ id: 'rId1', type: REL.slide, target }]),
    },
  })
/** The SmartArt diagram of every document here: two texts under its root. */
const TREE = {
  data: [{ type: 'doc' }, { text: 'Bir' }, { text: 'İki' }],
  cxn: [
    { src: 0, dest: 1 },
    { src: 0, dest: 2 },
  ],
}
/** A slide (title 'T') of N SmartArt frames that all name one diagramData relationship to `target`. */
const pptxFrames = (target: string) => {
  const deck = smartArtDeck({ ...TREE, frames: N, before: shape.title('T') })
  const rels = (deck.slides[0]?.rels ?? []).map((rel) => (rel.type === REL.diagramData ? { ...rel, target } : rel))
  return buildPptx({ ...deck, slides: [{ shapes: deck.slides[0]?.shapes ?? '', rels }] })
}
/** A body paragraph ('a') of N SmartArt frames that all name rIdD, a diagramData relationship to `target`. */
const docxFrames = (target: string) => {
  const frame = `<w:r><w:drawing><wp:inline><a:graphic><a:graphicData uri="${DGM}"><dgm:relIds r:dm="rIdD"/></a:graphicData></a:graphic></wp:inline></w:drawing></w:r>`
  return buildDocx({
    body: w.p(w.r('a') + frame.repeat(N)),
    rels: [{ id: 'rIdD', type: REL.diagramData, target }],
    parts: { 'word/diagrams/data1.xml': dataModelXml(TREE) },
  })
}
/** A sheet ('x') whose drawing has N SmartArt frames that all name one diagramData relationship to `target`. */
const xlsxFrames = (target: string) => {
  const sa = smartArtParts(TREE)
  const drawingRels = sa.rels.map((rel) => (rel.type === REL.diagramData ? { ...rel, target } : rel))
  return buildXlsx({
    sheets: [{ name: 'S', rows: [['x']], drawing: xdr.smartArt().repeat(N), drawingRels }],
    extra: sa.files,
  })
}
/** A sheet ('x') with a text box ('Kutu') in its drawing, whose drawing relationship has `target`. */
const xlsxDrawing = (target: string) =>
  buildXlsx({
    sheets: [{ name: 'S', rows: [['x']], drawing: xdr.textBox(['Kutu']) }],
    extra: { 'xl/worksheets/_rels/sheet1.xml.rels': relsXml([{ id: 'rIdDr1', type: `${R}/drawing`, target }]) },
  })
/** A header or footer part with one paragraph. */
const storyXml = (root: 'hdr' | 'ftr', text: string) => `<w:${root} xmlns:w="${WML}">${w.para(text)}</w:${root}>`

describe('many references to one relationship: its target is resolved twice at most', () => {
  it(`XLSX: ${N} sheets`, async () => {
    const target = dotted('worksheets/sheet1.xml')
    const r = await read(xlsxSheets(target))
    expect([r.status, r.text, r.warnings, r.stats.sheets]).toEqual(['ok', 'S0\n\nx', [], 1])
    expect(resolutions(target)).toBe(2)
  })
  it(`XLSX: ${N} sheets that name two relationships in turn`, async () => {
    const [one, two] = [dotted('worksheets/sheet1.xml'), dotted('worksheets/sheet2.xml')]
    const sheets = Array.from({ length: N }, (_, i) => sheetXml(`S${i}`, i % 2 === 0 ? 'rIdS1' : 'rIdS2')).join('')
    const r = await read(
      xlsxOf(sheets, [
        { id: 'rIdS1', type: `${R}/worksheet`, target: one },
        { id: 'rIdS2', type: `${R}/worksheet`, target: two },
        STRINGS,
      ]),
    )
    expect([r.status, r.text, r.warnings]).toEqual(['ok', 'S0\n\nx\n\nS1\n\ny', []])
    expect([resolutions(one), resolutions(two)]).toEqual([2, 2])
  })
  it('XLSX: a part probed for an excluded hidden sheet is still read for a visible sheet that names the same relationship', async () => {
    const target = dotted('worksheets/sheet1.xml')
    const sheets = sheetXml('Gizli', 'rIdS1', ' state="hidden"') + sheetXml('Görünür', 'rIdS1')
    const bytes = xlsxOf(sheets, [{ id: 'rIdS1', type: `${R}/worksheet`, target }, STRINGS])
    const off = await read(bytes)
    expect([off.status, off.text, off.hidden.sheets, off.warnings]).toEqual(['ok', 'Görünür\n\nx', 1, []])
    const on = await read(bytes, { include: { hidden: true } })
    expect([on.status, on.text, on.hidden.sheets, on.warnings]).toEqual(['ok', 'Gizli\n\nx', 1, []])
    expect(resolutions(target)).toBe(2 + 2)
  })
  it(`XLSB: ${N} sheets`, async () => {
    const target = dotted('worksheets/sheet1.bin')
    const r = await read(xlsbSheets(target))
    expect([r.status, r.inputFormat, r.text, r.warnings, r.stats.sheets]).toEqual(['ok', 'xlsb', 'S0\n\nx', [], 1])
    expect(resolutions(target)).toBe(2)
  })
  it(`PPTX: ${N} slide ids (resolved once: the slide list acts on a relationship once)`, async () => {
    const target = dotted('slides/slide1.xml')
    const r = await read(pptxSlides(target))
    expect([r.status, r.text, r.warnings, r.stats.slides]).toEqual(['ok', 'A', [], 1])
    expect(resolutions(target)).toBe(1)
  })
  it.each([
    ['header', 'hdr'],
    ['footer', 'ftr'],
  ] as const)(`DOCX: ${N} sections that name one %s by each of its three types`, async (kind, root) => {
    const target = dotted(`${kind}1.xml`)
    const refs = ['default', 'first', 'even'].map((type) => `<w:${kind}Reference w:type="${type}" r:id="rIdX"/>`)
    const r = await read(
      buildDocx({
        body: Array.from({ length: N }, (_, i) => w.p(w.r(`b${i}`), `<w:sectPr>${refs.join('')}</w:sectPr>`)).join(''),
        rels: [{ id: 'rIdX', type: DOCX_REL[kind], target }],
        parts: { [`word/${kind}1.xml`]: storyXml(root, 'Tekrar') },
      }),
    )
    expect([r.status, r.warnings]).toEqual(['ok', []])
    expect(r.blocks.filter((b) => b.source.part === kind).map((b) => b.text)).toEqual(['Tekrar'])
    expect(resolutions(target)).toBe(2)
  })
  it('DOCX: 200 footnotes relationships with one target are resolved once each, and the part is read once', async () => {
    const target = dotted('footnotes.xml')
    const r = await read(
      buildDocx({
        body: w.para('x'),
        footnotes: `<w:footnote w:id="1">${w.para('Dipnot')}</w:footnote>`,
        parts: {
          'word/_rels/document.xml.rels': relsXml(
            Array.from({ length: 200 }, (_, i) => ({ id: `rId${i}`, type: DOCX_REL.footnotes as string, target })),
          ),
        },
      }),
    )
    expect([r.status, r.text, r.warnings]).toEqual(['ok', 'x\n\nDipnot', []])
    expect(resolutions(target)).toBe(200)
  })
  it(`PPTX: ${N} SmartArt frames`, async () => {
    const target = dotted('../diagrams/data1.xml')
    const r = await read(pptxFrames(target))
    expect([r.status, r.text, r.warnings]).toEqual(['ok', 'T\n\nBir\n\nİki', []])
    expect(resolutions(target)).toBe(2)
  })
  it(`DOCX: ${N} SmartArt frames (resolved once: a story's diagrams are read by relationship)`, async () => {
    const target = dotted('diagrams/data1.xml')
    const r = await read(docxFrames(target))
    expect([r.status, r.warnings]).toEqual(['ok', []])
    expect(r.blocks.map((b) => b.text)).toEqual(['a', 'Bir', 'İki'])
    expect(resolutions(target)).toBe(1)
  })
  it(`XLSX: ${N} SmartArt frames of a sheet drawing`, async () => {
    const target = dotted('../diagrams/data1.xml')
    const r = await read(xlsxFrames(target))
    expect([r.status, r.text, r.warnings]).toEqual(['ok', 'S\n\nx\n\nBir\n\nİki', []])
    expect(resolutions(target)).toBe(2)
  })
  it('XLSX: the drawing relationship of a worksheet (resolved once: a sheet names its drawing once)', async () => {
    const target = dotted('../drawings/drawing1.xml')
    const r = await read(xlsxDrawing(target))
    expect([r.status, r.text, r.warnings]).toEqual(['ok', 'S\n\nx\n\nKutu', []])
    expect(resolutions(target)).toBe(1)
  })
})
