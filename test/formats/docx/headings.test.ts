import type { ExtractOptions } from '../../../src/api/types.ts'
import { asFailure, asSuccess } from '../../helpers/common.ts'
import { DOCX_REL, type DocxSpec, w } from '../../helpers/docx.ts'
import { readDocument } from '../../helpers/read.ts'

const read = async (spec: DocxSpec, opts?: ExtractOptions) => asSuccess(await readDocument(spec, opts))
const style = (id: string, inner: string, isDefault?: boolean) => w.style('paragraph', id, inner, isDefault)
const name = (v: string) => `<w:name w:val="${v}"/>`
const lvl = (n: number) => `<w:pPr><w:outlineLvl w:val="${n}"/></w:pPr>`
const pStyle = (id: string) => `<w:pStyle w:val="${id}"/>`
const kinds = async (spec: DocxSpec, opts?: ExtractOptions) =>
  (await read(spec, opts)).blocks.map((b) => (b.kind === 'heading' ? `h${b.level}:${b.text}` : `${b.kind}:${b.text}`))

it('finds headings by outlineLvl and built-in name through basedOn, never by styleId (DOCX-08, DOCX-09, D1)', async () => {
  const styles =
    style('Normal', name('Normal'), true) +
    style('Heading1', name('Gövde Metni')) +
    style('Balk1', `${name('heading 1')}<w:basedOn w:val="Normal"/>`) +
    style('berschrift2', name('Heading 2')) +
    style('Titre', name('Title')) +
    style('Ozel', name('Rapor Başlığı') + lvl(2)) +
    style('AltBaslik', `${name('Bölüm')}<w:basedOn w:val="Balk1"/>`)
  const body = ['Heading1', 'Balk1', 'berschrift2', 'Titre', 'Ozel', 'AltBaslik']
    .map((id, i) => w.para(`t${i}`, pStyle(id)))
    .join('')
  expect(await kinds({ styles, body })).toEqual(['paragraph:t0', 'h1:t1', 'h2:t2', 'h1:t3', 'h3:t4', 'h1:t5'])
})
it('the outlineLvl of the paragraph comes first, then that of the chain; 9 is body text', async () => {
  const styles =
    style('Balk3', name('heading 3')) +
    style('Duz', name('heading 2') + lvl(9)) +
    style('Alt', `${name('Not')}<w:basedOn w:val="Duz"/>${lvl(4)}`)
  const body =
    w.para('a', `${pStyle('Balk3')}<w:outlineLvl w:val="9"/>`) +
    w.para('b', '<w:outlineLvl w:val="1"/>') +
    w.para('c', pStyle('Duz')) +
    w.para('d', pStyle('Alt')) +
    w.para('e', '<w:outlineLvl w:val="12"/>')
  expect(await kinds({ styles, body })).toEqual(['paragraph:a', 'h2:b', 'paragraph:c', 'h5:d', 'paragraph:e'])
})
it('a paragraph without pStyle, or with an unknown one, takes the default paragraph style', async () => {
  const styles = style('Varsayilan', name('Normal') + lvl(0), true)
  expect(await kinds({ styles, body: w.para('a') + w.para('b', pStyle('Yok')) })).toEqual(['h1:a', 'h1:b'])
})
it('gives body blocks the headings above them as path (spec §7.2)', async () => {
  const styles = style('B1', name('heading 1')) + style('B2', name('heading 2'))
  const r = await read({
    styles,
    body:
      w.para('Giriş', pStyle('B1')) +
      w.para('Amaç', pStyle('B2')) +
      w.para('metin') +
      w.para('Sonuç', pStyle('B1')) +
      w.para('son'),
  })
  expect(r.blocks.map((b) => b.path)).toEqual([[], ['Giriş'], ['Giriş', 'Amaç'], [], ['Sonuç']])
})
it('a basedOn cycle ends the chain; a chain longer than maxXmlDepth is LIMIT_EXCEEDED', async () => {
  const cycle = style('A', `${name('a')}<w:basedOn w:val="B"/>`) + style('B', `${name('b')}<w:basedOn w:val="A"/>`)
  expect(await kinds({ styles: cycle, body: w.para('x', pStyle('A')) })).toEqual(['paragraph:x'])
  const long = Array.from({ length: 40 }, (_, i) =>
    style(`S${i}`, name(`s${i}`) + (i > 0 ? `<w:basedOn w:val="S${i - 1}"/>` : '')),
  ).join('')
  expect(
    asFailure(await readDocument({ styles: long, body: w.para('x') }, { limits: { maxXmlDepth: 32 } })).error,
  ).toMatchObject({
    code: 'LIMIT_EXCEEDED',
    limit: 'maxXmlDepth',
    part: 'word/styles.xml',
  })
})
it('uses style ids only as map keys (__proto__, constructor, toString)', async () => {
  const styles =
    style('__proto__', name('heading 1')) + style('constructor', `${name('heading 2')}<w:basedOn w:val="__proto__"/>`)
  const body = w.para('a', pStyle('__proto__')) + w.para('b', pStyle('constructor')) + w.para('c', pStyle('toString'))
  expect(await kinds({ styles, body })).toEqual(['h1:a', 'h2:b', 'paragraph:c'])
})
it('a styles part that cannot be read is skipped and the body is read without its styles (DOCX-39)', async () => {
  const body = w.para('a', pStyle('B1'))
  expect(
    await readDocument({ styles: style('B1', name('heading 1')), parts: { 'word/styles.xml': '<w:styles' }, body }),
  ).toMatchObject({
    status: 'partial',
    text: 'a',
    blocks: [{ kind: 'paragraph' }],
    warnings: [{ code: 'PART_SKIPPED', part: 'word/styles.xml' }],
  })
  const wrongRoot = '<w:numbering xmlns:w="http://schemas.openxmlformats.org/wordprocessingml/2006/main"/>'
  expect(await readDocument({ styles: '', parts: { 'word/styles.xml': wrongRoot }, body })).toMatchObject({
    status: 'partial',
    warnings: [
      {
        code: 'PART_SKIPPED',
        part: 'word/styles.xml',
        message: 'The part could not be read and was skipped: Unexpected root element <w:numbering>',
      },
    ],
  })
})

describe('choices the rules leave open', () => {
  const stylesXml = (inner: string) =>
    `<w:styles xmlns:w="http://schemas.openxmlformats.org/wordprocessingml/2006/main">${inner}</w:styles>`

  it('the last style marked default is the default paragraph style; w:default "off" is not a mark', async () => {
    const styles =
      style('A', name('a') + lvl(0), true) +
      style('B', name('b') + lvl(1), true) +
      `<w:style w:type="paragraph" w:default="off" w:styleId="C">${name('c')}${lvl(2)}</w:style>`
    expect(await kinds({ styles, body: w.para('x') })).toEqual(['h2:x'])
  })
  it('styles are keyed by type and id: no w:type is a paragraph style, no w:styleId is left out, a repeat is ignored', async () => {
    const styles =
      `<w:style w:styleId="T">${name('heading 3')}</w:style>` +
      `<w:style w:type="paragraph" w:default="1">${name('heading 1')}</w:style>` +
      w.style('character', 'K', name('heading 1')) +
      style('D', name('heading 4')) +
      style('D', name('heading 5'), true)
    const body = w.para('a', pStyle('T')) + w.para('b') + w.para('c', pStyle('K')) + w.para('d', pStyle('D'))
    expect(await kinds({ styles, body })).toEqual(['h3:a', 'paragraph:b', 'paragraph:c', 'h4:d'])
  })
  it('a chain ends at its last known basedOn: it does not go on to the default paragraph style', async () => {
    const styles =
      style('Normal', name('Normal') + lvl(0), true) +
      style('X', name('x')) +
      style('Y', `${name('y')}<w:basedOn w:val="Yok"/>`)
    const body = w.para('a', pStyle('X')) + w.para('b', pStyle('Y')) + w.para('c')
    expect(await kinds({ styles, body })).toEqual(['paragraph:a', 'paragraph:b', 'h1:c'])
  })
  it('reads outlineLvl as an integer: white space around it (trim), a sign and leading zeros are allowed', async () => {
    const own = (v: string) => `<w:outlineLvl w:val="${v}"/>`
    const styles = style('S', `${name('s')}<w:pPr>${own(' 4 ')}</w:pPr>`)
    const body =
      w.para('a', own(' 1 ')) +
      w.para('b', own('+2')) +
      w.para('c', own('03')) +
      w.para('d', own('1.0')) +
      w.para('e', own('-1')) +
      w.para('f', own('')) +
      w.para('g', pStyle('S')) +
      w.para('h', own('\u00A02\u00A0'))
    expect(await kinds({ styles, body })).toEqual([
      'h2:a',
      'h3:b',
      'h4:c',
      'paragraph:d',
      'paragraph:e',
      'paragraph:f',
      'h5:g',
      'h3:h',
    ])
  })
  it('the first pStyle with a value and the first valid outlineLvl count, in a paragraph and in a style', async () => {
    const styles =
      style('B1', name('heading 1')) +
      style('B2', name('heading 2')) +
      style('S', `${name('s')}<w:pPr><w:outlineLvl w:val="12"/><w:outlineLvl w:val="1"/></w:pPr>`) +
      style('N', name('Gövde') + name('heading 1'))
    const body =
      w.para('a', '<w:outlineLvl w:val="x"/><w:outlineLvl w:val="2"/><w:outlineLvl w:val="5"/>') +
      w.para('b', pStyle('B1') + pStyle('B2')) +
      w.para('c', `<w:pStyle/>${pStyle('B2')}`) +
      w.para('d', pStyle('S')) +
      w.para('e', pStyle('N'))
    expect(await kinds({ styles, body })).toEqual(['h3:a', 'h1:b', 'h2:c', 'h2:d', 'paragraph:e'])
  })
  it('built-in names: Title ignores case and surrounding white space too; other spellings are not built-in', async () => {
    const ids = ['A', 'B', 'C', 'D', 'E', 'F', 'G', 'H']
    const names = [
      '  TITLE ',
      'HEADING 9',
      'heading 10',
      'heading 0',
      'heading  1',
      'heading1',
      'Subtitle',
      '\u00A0heading 3\u00A0',
    ]
    const styles = ids.map((id, i) => style(id, name(names[i] as string))).join('')
    const body = ids.map((id) => w.para(id, pStyle(id))).join('')
    expect(await kinds({ styles, body })).toEqual([
      'h1:A',
      'h9:B',
      'paragraph:C',
      'paragraph:D',
      'paragraph:E',
      'paragraph:F',
      'paragraph:G',
      'h3:H',
    ])
  })
  it('a chain of maxXmlDepth styles is read; one more, in a line or a cycle, is LIMIT_EXCEEDED', async () => {
    const chain = (n: number, cyclic = false) =>
      Array.from({ length: n }, (_, i) => {
        const parent = i > 0 ? `S${i - 1}` : cyclic ? `S${n - 1}` : undefined
        return style(`S${i}`, name(i === 0 ? 'heading 2' : `s${i}`) + (parent ? `<w:basedOn w:val="${parent}"/>` : ''))
      }).join('')
    const opts = { limits: { maxXmlDepth: 32 } }
    expect(await kinds({ styles: chain(32), body: w.para('x', pStyle('S31')) }, opts)).toEqual(['h2:x'])
    expect(await kinds({ styles: chain(32, true), body: w.para('x', pStyle('S31')) }, opts)).toEqual(['h2:x'])
    for (const styles of [chain(33), chain(33, true)])
      expect(asFailure(await readDocument({ styles, body: w.para('x') }, opts)).error).toMatchObject({
        code: 'LIMIT_EXCEEDED',
        message: 'Style chains are longer than maxXmlDepth (32)',
        limit: 'maxXmlDepth',
        part: 'word/styles.xml',
      })
  })
  it("reads a paragraph's properties only from its own w:pPr: not from old properties or a text box's paragraphs", async () => {
    const styles = style('B1', name('heading 1')) + style('B2', name('heading 2'))
    const box = `<w:r><w:pict><v:shape><v:textbox><w:txbxContent>${w.para('kutu', pStyle('B1'))}</w:txbxContent></v:textbox></v:shape></w:pict></w:r>`
    const body =
      w.para('eski', `<w:pPrChange w:id="1" w:author="a"><w:pPr>${pStyle('B1')}</w:pPr></w:pPrChange>`) +
      w.p(box + w.r('metin'), pStyle('B2'))
    expect(await kinds({ styles, body })).toEqual(['paragraph:eski', 'h2:metin', 'h1:kutu'])
  })
  it("the main part's relationships that cannot be read are skipped and the body is read without styles", async () => {
    const r = await readDocument({
      styles: style('B1', name('heading 1')),
      parts: { 'word/_rels/document.xml.rels': '<Relationships' },
      body: w.para('a', pStyle('B1')),
    })
    expect(r).toMatchObject({
      status: 'partial',
      blocks: [{ kind: 'paragraph', text: 'a' }],
      warnings: [{ code: 'PART_SKIPPED', part: 'word/_rels/document.xml.rels' }],
    })
  })
  it('the styles part is the target of the first internal relationship of type styles', async () => {
    const rels = [
      {
        id: 'rIdE',
        type: 'http://schemas.microsoft.com/office/2007/relationships/stylesWithEffects',
        target: 'stil-b.xml',
      },
      { id: 'rIdX', type: DOCX_REL.styles, target: 'https://example.com/styles.xml', external: true },
      { id: 'rIdA', type: DOCX_REL.styles, target: 'stil-a.xml' },
      { id: 'rIdB', type: DOCX_REL.styles, target: 'stil-b.xml' },
    ]
    const parts = {
      'word/stil-a.xml': stylesXml(style('B', name('heading 1'))),
      'word/stil-b.xml': stylesXml(style('B', name('heading 2'))),
    }
    expect(await kinds({ rels, parts, body: w.para('x', pStyle('B')) })).toEqual(['h1:x'])
  })
})
it('a heading is one line: a line break in it becomes a space, in its text and in the path', async () => {
  const r = await read({
    body:
      w.p('<w:r><w:t>Bölüm 1</w:t><w:br/><w:t>Genel Hükümler</w:t></w:r>', '<w:outlineLvl w:val="0"/>') +
      w.p('<w:r><w:t>satır</w:t><w:br/><w:t>sonu</w:t></w:r>'),
  })
  expect(r.blocks.map((b) => [b.kind, b.text, b.path])).toEqual([
    ['heading', 'Bölüm 1 Genel Hükümler', []],
    ['paragraph', 'satır\nsonu', ['Bölüm 1 Genel Hükümler']],
  ])
})
