import type { ExtractOptions } from '../../../src/api/types.ts'
import { opcReader } from '../../../src/core/run.ts'
import { readDocx } from '../../../src/formats/docx/read.ts'
import { asFailure, asSuccess, DOCX_MAIN } from '../../helpers/common.ts'
import { DOCX_REL, type DocxSpec, docxFiles, w } from '../../helpers/docx.ts'
import { CORE } from '../../helpers/pptx.ts'
import { extractWith, readDocument } from '../../helpers/read.ts'
import { zip } from '../../helpers/zip.ts'

const read = async (spec: DocxSpec, opts?: ExtractOptions) => asSuccess(await readDocument(spec, opts))
const texts = async (spec: DocxSpec, opts?: ExtractOptions) => (await read(spec, opts)).blocks.map((b) => b.text)
const body = { format: 'docx', part: 'body' } as const

it('reads the body paragraphs in order, one block each (DOCX-01)', async () => {
  const r = await read({ body: w.para('Merhaba') + w.p(w.r('Dün') + w.r('ya')) + w.p() })
  expect(r).toMatchObject({ status: 'ok', text: 'Merhaba\n\nDünya', warnings: [] })
  expect(r.blocks).toEqual([
    { kind: 'paragraph', text: 'Merhaba', path: [], source: body },
    { kind: 'paragraph', text: 'Dünya', path: [], source: body },
  ])
})
it('breaks, tabs and hyphens (DOCX-05, DOCX-32, DOCX-33, D9, D12)', async () => {
  expect(
    await texts({
      body:
        w.p(
          '<w:r><w:t>sütun</w:t><w:br w:type="column"/><w:t>sonu</w:t><w:br w:type="page"/><w:t>sayfa</w:t><w:cr/><w:t>so</w:t><w:lastRenderedPageBreak/><w:t>n</w:t></w:r>',
        ) +
        w.p(
          '<w:r><w:t>Ad</w:t><w:tab/><w:t>Soyad</w:t><w:ptab w:relativeTo="margin" w:alignment="right" w:leader="none"/><w:t>1</w:t></w:r>',
          '<w:tabs><w:tab w:val="left" w:pos="720"/></w:tabs>',
        ) +
        w.p('<w:r><w:t>e</w:t><w:noBreakHyphen/><w:t>posta</w:t><w:softHyphen/><w:t>lar</w:t></w:r>'),
    }),
  ).toEqual(['sütun\nsonu\nsayfa\nson', 'Ad Soyad 1', 'e-postalar'])
})
it('leaves out deleted and moved-from text, ruby readings and old properties; keeps insertions (DOCX-02, D5, D7)', async () => {
  const p = w.p(
    w.r('Kabul ') +
      '<w:ins w:id="1" w:author="a"><w:r><w:t>eklenen </w:t></w:r></w:ins>' +
      '<w:del w:id="2" w:author="a"><w:r><w:delText>silinen </w:delText></w:r></w:del>' +
      '<w:moveFrom w:id="3" w:author="a"><w:r><w:t>taşınan </w:t></w:r></w:moveFrom>' +
      '<w:moveTo w:id="4" w:author="a"><w:r><w:t>taşındı </w:t></w:r></w:moveTo>' +
      '<w:r><w:ruby><w:rubyPr/><w:rt><w:r><w:t>かん</w:t></w:r></w:rt><w:rubyBase><w:r><w:t>漢</w:t></w:r></w:rubyBase></w:ruby></w:r>' +
      '<w:r><w:rPr><w:rPrChange w:id="5" w:author="a"><w:rPr><w:b/></w:rPr></w:rPrChange></w:rPr><w:t>son</w:t></w:r>',
    '<w:pPrChange w:id="6" w:author="a"><w:pPr/></w:pPrChange>',
  )
  expect((await read({ body: p })).text).toBe('Kabul eklenen taşındı 漢son')
})
it('turns w:sym into Unicode (DOCX-04, D5)', async () => {
  const r = await read({
    body: w.p(
      '<w:r><w:sym w:font="Symbol" w:char="F061"/><w:sym w:font="Wingdings" w:char="F0FC"/><w:sym w:font="Arial" w:char="20AC"/></w:r>',
    ),
  })
  expect(r.text).toBe('α✓€')
})
it('reads w:sym characters of Wingdings and Wingdings 2, and leaves U+FFFD for a symbol it has no character for (DOCX-8)', async () => {
  const sym = (font: string, char: string) => `<w:r><w:sym w:font="${font}" w:char="${char}"/></w:r>`
  const body = w.p(
    w.r('Tamam ') +
      sym('Wingdings', 'F04A') +
      w.r(' bkz. ') +
      sym('Wingdings', 'F0E0') +
      sym('Wingdings 2', 'F052') +
      sym('Webdings', 'F061') +
      sym('Wingdings 3', 'F07D'),
  )
  expect(await texts({ body })).toEqual(['Tamam ☺ bkz. →☑��'])
})
it('a run whose own font is a symbol font writes its characters through that font (DOCX-8)', async () => {
  const run = (rFonts: string, text: string) =>
    `<w:r><w:rPr><w:rFonts ${rFonts}/></w:rPr><w:t xml:space="preserve">${text}</w:t></w:r>`
  const both = (font: string) => `w:ascii="${font}" w:hAnsi="${font}"`
  const body = w.p(
    w.r('açı ') +
      run(both('Symbol'), 'a + b') +
      w.r(' ve ') +
      run('w:hAnsi="Wingdings"', 'J') +
      run(both('Wingdings'), '') +
      run(both('Arial'), 'a') +
      run('w:cs="Symbol" w:eastAsia="Symbol"', 'a'),
  )
  expect(await texts({ body })).toEqual(['açı α + β ve J✓aa'])
})
it('each character of a run takes the symbol font of its range: w:ascii up to U+007F, w:hAnsi above (DOCX-8)', async () => {
  const one = (rFonts: string, text: string) =>
    texts({ body: w.p(`<w:r><w:rPr><w:rFonts ${rFonts}/></w:rPr><w:t xml:space="preserve">${text}</w:t></w:r>`) })
  // Symbol for ASCII, Times New Roman above: the letters are Greek, é stays é as Word shows it.
  expect(await one('w:ascii="Symbol" w:hAnsi="Times New Roman"', 'aé b')).toEqual(['αé β'])
  // The other way round: the letters stay, ¥ (0xA5) and U+F061 are Symbol's ∞ and α.
  expect(await one('w:ascii="Times New Roman" w:hAnsi="Symbol"', 'a¥\uF061')).toEqual(['a∞α'])
  // Symbol for both: every character goes through it, as before.
  expect(await one('w:ascii="Symbol" w:hAnsi="Symbol"', 'aé¥\uF061')).toEqual(['α�∞α'])
  // An absent attribute leaves its range the font of the style, which is not read: no symbol font there.
  expect(await one('w:ascii="Symbol"', 'aé\uF061')).toEqual(['αé\uF061'])
  expect(await one('w:hAnsi="Wingdings"', 'J\uF04A')).toEqual(['J☺'])
})
it('takes the visible text of hyperlinks (DOCX-15)', async () => {
  const r = await read({
    body: w.p(
      '<w:hyperlink r:id="rIdLink"><w:r><w:t>site</w:t></w:r></w:hyperlink><w:fldSimple w:instr=" HYPERLINK &quot;https://example.com&quot; "><w:r><w:t> bağlantı</w:t></w:r></w:fldSimple>',
    ),
    rels: [{ id: 'rIdLink', type: DOCX_REL.hyperlink, target: 'https://example.com/', external: true }],
  })
  expect(r.text).toBe('site bağlantı')
})
it('descends into wrappers it does not know (D02) and skips ignorable ones', async () => {
  const known = await read({
    body: '<w:customXml w:element="musteri"><w:p><w:customXml w:element="ad"><w:r><w:t>Ayşe</w:t></w:r></w:customXml><w:smartTag w:element="place"><w:r><w:t> İzmir</w:t></w:r></w:smartTag><x:wrap xmlns:x="urn:example:x"><w:r><w:t>!</w:t></w:r></x:wrap></w:p></w:customXml>',
  })
  expect(known.text).toBe('Ayşe İzmir!')
  const ignorable = await read({
    documentAttrs: 'xmlns:x="urn:example:x" mc:Ignorable="x"',
    body: w.p(`${w.r('a')}<x:wrap><w:r><w:t>b</w:t></w:r></x:wrap>`),
  })
  expect(ignorable.text).toBe('a')
})
it.each([
  DOCX_MAIN,
  'application/vnd.ms-word.document.macroEnabled.main+xml',
  'application/vnd.openxmlformats-officedocument.wordprocessingml.template.main+xml',
  'application/vnd.ms-word.template.macroEnabledTemplate.main+xml',
])('reads the main part of content type %s (DOCX-40)', async (mainType) => {
  expect((await read({ body: w.para('Merhaba'), mainType })).text).toBe('Merhaba')
})
it('finds the main part through _rels/.rels, and at the standard path without a content type (DOCX-01, DOCX-40)', async () => {
  expect((await read({ body: w.para('başka yol'), mainPart: 'word/main.xml' })).text).toBe('başka yol')
  expect((await read({ body: w.para('Override yok'), mainType: null })).text).toBe('Override yok')
})
it('reads documents written by other producers (Review Focus 3)', async () => {
  const files = docxFiles({ body: '' })
  files['word/document.xml'] =
    '<ns0:document xmlns:ns0="http://schemas.openxmlformats.org/wordprocessingml/2006/main"><ns0:body><ns0:p><ns0:r><ns0:t>python-docx</ns0:t></ns0:r></ns0:p></ns0:body></ns0:document>'
  files['_rels/.rels'] = String(files['_rels/.rels']).replace(
    'Target="word/document.xml"',
    'Target="/word/document.xml"',
  )
  const other = asSuccess(await extractWith({ docx: opcReader(readDocx) }, zip(files)))
  expect([other.text, other.warnings]).toEqual(['python-docx', []])
  const strict = await read({
    body: w.para('Strict') + w.p('<w:hyperlink r:id="rIdLink"><w:r><w:t>bağ</w:t></w:r></w:hyperlink>'),
    strict: true,
    rels: [{ id: 'rIdLink', type: DOCX_REL.hyperlink, target: 'https://example.com/', external: true }],
  })
  expect([strict.text, strict.warnings]).toEqual(['Strict\n\nbağ', []])
})
it('a document with only pictures and section breaks is empty (Review Focus 5)', async () => {
  const picture =
    '<w:r><w:drawing><wp:inline><a:graphic><a:graphicData uri="http://schemas.openxmlformats.org/drawingml/2006/picture"><pic:pic/></a:graphicData></a:graphic></wp:inline></w:drawing></w:r>'
  const r = await read({ body: `${w.p(picture)}${w.p('', '<w:sectPr/>')}<w:sectPr/>` })
  expect(r).toMatchObject({ status: 'empty', text: '', blocks: [], warnings: [], hidden: { found: false } })
})
it('reads the document properties', async () => {
  const app =
    '<Properties xmlns="http://schemas.openxmlformats.org/officeDocument/2006/extended-properties"><Application>Microsoft Office Word</Application><Pages>3</Pages><Words>120</Words></Properties>'
  const r = await read({ body: w.para('x'), core: CORE('Rapor', 'Ayşe'), app })
  expect(r.metadata).toEqual({
    title: 'Rapor',
    author: 'Ayşe',
    application: 'Microsoft Office Word',
    pages: 3,
    words: 120,
  })
})
it('a main part with another root element, or not well-formed, is CORRUPT', async () => {
  const files = docxFiles({ body: '' })
  files['word/document.xml'] = '<w:body xmlns:w="http://schemas.openxmlformats.org/wordprocessingml/2006/main"/>'
  expect(asFailure(await extractWith({ docx: opcReader(readDocx) }, zip(files))).error).toMatchObject({
    code: 'CORRUPT',
    part: 'word/document.xml',
    message: 'Unexpected root element <w:body>',
  })
  files['word/document.xml'] =
    '<w:document xmlns:w="http://schemas.openxmlformats.org/wordprocessingml/2006/main"><w:body>'
  expect(asFailure(await extractWith({ docx: opcReader(readDocx) }, zip(files))).error).toMatchObject({
    code: 'CORRUPT',
    part: 'word/document.xml',
  })
})
it('property containers give no text, whatever they hold (spec §8.3)', async () => {
  const containers = [
    'pPr',
    'rPr',
    'tblPr',
    'tblPrEx',
    'trPr',
    'tcPr',
    'sectPr',
    'tblGrid',
    'rubyPr',
    'sdtPr',
    'sdtEndPr',
  ]
  const inner = '<w:r><w:t>x</w:t><w:tab/><w:br/><w:sym w:char="0041"/></w:r><w:t>y</w:t><w:noBreakHyphen/>'
  const body = w.p(containers.map((c) => `<w:${c}>${inner}</w:${c}>`).join('') + w.r('görünen'))
  expect(await texts({ body })).toEqual(['görünen'])
})

describe('choices the rules leave open', () => {
  it('takes w:t text as written, xml:space or not', async () => {
    expect(await texts({ body: w.p(`${w.r('x')}<w:r><w:t> y </w:t></w:r>${w.r('z')}`) })).toEqual(['x y z'])
  })
  it('reads no text outside a paragraph', async () => {
    const body = `<w:r><w:t>dışarıda</w:t><w:tab/></w:r>${w.para('içeride')}<w:t>son</w:t><w:sym w:char="0041"/>`
    expect(await texts({ body })).toEqual(['içeride'])
  })
  it('reads only the w:body of w:document', async () => {
    const files = docxFiles({ body: w.para('gövde') })
    files['word/document.xml'] = String(files['word/document.xml']).replace(
      '<w:body>',
      `<w:background w:color="FFFFFF">${w.para('arka plan')}</w:background><w:body>`,
    )
    expect(asSuccess(await extractWith({ docx: opcReader(readDocx) }, zip(files))).text).toBe('gövde')
  })
  it('every error of the main part fails the document with its own code: missing is CORRUPT, too deep LIMIT_EXCEEDED', async () => {
    const files = docxFiles({ body: w.para('x') })
    delete files['word/document.xml']
    expect(asFailure(await extractWith({ docx: opcReader(readDocx) }, zip(files))).error).toEqual({
      code: 'CORRUPT',
      message: 'Part not found',
      part: 'word/document.xml',
    })
    const deep = `${'<w:customXml>'.repeat(10)}${w.para('x')}${'</w:customXml>'.repeat(10)}`
    const r = asFailure(await readDocument({ body: deep }, { limits: { maxXmlDepth: 8 } }))
    expect(r.error).toMatchObject({ code: 'LIMIT_EXCEEDED', limit: 'maxXmlDepth', part: 'word/document.xml' })
  })
  it('a paragraph inside a paragraph is a paragraph of its own: after it in a text box, else before it', async () => {
    const box = `<w:r><w:pict><v:shape><v:textbox><w:txbxContent>${w.para('Kutu')}</w:txbxContent></v:textbox></v:shape></w:pict></w:r>`
    expect(await texts({ body: w.p(w.r('Çapa ') + box + w.r('devam')) })).toEqual(['Çapa devam', 'Kutu'])
    // Outside a text box (not schema-valid): written when it ends, before the paragraph around it, which goes on.
    const link = `<w:hyperlink w:anchor="x">${w.para('iç')}</w:hyperlink>`
    expect(await texts({ body: w.p(w.r('dış ') + link + w.r('son')) })).toEqual(['iç', 'dış son'])
  })
})
it('reads character references written with leading zeros (CEK-23)', async () => {
  expect(await texts({ body: w.p('<w:r><w:t>x&#0000000065;y&#x0000000041;z</w:t></w:r>') })).toEqual(['xAyAz'])
})
