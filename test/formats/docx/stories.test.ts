import type { ExtractOptions, ExtractSuccess } from '../../../src/api/types.ts'
import { Numbering } from '../../../src/formats/docx/numbering.ts'
import { type StoryEnv, StoryReader } from '../../../src/formats/docx/story.ts'
import { StyleSheet } from '../../../src/formats/docx/styles.ts'
import type { WordprocSink } from '../../../src/formats/wordproc/builder.ts'
import { parseXml } from '../../../src/xml/parse.ts'
import { asSuccess, ctx, enc } from '../../helpers/common.ts'
import { DOCX_REL, type DocxSpec, docxFiles, w } from '../../helpers/docx.ts'
import { dataModelXml, SMARTART_REL_ID } from '../../helpers/pptx.ts'
import { readDocument } from '../../helpers/read.ts'

const read = async (spec: DocxSpec, opts?: ExtractOptions) => asSuccess(await readDocument(spec, opts))

const note = (id: string, text: string, type?: string) =>
  `<w:footnote${type === undefined ? '' : ` w:type="${type}"`} w:id="${id}"><w:p><w:r><w:footnoteRef/></w:r>${w.r(text)}</w:p></w:footnote>`
const sect = (refs: string) => `<w:sectPr>${refs}</w:sectPr>`
const ref = (kind: 'header' | 'footer', type: string, id: string) =>
  `<w:${kind}Reference w:type="${type}" r:id="${id}"/>`
const parts = (r: ExtractSuccess) => r.blocks.map((b) => `${b.source.part}:${b.text}`)
const FULL: DocxSpec = {
  body:
    w.p(`${w.r('Gövde')}<w:r><w:footnoteReference w:id="1"/></w:r>`) +
    sect(ref('header', 'default', 'rIdH1') + ref('footer', 'default', 'rIdF1')),
  footnotes: note('-1', '', 'separator') + note('0', '', 'continuationSeparator') + note('1', 'Dipnot'),
  endnotes: '<w:endnote w:id="1"><w:p><w:r><w:t>Sonnot</w:t></w:r></w:p></w:endnote>',
  comments:
    '<w:comment w:id="0" w:author="A"><w:p><w:r><w:annotationRef/></w:r><w:r><w:t>Yorum</w:t></w:r></w:p></w:comment>',
  headers: { rIdH1: w.para('Üst') },
  footers: { rIdF1: w.para('Alt') },
}

/** The namespace declaration of the parts these tests write by hand. */
const NS_W = 'xmlns:w="http://schemas.openxmlformats.org/wordprocessingml/2006/main"'
/** The relationship type of the document settings part (word/settings.xml). */
const SETTINGS_REL = DOCX_REL.styles.replace(/styles$/, 'settings')
/** A hidden paragraph mark: the paragraph joins the next one. */
const HIDDEN_MARK = '<w:rPr><w:vanish/></w:rPr>'
/** The parts of a settings part with `inner`, related as Word relates it. */
const settings = (inner: string): Pick<DocxSpec, 'rels' | 'parts' | 'overrides'> => ({
  rels: [{ id: 'rIdSettings', type: SETTINGS_REL, target: 'settings.xml' }],
  parts: { 'word/settings.xml': `<w:settings ${NS_W}>${inner}</w:settings>` },
  overrides: { 'word/settings.xml': 'application/vnd.openxmlformats-officedocument.wordprocessingml.settings+xml' },
})
const EVEN_ON = settings('<w:zoom w:percent="100"/><w:evenAndOddHeaders/>')
const TITLE = '<w:titlePg/>'

it('adds the other stories after the body in a fixed order (DOCX-16, DOCX-35)', async () => {
  expect(parts(await read(FULL, { include: { comments: true } }))).toEqual([
    'body:Gövde',
    'footnote:Dipnot',
    'endnote:Sonnot',
    'comment:Yorum',
    'header:Üst',
    'footer:Alt',
  ])
  expect((await read(FULL, { include: { comments: true } })).blocks.every((b) => b.path.length === 0)).toBe(true)
})
it('follows include: comments are off by default; footnotes and headersFooters turn parts off', async () => {
  expect(parts(await read(FULL))).toEqual([
    'body:Gövde',
    'footnote:Dipnot',
    'endnote:Sonnot',
    'header:Üst',
    'footer:Alt',
  ])
  expect(parts(await read(FULL, { include: { footnotes: false, headersFooters: false } }))).toEqual(['body:Gövde'])
  const hidden = await read({
    ...FULL,
    comments: `<w:comment w:id="0" w:author="A">${w.p(w.r('gizli', '<w:vanish/>'))}</w:comment>`,
  })
  expect(hidden.hidden.paragraphs).toBe(0)
})
it('a part that include turns off is not counted either: hidden text in notes, headers and footers', async () => {
  const hiddenText = w.p(w.r('gizli', '<w:vanish/>'))
  const spec: DocxSpec = {
    body: w.para('x') + sect(ref('header', 'default', 'rIdH1') + ref('footer', 'default', 'rIdF1')),
    footnotes: `<w:footnote w:id="1">${hiddenText}</w:footnote>`,
    endnotes: `<w:endnote w:id="1">${hiddenText}</w:endnote>`,
    headers: { rIdH1: hiddenText },
    footers: { rIdF1: hiddenText },
  }
  const counted = async (include: NonNullable<ExtractOptions['include']>) =>
    (await read(spec, { include })).hidden.paragraphs
  expect(await counted({})).toBe(4)
  expect(await counted({ footnotes: false })).toBe(2)
  expect(await counted({ headersFooters: false })).toBe(2)
  expect(await counted({ footnotes: false, headersFooters: false })).toBe(0)
})
it('knows separators and the continuation notice by w:type, not by id (DOCX-19)', async () => {
  const r = await read({
    body: w.para('x'),
    footnotes:
      note('0', 'Kimliği sıfır') +
      note('5', 'ayraç', 'separator') +
      note('6', 'devam', 'continuationSeparator') +
      note('7', 'devamı var', 'continuationNotice'),
    endnotes: `<w:endnote w:type="continuationNotice" w:id="1">${w.para('sonnot devamı')}</w:endnote>`,
  })
  expect(parts(r)).toEqual(['body:x', 'footnote:Kimliği sıfır'])
})
it('reads headers and footers by section, first → default → even, each part once, repeats dropped (DOCX-17, DOCX-18)', async () => {
  const body =
    w.p(
      w.r('Bölüm 1'),
      sect(
        ref('header', 'even', 'rIdHE') +
          ref('header', 'default', 'rIdHD') +
          ref('header', 'first', 'rIdHF') +
          ref('footer', 'default', 'rIdFD') +
          TITLE,
      ),
    ) +
    w.para('Bölüm 2') +
    sect(
      ref('header', 'default', 'rIdHD') + ref('header', 'first', 'rIdH2') + ref('footer', 'default', 'rIdF2') + TITLE,
    )
  const r = await read({
    body,
    headers: { rIdHE: w.para('Çift'), rIdHD: w.para('Varsayılan'), rIdHF: w.para('İlk'), rIdH2: w.para('Varsayılan') },
    footers: { rIdFD: w.para('Sayfa'), rIdF2: w.para('Varsayılan') },
    ...EVEN_ON,
  })
  expect(parts(r)).toEqual([
    'body:Bölüm 1',
    'body:Bölüm 2',
    'header:İlk',
    'header:Varsayılan',
    'header:Çift',
    'footer:Sayfa',
    'footer:Varsayılan',
  ])
})
it('a header reference without w:type, or with an unknown one, counts as default', async () => {
  const body =
    w.para('x') +
    sect(
      '<w:headerReference r:id="rIdA"/><w:headerReference w:type="first" r:id="rIdB"/><w:headerReference w:type="tuhaf" r:id="rIdC"/><w:titlePg/>',
    )
  const r = await read({ body, headers: { rIdA: w.para('Türsüz'), rIdB: w.para('İlk'), rIdC: w.para('Bilinmeyen') } })
  expect(parts(r)).toEqual(['body:x', 'header:İlk', 'header:Türsüz', 'header:Bilinmeyen'])
})
it('a glossary document (building blocks, AutoText) is never read', async () => {
  const glossary = `<w:glossaryDocument xmlns:w="http://schemas.openxmlformats.org/wordprocessingml/2006/main"><w:docParts><w:docPart><w:docPartBody>${w.para('AutoText')}</w:docPartBody></w:docPart></w:docParts></w:glossaryDocument>`
  const r = await read({
    body: w.para('Gövde'),
    mainType: 'application/vnd.openxmlformats-officedocument.wordprocessingml.template.main+xml',
    rels: [{ id: 'rIdG', type: DOCX_REL.glossaryDocument, target: 'glossary/document.xml' }],
    parts: { 'word/glossary/document.xml': glossary },
    overrides: {
      'word/glossary/document.xml':
        'application/vnd.openxmlformats-officedocument.wordprocessingml.document.glossary+xml',
    },
  })
  expect([r.text, r.warnings]).toEqual(['Gövde', []])
})
it('a field left open in the body does not hide the notes', async () => {
  const open = '<w:r><w:fldChar w:fldCharType="begin"/></w:r><w:r><w:instrText> REF x </w:instrText></w:r>'
  expect(parts(await read({ body: w.para('önce') + w.p(open), footnotes: note('1', 'Dipnot') }))).toEqual([
    'body:önce',
    'footnote:Dipnot',
  ])
})
it('skips a header it cannot find or read; the rest is read (DOCX-39)', async () => {
  const body =
    w.para('x') +
    sect(
      ref('header', 'default', 'rIdYok') +
        ref('header', 'first', 'rIdDis') +
        ref('header', 'default', 'rIdBozuk') +
        ref('footer', 'default', 'rIdF'),
    )
  const r = await readDocument({
    body,
    headers: { rIdBozuk: w.para('yarım') },
    footers: { rIdF: w.para('Alt') },
    parts: {
      'word/header-rIdBozuk.xml': '<w:hdr xmlns:w="http://schemas.openxmlformats.org/wordprocessingml/2006/main"><w:p>',
    },
    rels: [{ id: 'rIdDis', type: DOCX_REL.header, target: 'https://example.com/h.xml', external: true }],
  })
  expect(r).toMatchObject({ status: 'partial', text: 'x\n\nAlt' })
  // One warning for the rels part, with the first reason: the first header read is the `first` one, rIdDis.
  expect(asSuccess(r).warnings.map((x) => [x.code, x.part, x.message])).toEqual([
    [
      'PART_SKIPPED',
      'word/_rels/document.xml.rels',
      'The part could not be read and was skipped: Relationship rIdDis not found or not a header',
    ],
    [
      'PART_SKIPPED',
      'word/header-rIdBozuk.xml',
      expect.stringMatching(/^The part could not be read and was skipped: /),
    ],
  ])
})
it('names the reference that leads nowhere: a missing relationship, or one of another type (DOCX-39)', async () => {
  const skipped = (id: string, kind: string) => [
    'PART_SKIPPED',
    'word/_rels/document.xml.rels',
    `The part could not be read and was skipped: Relationship ${id} not found or not a ${kind}`,
  ]
  const warnings = async (spec: DocxSpec) => {
    const r = await read(spec)
    return [parts(r), r.warnings.map((x) => [x.code, x.part, x.message])]
  }
  expect(await warnings({ body: w.para('x') + sect(ref('header', 'default', 'rIdYok')) })).toEqual([
    ['body:x'],
    [skipped('rIdYok', 'header')],
  ])
  expect(await warnings({ body: w.para('x') + sect(ref('footer', 'default', 'rIdYok')) })).toEqual([
    ['body:x'],
    [skipped('rIdYok', 'footer')],
  ])
  // A footer's relationship named as a header: skipped as a header, read as the footer it is.
  expect(
    await warnings({
      body: w.para('x') + sect(ref('header', 'default', 'rIdF') + ref('footer', 'default', 'rIdF')),
      footers: { rIdF: w.para('Alt') },
    }),
  ).toEqual([['body:x', 'footer:Alt'], [skipped('rIdF', 'header')]])
  // The styles part's relationship named as a footer.
  expect(await warnings({ body: w.para('x') + sect(ref('footer', 'default', 'rIdStyles')), styles: '' })).toEqual([
    ['body:x'],
    [skipped('rIdStyles', 'footer')],
  ])
})
it('a footnotes part with another root element is skipped', async () => {
  const r = await readDocument({
    body: w.para('x'),
    footnotes: '',
    parts: {
      'word/footnotes.xml': '<w:endnotes xmlns:w="http://schemas.openxmlformats.org/wordprocessingml/2006/main"/>',
    },
  })
  expect(r).toMatchObject({
    status: 'partial',
    warnings: [
      {
        code: 'PART_SKIPPED',
        part: 'word/footnotes.xml',
        message: 'The part could not be read and was skipped: Unexpected root element <w:endnotes>',
      },
    ],
  })
})

describe('side parts that break and fields left open', () => {
  it('abandons a header part that breaks mid-table or mid-text-box: PART_SKIPPED, none of its blocks or counts, the later stories read', async () => {
    // Malformed where a table cell, and where a text box, is open: the header that breaks first has the text of the
    // header that comes last, so a broken story that counted as kept would drop that one as a repeat.
    const midTable = `<w:hdr ${NS_W}>${w.para('Aynı')}<w:tbl><w:tr><w:tc>${w.para('hücre')}</w:tr></w:tbl></w:hdr>`
    const midBox =
      `<w:hdr ${NS_W}>${w.p(w.r('gizli', '<w:vanish/>'))}${w.para('bekleyen', HIDDEN_MARK)}` +
      `<w:p>${w.r('çapa')}<w:r><w:txbxContent>${w.para('kutu')}</w:r></w:p></w:hdr>`
    const r = await read({
      body:
        w.para('x') +
        sect(
          ref('header', 'default', 'rIdT') +
            ref('header', 'default', 'rIdK') +
            ref('header', 'default', 'rIdA') +
            ref('footer', 'default', 'rIdF'),
        ),
      footnotes: note('1', 'Dipnot'),
      headers: { rIdT: '', rIdK: '', rIdA: w.para('Aynı') },
      footers: { rIdF: w.para('Alt') },
      parts: { 'word/header-rIdT.xml': midTable, 'word/header-rIdK.xml': midBox },
    })
    expect(parts(r)).toEqual(['body:x', 'footnote:Dipnot', 'header:Aynı', 'footer:Alt'])
    expect(r.warnings.map((x) => [x.code, x.part])).toEqual([
      ['PART_SKIPPED', 'word/header-rIdT.xml'],
      ['PART_SKIPPED', 'word/header-rIdK.xml'],
    ])
    expect([r.status, r.hidden.paragraphs]).toEqual(['partial', 0])
  })
  it('a field left open in a note or a header hides nothing of the next note or story', async () => {
    const open = '<w:r><w:fldChar w:fldCharType="begin"/></w:r><w:r><w:instrText> REF x </w:instrText></w:r>'
    const r = await read({
      body: w.para('x') + sect(ref('header', 'default', 'rIdH1') + ref('footer', 'default', 'rIdF1')),
      footnotes: `<w:footnote w:id="1"><w:p>${open}</w:p>${w.para('aynı notta gizli')}</w:footnote>${note('2', 'İkinci')}`,
      headers: { rIdH1: w.p(open) + w.para('aynı üst bilgide gizli') },
      footers: { rIdF1: w.para('Alt') },
    })
    expect(parts(r)).toEqual(['body:x', 'footnote:İkinci', 'footer:Alt'])
  })
  it('a note ends what its paragraphs hold: a hidden mark joins within a note, never into the next note', async () => {
    const r = await read({
      body: w.para('x'),
      footnotes:
        `<w:footnote w:id="1">${w.para('Bir', HIDDEN_MARK)}${w.para('leşik')}${w.para('son', HIDDEN_MARK)}</w:footnote>` +
        note('2', 'İki'),
    })
    expect(parts(r)).toEqual(['body:x', 'footnote:Birleşik', 'footnote:son', 'footnote:İki'])
    const comments = await read(
      {
        body: w.para('x'),
        comments: `<w:comment w:id="0">${w.para('Yorum', HIDDEN_MARK)}</w:comment><w:comment w:id="1">${w.para('öteki')}</w:comment>`,
      },
      { include: { comments: true } },
    )
    expect(parts(comments)).toEqual(['body:x', 'comment:Yorum', 'comment:öteki'])
  })
})

describe('relationships and parts', () => {
  it('reads every notes relationship in relationship order; a part read already is not read again, without a warning', async () => {
    const r = await read({
      body: w.para('x') + sect(ref('header', 'default', 'rIdMain') + ref('header', 'first', 'rIdNotes')),
      footnotes: note('1', 'Bir'),
      rels: [
        { id: 'rIdF2', type: DOCX_REL.footnotes, target: 'notes2.xml' },
        // Another spelling of word/footnotes.xml, a footnotes part as endnotes, the main part and a notes part as headers.
        { id: 'rIdF3', type: DOCX_REL.footnotes, target: '/WORD/Footnotes.xml' },
        { id: 'rIdE', type: DOCX_REL.endnotes, target: 'notes2.xml' },
        { id: 'rIdMain', type: DOCX_REL.header, target: 'document.xml' },
        { id: 'rIdNotes', type: DOCX_REL.header, target: 'footnotes.xml' },
      ],
      parts: { 'word/notes2.xml': `<w:footnotes ${NS_W}>${note('1', 'İki')}</w:footnotes>` },
    })
    expect(parts(r)).toEqual(['body:x', 'footnote:Bir', 'footnote:İki'])
    expect(r.warnings).toEqual([])
  })
  it('reads a first-page header only where w:titlePg shows it, and an even one only with w:evenAndOddHeaders (DOCX-9)', async () => {
    const headers = { rIdE: w.para('Çift'), rIdF: w.para('İlk'), rIdD: w.para('Varsayılan') }
    const refs = ref('header', 'even', 'rIdE') + ref('header', 'first', 'rIdF') + ref('header', 'default', 'rIdD')
    const doc = (sectPr: string, more: Partial<DocxSpec> = {}) =>
      read({ body: w.para('x') + sect(sectPr), headers, ...more })
    expect(parts(await doc(refs))).toEqual(['body:x', 'header:Varsayılan'])
    expect(parts(await doc(refs + TITLE))).toEqual(['body:x', 'header:İlk', 'header:Varsayılan'])
    expect(parts(await doc(`${refs}<w:titlePg w:val="0"/>${TITLE}`))).toEqual(['body:x', 'header:Varsayılan'])
    expect(parts(await doc(refs, EVEN_ON))).toEqual(['body:x', 'header:Varsayılan', 'header:Çift'])
    expect(parts(await doc(refs, settings('<w:evenAndOddHeaders w:val="false"/>')))).toEqual([
      'body:x',
      'header:Varsayılan',
    ])
    expect(parts(await doc(refs + TITLE, EVEN_ON))).toEqual([
      'body:x',
      'header:İlk',
      'header:Varsayılan',
      'header:Çift',
    ])
    // The warnings of a reference that leads nowhere do not depend on the setting.
    const dangling = await doc(ref('header', 'first', 'rIdYok'))
    expect([parts(dangling), dangling.warnings.map((x) => x.code)]).toEqual([['body:x'], ['PART_SKIPPED']])
  })
  it('a section inherits the first-page header of an earlier section', async () => {
    // Review Focus 2: Word writes the reference once; a later section with w:titlePg shows it.
    const body =
      w.p(w.r('Bölüm 1'), sect(ref('header', 'first', 'rIdF') + ref('header', 'default', 'rIdD'))) +
      w.p(w.r('Bölüm 2'), sect(TITLE)) +
      w.para('Bölüm 3') +
      sect('')
    const r = await read({ body, headers: { rIdF: w.para('İlk'), rIdD: w.para('Varsayılan') } })
    expect(parts(r)).toEqual(['body:Bölüm 1', 'body:Bölüm 2', 'body:Bölüm 3', 'header:İlk', 'header:Varsayılan'])
    // A section's own first reference replaces the inherited one: the earlier one is shown nowhere.
    const replaced = await read({
      body:
        w.p(w.r('Bölüm 1'), sect(ref('header', 'first', 'rIdF') + ref('header', 'default', 'rIdD'))) +
        w.para('Bölüm 2') +
        sect(ref('header', 'first', 'rIdG') + TITLE),
      headers: { rIdF: w.para('Eski ilk'), rIdD: w.para('Varsayılan'), rIdG: w.para('Yeni ilk') },
    })
    expect(parts(replaced)).toEqual(['body:Bölüm 1', 'body:Bölüm 2', 'header:Varsayılan', 'header:Yeni ilk'])
  })
  it('a section inherits the first-page footer of an earlier section too; a first reference is shown once (DOCX-9)', async () => {
    const body =
      w.p(w.r('Bölüm 1'), sect(ref('footer', 'first', 'rIdF'))) +
      w.p(w.r('Bölüm 2'), sect(TITLE)) +
      w.para('Bölüm 3') +
      sect(TITLE)
    const r = await read({ body, footers: { rIdF: w.para('İlk alt') } })
    expect(parts(r)).toEqual(['body:Bölüm 1', 'body:Bölüm 2', 'body:Bölüm 3', 'footer:İlk alt'])
  })
  it('a settings part that cannot be read is skipped with a warning, and the even headers are not read', async () => {
    const r = await read({
      body: w.para('x') + sect(ref('header', 'even', 'rIdE')),
      headers: { rIdE: w.para('Çift') },
      ...settings(''),
      parts: { 'word/settings.xml': `<w:settings ${NS_W}><w:zoom>` },
    })
    expect([parts(r), r.status, r.warnings.map((x) => [x.code, x.part])]).toEqual([
      ['body:x'],
      'partial',
      [['PART_SKIPPED', 'word/settings.xml']],
    ])
  })
  it('a header or footer reference without a relationship id is skipped on the main part’s relationships', async () => {
    const r = await read({
      body:
        w.p(w.r('x'), sect('<w:headerReference w:type="default"/><w:footerReference w:type="first" r:id=""/>')) +
        sect(ref('footer', 'default', 'rIdF')),
      footers: { rIdF: w.para('Alt') },
    })
    expect(parts(r)).toEqual(['body:x', 'footer:Alt'])
    expect(r.warnings).toEqual([
      {
        code: 'PART_SKIPPED',
        part: 'word/_rels/document.xml.rels',
        message: 'The part could not be read and was skipped: A header reference has no relationship id',
      },
    ])
  })
  it('the relationship id "" names no header, even when a header relationship has it', async () => {
    const r = await read({
      body: w.para('x') + sect(ref('header', 'default', '') + ref('header', 'first', 'rIdH') + TITLE),
      headers: { '': w.para('Boş'), rIdH: w.para('Üst') },
    })
    expect(parts(r)).toEqual(['body:x', 'header:Üst'])
    expect(r.warnings).toEqual([
      {
        code: 'PART_SKIPPED',
        part: 'word/_rels/document.xml.rels',
        message: 'The part could not be read and was skipped: A header reference has no relationship id',
      },
    ])
  })
  it('the main part’s relationships are read once: when they cannot be read, one warning, and only the body is read', async () => {
    const r = await read({
      body: w.para('x') + sect(ref('header', 'default', 'rIdH1')),
      footnotes: note('1', 'Dipnot'),
      headers: { rIdH1: w.para('Üst') },
      parts: { 'word/_rels/document.xml.rels': '<Relationships' },
    })
    expect([parts(r), r.warnings.map((x) => [x.code, x.part])]).toEqual([
      ['body:x'],
      [['PART_SKIPPED', 'word/_rels/document.xml.rels']],
    ])
  })
  it('reads the SmartArt of a story part through that part’s own relationships; a diagram read already plays once', async () => {
    const frame = (dm: string) =>
      `<w:r><w:drawing><wp:inline><a:graphic><a:graphicData uri="http://schemas.openxmlformats.org/drawingml/2006/diagram"><dgm:relIds r:dm="${dm}"/></a:graphicData></a:graphic></wp:inline></w:drawing></w:r>`
    const rels = (id: string, target: string) =>
      `<?xml version="1.0" encoding="UTF-8"?><Relationships xmlns="http://schemas.openxmlformats.org/package/2006/relationships"><Relationship Id="${id}" Type="${DOCX_REL.diagramData}" Target="${target}"/></Relationships>`
    const r = await read({
      // The body knows no rIdD: the header's relationship is the header's.
      body:
        w.p(w.r('Gövde') + frame(SMARTART_REL_ID.dm) + frame('rIdD')) +
        sect(ref('header', 'default', 'rIdH1') + ref('header', 'first', 'rIdH2') + TITLE),
      smartArt: { data: [{ type: 'doc' }, { text: 'Gövde şeması' }], cxn: [{ src: 0, dest: 1 }] },
      headers: { rIdH1: w.p(w.r('Üst') + frame('rIdD')), rIdH2: w.p(w.r('İlk') + frame('rIdS')) },
      parts: {
        'word/_rels/header-rIdH1.xml.rels': rels('rIdD', 'diagrams/hdata.xml'),
        'word/diagrams/hdata.xml': dataModelXml({
          data: [{ type: 'doc' }, { text: 'Üst şeması' }],
          cxn: [{ src: 0, dest: 1 }],
        }),
        // The body's diagram, read for the body already.
        'word/_rels/header-rIdH2.xml.rels': rels('rIdS', 'diagrams/data1.xml'),
      },
    })
    expect(parts(r)).toEqual(['body:Gövde', 'body:Gövde şeması', 'header:İlk', 'header:Üst', 'header:Üst şeması'])
    expect(r.warnings).toEqual([])
    const broken = await read({
      body: w.para('x') + sect(ref('header', 'default', 'rIdH1')),
      headers: { rIdH1: w.para('Üst') },
      parts: { 'word/_rels/header-rIdH1.xml.rels': '<Relationships' },
    })
    expect([parts(broken), broken.warnings.map((x) => [x.code, x.part])]).toEqual([
      ['body:x', 'header:Üst'],
      [['PART_SKIPPED', 'word/_rels/header-rIdH1.xml.rels']],
    ])
  })
  it('the references of notes and comments give no text, whatever they hold', async () => {
    const r = await read(
      {
        body: w.p(
          w.r('a') +
            '<w:r><w:footnoteReference w:id="1"><w:t>1</w:t></w:footnoteReference></w:r>' +
            '<w:r><w:endnoteReference w:id="1"><w:t>i</w:t></w:endnoteReference></w:r>' +
            '<w:r><w:commentReference w:id="0"><w:t>[A]</w:t></w:commentReference></w:r>' +
            w.r('b'),
        ),
        footnotes:
          '<w:footnote w:id="1"><w:p><w:r><w:footnoteRef><w:t>1</w:t></w:footnoteRef><w:separator><w:t>-</w:t></w:separator>' +
          '<w:continuationSeparator><w:t>=</w:t></w:continuationSeparator><w:t>Not</w:t></w:r></w:p></w:footnote>',
        endnotes:
          '<w:endnote w:id="1"><w:p><w:r><w:endnoteRef><w:t>i</w:t></w:endnoteRef><w:t>Son</w:t></w:r></w:p></w:endnote>',
        comments:
          '<w:comment w:id="0"><w:p><w:r><w:annotationRef><w:t>[A]</w:t></w:annotationRef><w:t>Yorum</w:t></w:r></w:p></w:comment>',
      },
      { include: { comments: true } },
    )
    expect(parts(r)).toEqual(['body:ab', 'footnote:Not', 'endnote:Son', 'comment:Yorum'])
  })
})

describe('StoryReader.sections', () => {
  const ignore = () => {}
  const sink: WordprocSink = {
    paragraph: ignore,
    beginTable: ignore,
    beginRow: ignore,
    beginCell: ignore,
    coveredCell: ignore,
    skipCells: ignore,
    endCell: ignore,
    endRow: ignore,
    endTable: ignore,
    beginTextBox: ignore,
    endTextBox: ignore,
  }
  /** The kinds of the header and footer relationships of a main part, by Id: what StoryEnv.sectionKind gives. */
  const named = (kinds: Record<string, 'header' | 'footer'>): StoryEnv['sectionKind'] => {
    const byId = new Map(Object.entries(kinds))
    return (id) => byId.get(id)
  }
  const PARTS = named({
    rId1: 'header',
    rId2: 'header',
    rId3: 'footer',
    rId4: 'header',
    rId5: 'header',
    rIdH: 'header',
  })
  const readerOf = async (
    xml: string,
    root: 'document' | 'hdr' = 'document',
    sectionKind = PARTS,
  ): Promise<StoryReader> => {
    const env = {
      part: 'word/document.xml',
      root,
      sectionKind,
      maxChars: 1000,
      maxDepth: 32,
      maxCells: 1000,
      styles: StyleSheet.EMPTY,
      numbering: Numbering.EMPTY,
      includeHidden: false,
      smartArt: new Map(),
      warn: ignore,
      skipped: ignore,
      chunks: new Map(),
      stop: (): never => {
        throw new Error('No altChunk is played here')
      },
    } as const
    const reader = new StoryReader(sink, env)
    async function* one() {
      yield enc(xml)
    }
    await parseXml(one(), reader, ctx(), 'word/document.xml')
    return reader
  }
  const sections = async (xml: string, root: 'document' | 'hdr' = 'document', sectionKind = PARTS) =>
    (await readerOf(xml, root, sectionKind)).sections
  const doc = (body: string) => docxFiles({ body })['word/document.xml'] as string

  it('looks a first reference up once, however many later sections show it (DOCX-9)', async () => {
    let lookups = 0
    const counted: StoryEnv['sectionKind'] = (id) => {
      lookups++
      return PARTS(id)
    }
    const body = w.p('', sect(ref('header', 'first', 'rIdH'))) + w.p('', sect(TITLE)).repeat(1000) + sect(TITLE)
    const reader = await readerOf(doc(body), 'document', counted)
    // One lookup for the reference as it is collected, one as it comes in force.
    expect([lookups, [...reader.shownFirst]]).toEqual([2, ['header rIdH']])
  })

  it('collects the references of every section of the body, in order: paragraph ones, the body’s own', async () => {
    const body =
      w.p(
        w.r('a'),
        sect(`${ref('header', 'even', 'rId1')}<w:headerReference r:id="rId2"/>${ref('footer', 'x', 'rId3')}`),
      ) +
      // A paragraph's own sectPr is a section wherever the paragraph is; a reference outside a sectPr is none.
      w.tbl(w.tr(w.tc(w.p('', sect(ref('header', 'first', 'rId4'))))), 1) +
      w.p('', `<w:rPr/>${ref('header', 'default', 'rIdNo')}`) +
      sect(`${ref('header', 'default', 'rId5')}<w:footerReference w:type="even"/>`)
    expect(await sections(doc(body))).toEqual([
      { kind: 'header', type: 'even', relId: 'rId1', section: 0 },
      { kind: 'header', type: 'default', relId: 'rId2', section: 0 },
      { kind: 'footer', type: 'default', relId: 'rId3', section: 0 },
      { kind: 'header', type: 'first', relId: 'rId4', section: 1 },
      { kind: 'header', type: 'default', relId: 'rId5', section: 2 },
      { kind: 'footer', type: 'even', relId: '', section: 2 },
    ])
  })
  it('keeps the first reference of each kind, type and relationship id: a later one reads nothing new', async () => {
    const one = ref('header', 'default', 'rIdH') + ref('header', 'first', 'rIdH')
    const body = `${w.p('', sect(one + one))}${w.p('', sect(one + ref('footer', 'default', 'rIdH')))}`.repeat(500)
    expect(await sections(doc(body))).toEqual([
      { kind: 'header', type: 'default', relId: 'rIdH', section: 0 },
      { kind: 'header', type: 'first', relId: 'rIdH', section: 0 },
      { kind: 'footer', type: 'default', relId: 'rIdH', section: 1 },
    ])
  })
  it('of the references that name no part of their kind, keeps the first in reading order of each kind, in its place', async () => {
    // rIdA is a header: as a footer it names no part of its kind. By section, then first → default → even.
    const nowhere = (kind: 'header' | 'footer', type: string) =>
      Array.from({ length: 1000 }, (_, i) => ref(kind, type, `rIdX${i}`)).join('')
    const body =
      w.p(
        '',
        sect(
          ref('header', 'default', 'rIdA') +
            ref('header', 'even', 'rIdE') +
            ref('header', 'default', 'rIdD') +
            ref('footer', 'default', 'rIdA') +
            nowhere('header', 'default') +
            ref('header', 'first', 'rIdF') +
            nowhere('header', 'first') +
            ref('header', 'first', 'rIdA'),
        ),
      ) + sect(nowhere('header', 'first') + ref('footer', 'first', '') + nowhere('footer', 'first'))
    expect(await sections(doc(body), 'document', named({ rIdA: 'header' }))).toEqual([
      { kind: 'header', type: 'default', relId: 'rIdA', section: 0 },
      { kind: 'footer', type: 'default', relId: 'rIdA', section: 0 },
      { kind: 'header', type: 'first', relId: 'rIdF', section: 0 },
      { kind: 'header', type: 'first', relId: 'rIdA', section: 0 },
    ])
  })
  it('has no sections outside a document body', async () => {
    const hdr = docxFiles({ body: '', headers: { rIdH: w.p('', sect(ref('header', 'default', 'rIdX'))) } })[
      'word/header-rIdH.xml'
    ] as string
    expect(await sections(hdr, 'hdr')).toEqual([])
  })
})

it('reads VML WordArt and watermark text (v:textpath@string) as a text box of its paragraph', async () => {
  const art = (text: string) =>
    '<w:r><w:pict><v:shapetype id="_x0000_t136" o:spt="136"><v:textpath on="t" fitshape="t"/></v:shapetype>' +
    `<v:shape type="#_x0000_t136"><v:textpath style="font-family:&quot;Calibri&quot;" string="${text}"/></v:shape></w:pict></w:r>`
  const spec: DocxSpec = {
    body: w.p(w.r('Önce') + art('WORDART')) + w.para('Sonra') + sect(ref('header', 'default', 'rIdH')),
    headers: { rIdH: w.p(art('TASLAK GİZLİDİR')) + w.para('Normal üstbilgi') },
  }
  const r = await read(spec)
  expect([parts(r), r.warnings]).toEqual([
    ['body:Önce', 'body:WORDART', 'body:Sonra', 'header:TASLAK GİZLİDİR', 'header:Normal üstbilgi'],
    [],
  ])
  const hidden = await read({
    body: w.p(`<w:r><w:rPr><w:vanish/></w:rPr></w:r>${art('x').replace('<w:r>', '<w:r><w:rPr><w:vanish/></w:rPr>')}`),
  })
  expect([parts(hidden), hidden.hidden.paragraphs]).toEqual([[], 1])
})

it('hidden VML WordArt is written with include.hidden, and counted either way', async () => {
  const spec: DocxSpec = {
    body: w.p('<w:r><w:rPr><w:vanish/></w:rPr><w:pict><v:shape><v:textpath string="GİZLİ"/></v:shape></w:pict></w:r>'),
  }
  const off = await read(spec)
  const on = await read(spec, { include: { hidden: true } })
  expect([parts(off), off.hidden.paragraphs, parts(on), on.hidden.paragraphs]).toEqual([[], 1, ['body:GİZLİ'], 1])
})
