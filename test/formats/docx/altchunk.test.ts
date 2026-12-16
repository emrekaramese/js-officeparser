import { EDGE_LIMITS } from '../../../src/api/limits.ts'
import type { ExtractOptions } from '../../../src/api/types.ts'
import { opcReader } from '../../../src/core/run.ts'
import { readDocx } from '../../../src/formats/docx/read.ts'
import { cfb } from '../../helpers/cfb.ts'
import { asFailure, asSuccess, concat, enc, tt, utf16le } from '../../helpers/common.ts'
import { buildDocx, DOCX_REL, type DocxRel, type DocxSpec, docxFiles, w } from '../../helpers/docx.ts'
import { heldWhileReading, MiB } from '../../helpers/heap.ts'
import { SMARTART_REL_ID } from '../../helpers/pptx.ts'
import { extractWith, readDocument } from '../../helpers/read.ts'
import { zip } from '../../helpers/zip.ts'

const read = async (spec: DocxSpec, opts?: ExtractOptions) => asSuccess(await readDocument(spec, opts))

const DOCX_PACKAGE = 'application/vnd.openxmlformats-officedocument.wordprocessingml.document'
const B1 = w.style('paragraph', 'B1', '<w:name w:val="heading 1"/>')
const chunk = (
  target: string,
  type: string,
  bytes: Uint8Array | string,
): Pick<DocxSpec, 'rels' | 'parts' | 'overrides'> => ({
  rels: [{ id: 'rIdC', type: DOCX_REL.aFChunk, target }],
  parts: { [`word/${target}`]: bytes },
  overrides: { [`word/${target}`]: type },
})
const outer = (inner: Pick<DocxSpec, 'rels' | 'parts' | 'overrides'>, extra: Partial<DocxSpec> = {}): DocxSpec => ({
  styles: B1,
  body: `${w.para('Dış', '<w:pStyle w:val="B1"/>')}${w.para('önce')}<w:altChunk r:id="rIdC"/>${w.para('sonra')}`,
  ...inner,
  ...extra,
})

it('reads an embedded DOCX in place with its own styles; its headings join the outer path (DOCX-20, spec §7.2)', async () => {
  const inner = buildDocx({
    styles: w.style('paragraph', 'X', '<w:name w:val="heading 2"/>'),
    body: w.para('İç başlık', '<w:pStyle w:val="X"/>') + w.para('iç metin'),
    footnotes: '<w:footnote w:id="1"><w:p><w:r><w:t>iç dipnot</w:t></w:r></w:p></w:footnote>',
  })
  const r = await read(outer(chunk('afchunk.docx', DOCX_PACKAGE, inner)))
  expect(r.blocks.map((b) => [b.kind, b.text, b.path, b.source])).toEqual([
    ['heading', 'Dış', [], { format: 'docx', part: 'body' }],
    ['paragraph', 'önce', ['Dış'], { format: 'docx', part: 'body' }],
    ['heading', 'İç başlık', ['Dış'], { format: 'docx', part: 'body' }],
    ['paragraph', 'iç metin', ['Dış', 'İç başlık'], { format: 'docx', part: 'body' }],
    ['paragraph', 'sonra', ['Dış', 'İç başlık'], { format: 'docx', part: 'body' }],
  ])
})
it('reads plain text by its BOM, one paragraph per line (DOCX-21)', async () => {
  const text = 'Satır bir\r\nsatır iki\n\nüç'
  const le = utf16le(text, false)
  const be = concat(
    new Uint8Array([0xfe, 0xff]),
    le.map((_, i) => le[i ^ 1] ?? 0),
  ) // UTF-16BE: each code unit's bytes swapped
  for (const bytes of [concat(new Uint8Array([0xef, 0xbb, 0xbf]), enc(text)), utf16le(text), be, enc(text)]) {
    expect((await read(outer(chunk('a.txt', 'text/plain', bytes)))).blocks.map((b) => b.text)).toEqual([
      'Dış',
      'önce',
      'Satır bir',
      'satır iki',
      'üç',
      'sonra',
    ])
  }
})
it('a runtime whose TextDecoder has no UTF-16 gives UNSUPPORTED_RUNTIME for UTF-16 plain text, naming the part (CEK-12)', async () => {
  const Real = TextDecoder
  // biome-ignore lint/complexity/useArrowFunction: the stub is called with new, which an arrow function cannot take
  vi.stubGlobal('TextDecoder', function (label = 'utf-8', options?: object) {
    if (/^utf-16/i.test(label)) throw new RangeError('not supported')
    return new Real(label, options as never)
  })
  try {
    expect(asFailure(await readDocument(outer(chunk('a.txt', 'text/plain', utf16le('metin')))))).toMatchObject({
      error: {
        code: 'UNSUPPORTED_RUNTIME',
        message: "This runtime's TextDecoder has no utf-16le decoder, which the part needs",
        part: 'word/a.txt',
      },
    })
    // UTF-8 text is read as before.
    expect((await read(outer(chunk('a.txt', 'text/plain', 'metin')))).blocks.map((b) => b.text)).toContain('metin')
  } finally {
    vi.unstubAllGlobals()
  }
})
it.each([
  'application/vnd.openxmlformats-officedocument.wordprocessingml.document.main+xml', // Open XML SDK
  DOCX_PACKAGE,
  'application/vnd.ms-word.document.macroEnabled.12',
])('an embedded document of content type %s is read in place (DOCX-20)', async (type) => {
  const r = await read(outer(chunk('afchunk.docx', type, buildDocx({ body: w.para('iç') }))))
  expect([r.text, r.warnings]).toEqual(['Dış\n\nönce\n\niç\n\nsonra', []])
})
it.each(['text/html', 'application/xhtml+xml', 'message/rfc822', 'application/rtf'])(
  'an altChunk of content type %s gives UNSUPPORTED_CONTENT (DOCX-22)',
  async (type) => {
    const r = await read(outer(chunk('afchunk.bin', type, '<p>x</p>')))
    expect(r).toMatchObject({ status: 'ok', text: 'Dış\n\nönce\n\nsonra' })
    expect(r.warnings).toEqual([
      expect.objectContaining({ code: 'UNSUPPORTED_CONTENT', kind: 'altchunk', part: 'word/document.xml', count: 1 }),
    ])
  },
)
it('a body that is only an MHT altChunk (html-docx-js) is partial and warns', async () => {
  const r = await read({
    body: '<w:altChunk r:id="rIdC"/>',
    ...chunk('afchunk.mht', 'message/rfc822', 'MIME-Version: 1.0\r\n\r\n<p>x</p>'),
  })
  expect(r).toMatchObject({ status: 'partial', text: '', blocks: [] })
  expect(r.warnings).toEqual([
    expect.objectContaining({ code: 'UNSUPPORTED_CONTENT', kind: 'altchunk', part: 'word/document.xml' }),
  ])
})
it('warns once per part for HTML, MHT and RTF chunks (DOCX-22)', async () => {
  const two: DocxSpec = {
    body: `<w:altChunk r:id="rIdH"/><w:altChunk r:id="rIdR"/>${w.para('metin')}`,
    rels: [
      { id: 'rIdH', type: DOCX_REL.aFChunk, target: 'a.html' },
      { id: 'rIdR', type: DOCX_REL.aFChunk, target: 'b.rtf' },
    ],
    parts: { 'word/a.html': '<p>x</p>', 'word/b.rtf': '{\\rtf1 x}' },
    overrides: { 'word/a.html': 'text/html', 'word/b.rtf': 'application/rtf' },
  }
  const r = await read(two)
  expect(r).toMatchObject({ status: 'ok', text: 'metin' })
  expect(r.warnings).toEqual([
    {
      code: 'UNSUPPORTED_CONTENT',
      message: 'Embedded content in an unsupported format (altChunk) is not extracted',
      part: 'word/document.xml',
      kind: 'altchunk',
      count: 2,
    },
  ])
})
it('a second-level altChunk is unsupported and its warning names the first-level part (DOCX-20)', async () => {
  const deepest = buildDocx({ body: w.para('derin') })
  const inner = buildDocx({
    body: `${w.para('iç')}<w:altChunk r:id="rIdC"/>`,
    ...chunk('afchunk.docx', DOCX_PACKAGE, deepest),
  })
  const r = await read(outer(chunk('afchunk.docx', DOCX_PACKAGE, inner)))
  expect(r.blocks.map((b) => b.text)).toEqual(['Dış', 'önce', 'iç', 'sonra'])
  expect(r.warnings).toEqual([
    expect.objectContaining({ code: 'UNSUPPORTED_CONTENT', kind: 'altchunk', part: 'word/afchunk.docx' }),
  ])
})
it('a corrupt embedded document is PART_SKIPPED; the outer text stays (DOCX-39)', async () => {
  for (const bytes of [enc('not a zip'), buildDocx({ body: '', parts: { 'word/document.xml': '<w:document' } })]) {
    expect(await readDocument(outer(chunk('afchunk.docx', DOCX_PACKAGE, bytes)))).toMatchObject({
      status: 'partial',
      text: 'Dış\n\nönce\n\nsonra',
      warnings: [{ code: 'PART_SKIPPED', part: 'word/afchunk.docx' }],
    })
  }
})
it('an embedded document adds its bytes to the outer maxTotalBytes: each fits alone, together they do not (spec §8.3)', async () => {
  const limits = { maxTotalBytes: 512 * 1024 }
  const outerBody = w.para('o'.repeat(300_000))
  const innerBody = w.para('i'.repeat(300_000))
  expect((await readDocument({ body: outerBody }, { limits })).status).toBe('ok')
  expect((await readDocument({ body: innerBody }, { limits })).status).toBe('ok')
  const both = {
    body: `${outerBody}<w:altChunk r:id="rIdC"/>`,
    ...chunk('afchunk.docx', DOCX_PACKAGE, buildDocx({ body: innerBody })),
  }
  expect(asFailure(await readDocument(both, { limits })).error).toMatchObject({
    code: 'LIMIT_EXCEEDED',
    limit: 'maxTotalBytes',
  })
})
it('embedded documents add their entries to the outer maxEntries, all of them together (spec §8.3)', async () => {
  const innerSpec: DocxSpec = { body: w.para('iç') }
  const inner = buildDocx(innerSpec)
  const chunks = (n: number): DocxSpec => {
    const ids = Array.from({ length: n }, (_, i) => i)
    return {
      body: ids.map((i) => `<w:altChunk r:id="rIdC${i}"/>`).join(''),
      rels: ids.map((i) => ({ id: `rIdC${i}`, type: DOCX_REL.aFChunk, target: `c${i}.docx` })),
      parts: Object.fromEntries(ids.map((i) => [`word/c${i}.docx`, inner])),
      overrides: Object.fromEntries(ids.map((i) => [`word/c${i}.docx`, DOCX_PACKAGE])),
    }
  }
  // The outer archive of two chunks plus one inner archive is exactly the limit; the second inner archive passes it.
  const maxEntries = Object.keys(docxFiles(chunks(2))).length + Object.keys(docxFiles(innerSpec)).length
  expect((await readDocument(chunks(1), { limits: { maxEntries } })).status).toBe('ok')
  expect(asFailure(await readDocument(chunks(2), { limits: { maxEntries } })).error).toMatchObject({
    code: 'LIMIT_EXCEEDED',
    limit: 'maxEntries',
  })
})
it('an embedded document with more events than maxBlocks + maxCells is cut there, with OUTPUT_TRUNCATED', async () => {
  const empty = w.tbl(Array.from({ length: 200 }, () => w.tr(w.tc('').repeat(10))).join(''), 10) // 2,000 empty cells
  const inner = buildDocx({ body: empty + w.para('kayıp') })
  const spec = outer(chunk('afchunk.docx', DOCX_PACKAGE, inner))
  const limits = { maxBlocks: 10, maxCells: 100 }
  expect(await readDocument(spec, { limits })).toMatchObject({
    status: 'partial',
    text: 'Dış\n\nönce',
    warnings: [{ code: 'OUTPUT_TRUNCATED', limit: 'maxBlocks' }],
  })
  expect(asFailure(await readDocument(spec, { limits, onOutputLimit: 'error' })).error).toMatchObject({
    code: 'LIMIT_EXCEEDED',
    limit: 'maxBlocks',
  })
})
it('an altChunk in a table cell goes into the cell text; a repeated reference is read once', async () => {
  const body = `${w.tbl(w.tr(w.tc(`<w:altChunk r:id="rIdC"/>${w.para('hücre')}`)), 1)}<w:altChunk r:id="rIdC"/>`
  const r = await read({ body, ...chunk('a.txt', 'text/plain', 'metin') })
  expect(r.blocks.map((b) => b.text)).toEqual(['metin hücre'])
})

describe('broken and bounded embedded documents', () => {
  it('a truncated or encrypted embedded document is PART_SKIPPED with its reason; LIMIT_EXCEEDED fails (ruling F5)', async () => {
    const inner = buildDocx({ body: w.para('iç') })
    const skipped = async (bytes: Uint8Array) => {
      const r = await read(outer(chunk('afchunk.docx', DOCX_PACKAGE, bytes)))
      expect([r.status, r.text]).toEqual(['partial', 'Dış\n\nönce\n\nsonra'])
      return r.warnings.map((x) => [x.code, x.part, x.message])
    }
    const reason = (s: string) => [
      ['PART_SKIPPED', 'word/afchunk.docx', `The part could not be read and was skipped: ${s}`],
    ]
    // A structural ZIP problem of the embedded archive (its end record is cut off) is that part's, not the document's.
    expect(await skipped(inner.subarray(0, inner.length - 10))).toEqual([
      ['PART_SKIPPED', 'word/afchunk.docx', expect.stringMatching(/^The part could not be read and was skipped: ./)],
    ])
    expect(await skipped(cfb({ EncryptedPackage: new Uint8Array(8) }))).toEqual(
      reason('The embedded document is encrypted'),
    )
    expect(await skipped(zip(docxFiles({ body: w.para('iç') }), { level: 0 }).subarray(0, 40))).toHaveLength(1)
    // The embedded archive alone has more entries than maxEntries: the document fails, named as a docx.
    const many = buildDocx({
      body: w.para('iç'),
      parts: Object.fromEntries(Array.from({ length: 30 }, (_, i) => [`extra/${i}.xml`, '<x/>'])),
    })
    const failure = asFailure(
      await readDocument(outer(chunk('afchunk.docx', DOCX_PACKAGE, many)), { limits: { maxEntries: 20 } }),
    )
    expect([failure.format, failure.error]).toEqual([
      'docx',
      expect.objectContaining({ code: 'LIMIT_EXCEEDED', limit: 'maxEntries', part: 'word/afchunk.docx' }),
    ])
  })
  it('an embedded file that is not a DOCX document is PART_SKIPPED', async () => {
    const xlsxLike = zip({
      '[Content_Types].xml':
        '<Types xmlns="http://schemas.openxmlformats.org/package/2006/content-types"><Override PartName="/xl/workbook.xml" ContentType="application/vnd.openxmlformats-officedocument.spreadsheetml.sheet.main+xml"/></Types>',
      'xl/workbook.xml': '<workbook xmlns="http://schemas.openxmlformats.org/spreadsheetml/2006/main"/>',
    })
    for (const bytes of [xlsxLike, enc('not a zip'), new Uint8Array(0)]) {
      const r = await read(outer(chunk('afchunk.docx', DOCX_PACKAGE, bytes)))
      expect(r.warnings).toEqual([
        {
          code: 'PART_SKIPPED',
          part: 'word/afchunk.docx',
          message: 'The part could not be read and was skipped: The embedded file is not a DOCX document',
        },
      ])
    }
  })
  it('a security limit inside an embedded document fails the document, naming the embedded part', async () => {
    const deep = '<w:customXml>'.repeat(30) + w.para('derin') + '</w:customXml>'.repeat(30)
    const failure = asFailure(
      await readDocument(outer(chunk('afchunk.docx', DOCX_PACKAGE, buildDocx({ body: deep }))), {
        limits: { maxXmlDepth: 20 },
      }),
    )
    expect([failure.format, failure.error]).toEqual([
      'docx',
      expect.objectContaining({ code: 'LIMIT_EXCEEDED', limit: 'maxXmlDepth', part: 'word/afchunk.docx' }),
    ])
  })
  it('an embedded document larger than maxInputBytes is read: maxEntryBytes and maxTotalBytes bound it', async () => {
    const big = zip(docxFiles({ body: w.para('b'.repeat(100_000)) }), { level: 0 })
    const spec = outer(chunk('afchunk.docx', DOCX_PACKAGE, big))
    expect(buildDocx(spec).length).toBeLessThan(50_000)
    const r = await read(spec, { limits: { maxInputBytes: 50_000 } })
    expect([r.status, r.blocks.map((b) => b.text.length)]).toEqual(['ok', [3, 4, 100_000, 5]])
  })
  it('any part of an embedded document that cannot be read skips the whole chunk: its styles, its relationships', async () => {
    const brokenStyles = buildDocx({
      body: w.para('iç'),
      styles: '',
      parts: { 'word/styles.xml': '<w:styles' },
    })
    const brokenRels = buildDocx({ body: w.para('iç'), parts: { 'word/_rels/document.xml.rels': '<Relationships' } })
    for (const bytes of [brokenStyles, brokenRels]) {
      const r = await read(outer(chunk('afchunk.docx', DOCX_PACKAGE, bytes)))
      expect([r.status, r.text, r.warnings.map((x) => [x.code, x.part])]).toEqual([
        'partial',
        'Dış\n\nönce\n\nsonra',
        [['PART_SKIPPED', 'word/afchunk.docx']],
      ])
    }
  })
  it('a chunk that is skipped gives back the budget it spent, so a later chunk is not cut by it', async () => {
    const broken = buildDocx({ body: `${w.para('a'.repeat(95))}<w:p>` })
    const r = await read(
      {
        body: `${w.para('x')}<w:altChunk r:id="rIdA"/><w:altChunk r:id="rIdB"/>${w.para('y')}`,
        rels: [
          { id: 'rIdA', type: DOCX_REL.aFChunk, target: 'a.docx' },
          { id: 'rIdB', type: DOCX_REL.aFChunk, target: 'b.txt' },
        ],
        parts: { 'word/a.docx': broken, 'word/b.txt': 'ikinci' },
        overrides: { 'word/a.docx': DOCX_PACKAGE, 'word/b.txt': 'text/plain' },
      },
      { limits: { maxOutputChars: 100 } },
    )
    expect([r.text, r.warnings.map((x) => [x.code, x.part])]).toEqual([
      'x\n\nikinci\n\ny',
      [['PART_SKIPPED', 'word/a.docx']],
    ])
  })
  it('a plain text line longer than the output is cut where the output is, and the rest is never inflated', async () => {
    const huge = 'a'.repeat(3_000_000)
    const r = await read(outer(chunk('a.txt', 'text/plain', huge)), {
      limits: { maxOutputChars: 100, maxTotalBytes: 1_000_000 },
    })
    expect([r.status, r.text, r.warnings]).toEqual([
      'partial',
      'Dış\n\nönce',
      [expect.objectContaining({ code: 'OUTPUT_TRUNCATED', limit: 'maxOutputChars' })],
    ])
  })
})

describe('what plays where', () => {
  it('plays nothing where text is not written: quiet content and field instructions; a cut chunk does not stop there', async () => {
    const placeholder = (content: string) =>
      `<w:sdt><w:sdtPr><w:showingPlcHdr/></w:sdtPr><w:sdtContent>${content}</w:sdtContent></w:sdt>`
    const begin = '<w:r><w:fldChar w:fldCharType="begin"/></w:r><w:r><w:instrText> TOC </w:instrText></w:r>'
    const separate = '<w:r><w:fldChar w:fldCharType="separate"/></w:r>'
    const end = '<w:r><w:fldChar w:fldCharType="end"/></w:r>'
    const inner = buildDocx({ body: w.p(w.r('gizli', '<w:vanish/>')) + w.para('iç '.repeat(50)) })
    const quiet = await read(
      {
        body:
          placeholder('<w:altChunk r:id="rIdC"/><w:altChunk r:id="rIdH"/>') +
          w.p(begin) +
          '<w:altChunk r:id="rIdD"/>' +
          w.p(separate + w.r('sonuç') + end),
        rels: [
          { id: 'rIdC', type: DOCX_REL.aFChunk, target: 'c.docx' },
          { id: 'rIdD', type: DOCX_REL.aFChunk, target: 'd.docx' },
          { id: 'rIdH', type: DOCX_REL.aFChunk, target: 'h.html' },
        ],
        parts: { 'word/c.docx': inner, 'word/d.docx': inner, 'word/h.html': '<p>x</p>' },
        overrides: { 'word/c.docx': DOCX_PACKAGE, 'word/d.docx': DOCX_PACKAGE, 'word/h.html': 'text/html' },
      },
      // Both recordings are cut: had either played, the output would be truncated.
      { limits: { maxOutputChars: 60 } },
    )
    expect([quiet.status, quiet.text, quiet.warnings, quiet.hidden.paragraphs]).toEqual(['ok', 'sonuç', [], 0])
    // The result of the outermost field shows text: a chunk there plays.
    const result = await read({
      body: `${w.p(begin + separate)}<w:altChunk r:id="rIdC"/>${w.p(w.r('son') + end)}`,
      ...chunk('a.txt', 'text/plain', 'metin'),
    })
    expect(result.blocks.map((b) => b.text)).toEqual(['metin', 'son'])
  })
  it('the budget is spent as a chunk is recorded, played or not: a chunk that never plays can cut a later one', async () => {
    const r = await read(
      {
        body:
          '<w:sdt><w:sdtPr><w:showingPlcHdr/></w:sdtPr><w:sdtContent><w:altChunk r:id="rIdA"/></w:sdtContent></w:sdt>' +
          `${w.para('önce')}<w:altChunk r:id="rIdB"/>${w.para('z')}`,
        rels: [
          { id: 'rIdA', type: DOCX_REL.aFChunk, target: 'a.txt' },
          { id: 'rIdB', type: DOCX_REL.aFChunk, target: 'b.txt' },
        ],
        parts: { 'word/a.txt': 'x'.repeat(15), 'word/b.txt': 'y'.repeat(10) },
        overrides: { 'word/a.txt': 'text/plain', 'word/b.txt': 'text/plain' },
      },
      // 'önce\n\nyyyyyyyyyy\n\nz' is 19 characters: it would fit, but b.txt's recording was cut by a.txt's.
      { limits: { maxOutputChars: 20 } },
    )
    expect([r.status, r.text, r.warnings]).toEqual([
      'partial',
      `önce\n\n${'y'.repeat(10)}`,
      [expect.objectContaining({ code: 'OUTPUT_TRUNCATED', limit: 'maxOutputChars' })],
    ])
  })
  it('a chunk in a text box in a hidden run is hidden: written with include.hidden, counted either way (DOCX-30)', async () => {
    const hiddenBox = (inner: string) =>
      w.p(
        `<w:r><w:rPr><w:vanish/></w:rPr><w:pict><v:shape><v:textbox><w:txbxContent>${inner}</w:txbxContent></v:textbox></v:shape></w:pict></w:r>${w.r('çapa')}`,
      )
    const spec: DocxSpec = {
      body: hiddenBox('<w:altChunk r:id="rIdC"/><w:altChunk r:id="rIdH"/>'),
      rels: [
        { id: 'rIdC', type: DOCX_REL.aFChunk, target: 'a.txt' },
        { id: 'rIdH', type: DOCX_REL.aFChunk, target: 'h.html' },
      ],
      parts: { 'word/a.txt': 'bir\niki\n \n', 'word/h.html': '<p>x</p>' },
      overrides: { 'word/a.txt': 'text/plain', 'word/h.html': 'text/html' },
    }
    const off = await read(spec)
    expect([off.blocks.map((b) => b.text), off.hidden.paragraphs, off.warnings]).toEqual([['çapa'], 2, []])
    const on = await read(spec, { include: { hidden: true } })
    expect([on.blocks.map((b) => b.text), on.hidden.paragraphs, on.warnings.map((x) => x.kind)]).toEqual([
      ['çapa', 'bir', 'iki'],
      2,
      ['altchunk'],
    ])
  })
  it('the hidden text of an embedded document counts when its chunk plays', async () => {
    const inner = buildDocx({ body: w.p(w.r('gizli', '<w:vanish/>')) + w.para('görünür') })
    const r = await read(outer(chunk('afchunk.docx', DOCX_PACKAGE, inner)))
    expect([r.text, r.hidden.paragraphs]).toEqual(['Dış\n\nönce\n\ngörünür\n\nsonra', 1])
  })
  it('an altChunk in a table outside its cells plays nothing; in a paragraph it plays before the paragraph', async () => {
    const r = await read({
      body:
        `<w:tbl><w:tblGrid><w:gridCol/></w:tblGrid><w:altChunk r:id="rIdC"/>` +
        `<w:tr><w:altChunk r:id="rIdC"/>${w.tc(w.para('hücre'))}</w:tr></w:tbl>`,
      ...chunk('a.txt', 'text/plain', 'metin'),
    })
    expect(r.blocks.map((b) => b.text)).toEqual(['hücre'])
    const inParagraph = await read({
      body: w.p(`${w.r('a')}<w:altChunk r:id="rIdC"/>${w.r('b')}`),
      ...chunk('a.txt', 'text/plain', 'metin'),
    })
    expect(inParagraph.blocks.map((b) => b.text)).toEqual(['metin', 'ab'])
  })
  it('the last paragraph of an embedded document joins the next outer one when its mark is hidden, as in Word', async () => {
    const inner = buildDocx({ body: w.para('iç', '<w:rPr><w:vanish/></w:rPr>') })
    const r = await read(outer(chunk('afchunk.docx', DOCX_PACKAGE, inner)))
    expect(r.blocks.map((b) => b.text)).toEqual(['Dış', 'önce', 'içsonra'])
  })
  it('reads the SmartArt of an embedded document as the outer document reads its own', async () => {
    const frame = `<w:r><w:drawing><wp:inline><a:graphic><a:graphicData uri="http://schemas.openxmlformats.org/drawingml/2006/diagram"><dgm:relIds r:dm="${SMARTART_REL_ID.dm}"/></a:graphicData></a:graphic></wp:inline></w:drawing></w:r>`
    const inner = buildDocx({
      body: w.p(w.r('Şema') + frame),
      smartArt: {
        data: [{ type: 'doc' }, { text: 'veri' }],
        cxn: [{ src: 0, dest: 1 }],
        drawing: ['Adım 1', 'Adım 2'],
      },
    })
    const r = await read(outer(chunk('afchunk.docx', DOCX_PACKAGE, inner)))
    expect([r.blocks.map((b) => b.text), r.warnings]).toEqual([
      ['Dış', 'önce', 'Şema', 'Adım 1', 'Adım 2', 'sonra'],
      [],
    ])
    // A diagram part of it that cannot be read is skipped as readSmartArt skips it, named by its path through the
    // chunk's part: `<chunk part>!/<its name in the embedded document>`; the rest of the chunk is read.
    const broken = buildDocx({ body: w.p(w.r('Şema') + frame), smartArt: { rawData: '<dgm:dataModel' } })
    const b = await read(outer(chunk('afchunk.docx', DOCX_PACKAGE, broken)))
    expect([b.text, b.warnings]).toEqual([
      'Dış\n\nönce\n\nŞema\n\nsonra',
      [expect.objectContaining({ code: 'PART_SKIPPED', part: 'word/afchunk.docx!/word/diagrams/data1.xml' })],
    ])
  })
  it('a broken diagram part of an embedded document and a broken outer one of the same name give two warnings', async () => {
    const frame = `<w:r><w:drawing><wp:inline><a:graphic><a:graphicData uri="http://schemas.openxmlformats.org/drawingml/2006/diagram"><dgm:relIds r:dm="${SMARTART_REL_ID.dm}"/></a:graphicData></a:graphic></wp:inline></w:drawing></w:r>`
    const smartArt = { rawData: '<dgm:dataModel' }
    const inner = buildDocx({ body: w.p(w.r('İç şema') + frame), smartArt })
    const r = await read(outer(chunk('afchunk.docx', DOCX_PACKAGE, inner), { smartArt }))
    const skipped = (part: string) =>
      expect.objectContaining({ code: 'PART_SKIPPED', part, message: expect.stringContaining('skipped: ') })
    expect([r.text, r.warnings]).toEqual([
      'Dış\n\nönce\n\nİç şema\n\nsonra',
      [skipped('word/diagrams/data1.xml'), skipped('word/afchunk.docx!/word/diagrams/data1.xml')],
    ])
    // Warnings stay when the chunk is then skipped whole: that skip names the chunk's part.
    const brokenBody = buildDocx({ body: `${w.p(w.r('İç şema') + frame)}<w:p>`, smartArt })
    const whole = await read(outer(chunk('afchunk.docx', DOCX_PACKAGE, brokenBody)))
    expect([whole.text, whole.warnings]).toEqual([
      'Dış\n\nönce\n\nsonra',
      [skipped('word/afchunk.docx!/word/diagrams/data1.xml'), skipped('word/afchunk.docx')],
    ])
  })
  it('an embedded document is read no further than its recording: a limit its rest would pass does not fail', async () => {
    const deep = `${'<w:customXml>'.repeat(600)}${'</w:customXml>'.repeat(600)}`
    const inner = buildDocx({ body: w.para('x'.repeat(150)) + deep })
    const r = await read(outer(chunk('afchunk.docx', DOCX_PACKAGE, inner)), { limits: { maxOutputChars: 100 } })
    expect([r.status, r.text, r.warnings]).toEqual([
      'partial',
      'Dış\n\nönce',
      [expect.objectContaining({ code: 'OUTPUT_TRUNCATED', limit: 'maxOutputChars' })],
    ])
  })
  it('the warnings of an embedded document name the first-level part', async () => {
    const chart =
      '<w:p><w:r><w:drawing><wp:inline><a:graphic><a:graphicData uri="http://schemas.openxmlformats.org/drawingml/2006/chart"/></a:graphic></wp:inline></w:drawing></w:r></w:p>'
    const r = await read(outer(chunk('afchunk.docx', DOCX_PACKAGE, buildDocx({ body: chart + w.para('iç') }))))
    expect([r.text, r.warnings]).toEqual([
      'Dış\n\nönce\n\niç\n\nsonra',
      [expect.objectContaining({ code: 'UNSUPPORTED_CONTENT', kind: 'chart', part: 'word/afchunk.docx' })],
    ])
    // They are given as the chunk is read, before the story: also for a chunk that never plays.
    const unplayed = await read({
      body: w.para('x'),
      ...chunk('afchunk.docx', DOCX_PACKAGE, buildDocx({ body: chart + w.para('iç') })),
    })
    expect([unplayed.text, unplayed.warnings]).toEqual([
      'x',
      [expect.objectContaining({ code: 'UNSUPPORTED_CONTENT', kind: 'chart', part: 'word/afchunk.docx' })],
    ])
  })
  it('reads the chunks of a header through its own relationships', async () => {
    const r = await read({
      body: `${w.para('x')}<w:sectPr><w:headerReference w:type="default" r:id="rIdH1"/></w:sectPr>`,
      headers: { rIdH1: `${w.para('Üst')}<w:altChunk r:id="rIdC"/>` },
      parts: {
        'word/_rels/header-rIdH1.xml.rels': `<Relationships xmlns="http://schemas.openxmlformats.org/package/2006/relationships"><Relationship Id="rIdC" Type="${DOCX_REL.aFChunk}" Target="h.txt"/></Relationships>`,
        'word/h.txt': 'üst metin',
      },
      overrides: { 'word/h.txt': 'text/plain' },
    })
    expect(r.blocks.map((b) => `${b.source.part}:${b.text}`)).toEqual(['body:x', 'header:Üst', 'header:üst metin'])
  })
  it('reads a part once in the document: a header naming the body’s chunk plays nothing', async () => {
    const r = await read({
      body: `${w.para('x')}<w:altChunk r:id="rIdC"/><w:sectPr><w:headerReference w:type="default" r:id="rIdH1"/></w:sectPr>`,
      rels: [{ id: 'rIdC', type: DOCX_REL.aFChunk, target: 'a.txt' }],
      headers: { rIdH1: `${w.para('Üst')}<w:altChunk r:id="rIdC"/>` },
      parts: {
        'word/_rels/header-rIdH1.xml.rels': `<Relationships xmlns="http://schemas.openxmlformats.org/package/2006/relationships"><Relationship Id="rIdC" Type="${DOCX_REL.aFChunk}" Target="a.txt"/></Relationships>`,
        'word/a.txt': 'bir kez',
      },
      overrides: { 'word/a.txt': 'text/plain' },
    })
    expect(r.blocks.map((b) => `${b.source.part}:${b.text}`)).toEqual(['body:x', 'body:bir kez', 'header:Üst'])
  })
})

describe('a cut chunk keeps what precedes it', () => {
  // Under maxOutputChars 100 the recording of this chunk is 'bir', 'iki' and the first 101 x's: it is cut there.
  const cutChunk = chunk('a.txt', 'text/plain', `bir\niki\n${'x'.repeat(200)}`)
  const box = (inner: string, hidden = false) =>
    `<w:r>${hidden ? '<w:rPr><w:vanish/></w:rPr>' : ''}<w:pict><v:shape><v:textbox><w:txbxContent>${inner}</w:txbxContent></v:textbox></v:shape></w:pict></w:r>`
  const limits = { maxOutputChars: 100 }
  const truncated = [expect.objectContaining({ code: 'OUTPUT_TRUNCATED', limit: 'maxOutputChars' })]

  it('in a cell: the rows before it and the cells before it in its row are kept, nothing after it', async () => {
    const table = w.tbl(
      w.tr(w.tc(w.para('A1')) + w.tc(w.para('B1'))) +
        w.tr(w.tc(`${w.para('A2')}<w:altChunk r:id="rIdC"/>${w.para('A2 sonra')}`) + w.tc(w.para('B2'))) +
        w.tr(w.tc(w.para('A3')) + w.tc(w.para('B3'))),
      2,
    )
    const fits = await read(
      { body: w.para('önce') + table + w.para('sonra'), ...chunk('a.txt', 'text/plain', 'l1\nl2\nl3\nl4\nl5') },
      // The recording holds three blocks, l1 to l3, and is cut at the fourth: the row it is in fits the output.
      { limits: { maxBlocks: 3 } },
    )
    expect([fits.status, fits.blocks.map((b) => (b.kind === 'table' ? b.rows : b.text)), fits.warnings]).toEqual([
      'partial',
      [
        'önce',
        [
          ['A1', 'B1'],
          // B2 is not read: its position is null.
          ['A2\nl1\nl2\nl3\nl4', null],
        ],
      ],
      [expect.objectContaining({ code: 'OUTPUT_TRUNCATED', limit: 'maxBlocks' })],
    ])
    // A cut row that does not fit is dropped by the output, which stops there: the rows before it stay.
    const r = await read({ body: w.para('önce') + table + w.para('sonra'), ...cutChunk }, { limits })
    expect([r.text, r.warnings]).toEqual([tt('önce\n\nA1 | B1'), truncated])
  })
  /**
   * A chunk in quiet content, which never plays, spends 55 of the 60 characters first (decision 140): the recording of
   * a.txt is then 'bir' and 'iki', cut there. It fits the output, so what the reader writes after it would show.
   */
  const spent = (body: string): DocxSpec => ({
    body: `<w:sdt><w:sdtPr><w:showingPlcHdr/></w:sdtPr><w:sdtContent><w:altChunk r:id="rIdQ"/></w:sdtContent></w:sdt>${body}`,
    rels: [
      { id: 'rIdQ', type: DOCX_REL.aFChunk, target: 'q.txt' },
      { id: 'rIdC', type: DOCX_REL.aFChunk, target: 'a.txt' },
      { id: 'rIdH', type: DOCX_REL.aFChunk, target: 'h.html' },
    ],
    parts: { 'word/q.txt': 'q'.repeat(55), 'word/a.txt': 'bir\niki\nüç', 'word/h.html': '<p>x</p>' },
    overrides: { 'word/q.txt': 'text/plain', 'word/a.txt': 'text/plain', 'word/h.html': 'text/html' },
  })
  const fitting = { maxOutputChars: 60 }
  it('in a text box: its anchor, all its text, and the box up to the cut are kept; later boxes are not', async () => {
    const anchor = w.p(
      box(`${w.para('kutu1')}<w:altChunk r:id="rIdC"/>${w.para('kutu1 sonra')}`) +
        w.r('çapa') +
        box(w.para('kutu2')) +
        w.r('son'),
    )
    const r = await read(spent(w.para('önce') + anchor + w.para('sonra')), { limits: fitting })
    expect([r.blocks.map((b) => b.text), r.warnings]).toEqual([['önce', 'çapason', 'kutu1', 'bir', 'iki'], truncated])
    // A cut recording that does not fit the output stops it where it does not: the anchor and the box before it stay.
    const long = await read({ body: w.para('önce') + anchor + w.para('sonra'), ...cutChunk }, { limits })
    expect([long.blocks.map((b) => b.text), long.warnings]).toEqual([
      ['önce', 'çapason', 'kutu1', 'bir', 'iki'],
      truncated,
    ])
    // After the cut the anchor's runs and equations are read; no paragraph, table, text box (even one written
    // directly in a run), altChunk or element of another namespace (a chart) in it.
    const chart =
      '<w:r><w:drawing><wp:inline><a:graphic><a:graphicData uri="http://schemas.openxmlformats.org/drawingml/2006/chart"/></a:graphic></wp:inline></w:drawing></w:r>'
    const rest = w.p(
      box('<w:altChunk r:id="rIdC"/>') +
        w.r('çapa') +
        `<w:r><w:txbxContent>${w.para('kutu3')}</w:txbxContent></w:r>` +
        w.para('iç') +
        w.tbl(w.tr(w.tc(w.para('hücre'))), 1) +
        '<w:altChunk r:id="rIdH"/>' +
        chart +
        w.r('son') +
        '<m:oMath><m:r><m:t>x</m:t></m:r></m:oMath>',
    )
    const after = await read(spent(w.para('önce') + rest + w.para('sonra')), { limits: fitting })
    expect([after.blocks.map((b) => b.text), after.warnings]).toEqual([['önce', 'çapasonx', 'bir', 'iki'], truncated])
  })
  it('in a hidden text box: the same, hidden; counted either way, written with include.hidden', async () => {
    const spec = {
      body: w.para('önce') + w.p(box('<w:altChunk r:id="rIdC"/>', true) + w.r('çapa')) + w.para('sonra'),
      ...cutChunk,
    }
    const off = await read(spec, { limits })
    expect([off.blocks.map((b) => b.text), off.hidden, off.warnings]).toEqual([
      ['önce', 'çapa'],
      expect.objectContaining({ paragraphs: 3, complete: false }),
      truncated,
    ])
    const on = await read(spec, { limits, include: { hidden: true } })
    expect([on.blocks.map((b) => b.text), on.hidden, on.warnings]).toEqual([
      ['önce', 'çapa', 'bir', 'iki'],
      expect.objectContaining({ paragraphs: 3, complete: false }),
      truncated,
    ])
  })
  it('in a paragraph: the chunk plays before it, so the paragraph is not written', async () => {
    const r = await read(spent(w.para('önce') + w.p(`${w.r('a')}<w:altChunk r:id="rIdC"/>${w.r('b')}`) + w.para('z')), {
      limits: fitting,
    })
    expect([r.text, r.warnings]).toEqual(['önce\n\nbir\n\niki', truncated])
  })
  it('at the story level: the output stops after it at once', async () => {
    const r = await read(outer(cutChunk), { limits })
    expect([r.text, r.warnings]).toEqual(['Dış\n\nönce\n\nbir\n\niki', truncated])
  })
  /** As `spent`, but the quiet chunk spends all 60 characters and is cut: a.txt's recording is empty, cut at once. */
  const allSpent = (body: string): DocxSpec => {
    const spec = spent(body)
    return { ...spec, parts: { ...spec.parts, 'word/q.txt': 'q'.repeat(61) } }
  }
  it('a paragraph waiting at the cut to join the next is kept: it precedes the cut', async () => {
    const hiddenMark = '<w:rPr><w:vanish/></w:rPr>'
    const r = await read(allSpent(`${w.para('önce', hiddenMark)}<w:altChunk r:id="rIdC"/>${w.para('sonra')}`), {
      limits: fitting,
    })
    expect([r.status, r.text, r.warnings]).toEqual(['partial', 'önce', truncated])
    // So is the last paragraph of a cut recording waiting to join the next: 'içerik' spends the last 5 characters and
    // more, so the recording is cut after it.
    const spec = spent(`${w.para('önce')}<w:altChunk r:id="rIdC"/>${w.para('sonra')}`)
    const inner = buildDocx({ body: w.para('içerik', hiddenMark) + w.para('son') })
    const last = await read(
      {
        ...spec,
        parts: { ...spec.parts, 'word/a.txt': inner },
        overrides: { ...spec.overrides, 'word/a.txt': DOCX_PACKAGE },
      },
      { limits: fitting },
    )
    expect([last.text, last.warnings]).toEqual(['önce\n\niçerik', truncated])
    // A text box that ended before the cut chunk in that chunk's paragraph waits for the next paragraph the sink is
    // given, the chunk's first. The cut recording here gave none, so the box still waits when draining ends and is
    // placed at the cut, as at the end of a note (decision 127), though uncut it would follow the chunk's first
    // paragraph, past the cut: a side effect tolerated for malformed input, an altChunk inside a w:p (decision 160).
    const boxed = w.p(`${box(w.para('kutu'))}${w.r('a')}<w:altChunk r:id="rIdC"/>${w.r('b')}`)
    const placed = await read(allSpent(w.para('önce') + boxed + w.para('sonra')), { limits: fitting })
    expect([placed.blocks.map((b) => b.text), placed.warnings]).toEqual([['önce', 'kutu'], truncated])
  })
})

describe('what the recordings hold, under EDGE_LIMITS (spec §5.2)', () => {
  /**
   * The most memory retained after a full garbage collection while the document `bytes` is read, under EDGE_LIMITS
   * (heldWhileReading: sampled at every 64th check of the signal, which the reader makes per chunk, and once the result
   * is returned): what the reading held at once, without the garbage a collection frees (the peak in use after any
   * collection also sees that, and varies from run to run by more than it measures).
   */
  const held = async (bytes: Uint8Array): Promise<number> => {
    const { held, kept } = await heldWhileReading(bytes, { limits: EDGE_LIMITS })
    return Math.max(held, kept)
  }
  /**
   * What reading `direct` holds through an altChunk, and placed directly in the body: the first is at most twice the
   * second and SMALL. Before the recordings were compact (Task 16, fix round 1), the peaks were 127 MB against 8 MB
   * (400k empty cells) and 140 MB against 18 MB (450k one-character paragraphs).
   */
  const SMALL = 8 * MiB
  const compare = async (direct: DocxSpec): Promise<{ chunk: number; body: number }> => {
    const bytes = buildDocx(direct)
    const chunked = buildDocx({
      body: `${w.para('önce')}<w:altChunk r:id="rIdC"/>${w.para('sonra')}`,
      ...chunk('c.docx', DOCX_PACKAGE, bytes),
    })
    return { body: await held(bytes), chunk: await held(chunked) }
  }
  const P = '<w:p><w:r><w:t>a</w:t></w:r></w:p>'

  it('400k empty cells', async () => {
    const { chunk, body } = await compare({
      body: w.tbl(w.tr(w.tc('').repeat(1000)).repeat(400), 1000) + w.para('son'),
    })
    expect(chunk).toBeLessThanOrEqual(2 * body + SMALL)
  })
  it('450k one-character paragraphs', async () => {
    const { chunk, body } = await compare({ body: P.repeat(450_000) })
    expect(chunk).toBeLessThanOrEqual(2 * body + SMALL)
  })
  it('450k one-character paragraphs in one cell: no more than maxBlocks of them are recorded', async () => {
    // Directly, a cell's paragraphs are joined into its bounded text (2 MiB here); recorded, each is an event.
    const { chunk, body } = await compare({ body: w.tbl(w.tr(w.tc(P.repeat(450_000))), 1) })
    expect(chunk).toBeLessThanOrEqual(2 * body + SMALL)
  })
})

describe('relationships and content types', () => {
  const rels = (...list: DocxRel[]) => list
  it('a second relationship to a part read already is an empty recording; an unsupported chunk warns at its first reference', async () => {
    const r = await read({
      body: '<w:altChunk r:id="rIdC"/><w:altChunk r:id="rIdD"/><w:altChunk r:id="rIdH"/><w:altChunk r:id="rIdH"/>',
      rels: rels(
        { id: 'rIdC', type: DOCX_REL.aFChunk, target: 'a.txt' },
        { id: 'rIdD', type: DOCX_REL.aFChunk, target: '/WORD/A.txt' },
        { id: 'rIdH', type: DOCX_REL.aFChunk, target: 'h.html' },
      ),
      parts: { 'word/a.txt': 'metin', 'word/h.html': '<p>x</p>' },
      overrides: { 'word/a.txt': 'text/plain', 'word/h.html': 'text/html' },
    })
    expect([r.text, r.warnings.map((x) => [x.kind, x.count])]).toEqual(['metin', [['altchunk', 1]]])
  })
  it('an altChunk that names no internal aFChunk relationship plays nothing', async () => {
    const r = await read({
      body: `<w:altChunk r:id="rIdYok"/><w:altChunk/><w:altChunk r:id="rIdX"/><w:altChunk r:id="rIdStyles"/>${w.para('x')}`,
      styles: '',
      rels: rels({ id: 'rIdX', type: DOCX_REL.aFChunk, target: 'https://example.com/a.docx', external: true }),
    })
    expect([r.text, r.warnings]).toEqual(['x', []])
  })
  it('reads each aFChunk relationship before the story, referenced or not: a missing part is PART_SKIPPED', async () => {
    const r = await read({
      body: w.para('x'),
      rels: rels({ id: 'rIdC', type: DOCX_REL.aFChunk, target: 'yok.docx' }),
    })
    expect([r.status, r.text, r.warnings]).toEqual([
      'partial',
      'x',
      [
        {
          code: 'PART_SKIPPED',
          part: 'word/yok.docx',
          message: 'The part could not be read and was skipped: Part not found',
        },
      ],
    ])
  })
  it('compares content types ignoring case and parameters', async () => {
    const r = await read(outer(chunk('a.txt', 'Text/Plain; charset=windows-1254', enc('düz metin'))))
    expect(r.text).toBe('Dış\n\nönce\n\ndüz metin\n\nsonra')
    const template = 'APPLICATION/vnd.openxmlformats-officedocument.wordprocessingml.template.main+xml'
    expect((await read(outer(chunk('a.dotx', template, buildDocx({ body: w.para('şablon') }))))).text).toBe(
      'Dış\n\nönce\n\nşablon\n\nsonra',
    )
  })
  it('plain text: whitespace-only lines and an empty part give nothing; a lone CR ends a line', async () => {
    const lines = async (bytes: Uint8Array | string) =>
      (await read(outer(chunk('a.txt', 'text/plain', bytes)))).blocks.map((b) => b.text).slice(2, -1)
    expect(await lines('bir\r\riki \t\r\n\t \n')).toEqual(['bir', 'iki'])
    expect(await lines('')).toEqual([])
    expect(await lines(new Uint8Array([0xef, 0xbb, 0xbf]))).toEqual([])
    expect(await lines('x')).toEqual(['x'])
  })
  it('decodes plain text across the 64 KiB slices a stored part is read in: a character or a CRLF split by them', async () => {
    // Bytes 65535–65536 are the two of 'ğ'; the CR is byte 131071, the last of the second slice, its LF the next.
    const text = `${'a'.repeat(65_535)}ğ\r${'b'.repeat(65_533)}\r\nc`
    const bytes = zip(docxFiles(outer(chunk('a.txt', 'text/plain', text))), { level: 0 })
    const r = asSuccess(await extractWith({ docx: opcReader(readDocx) }, bytes))
    expect(r.blocks.map((b) => [b.text.length, b.text.slice(-2)])).toEqual([
      [3, 'ış'],
      [4, 'ce'],
      [65_536, 'ağ'],
      [65_533, 'bb'],
      [1, 'c'],
      [5, 'ra'],
    ])
  })
})

it('names the outer part for bytes an embedded document could not decode (CEK-8)', async () => {
  const main = enc(
    '<w:document xmlns:w="http://schemas.openxmlformats.org/wordprocessingml/2006/main"><w:body><w:p><w:r>' +
      '<w:t>iç_metin</w:t></w:r></w:p></w:body></w:document>',
  )
  main[main.indexOf(0x5f)] = 0xff
  const files = docxFiles({ body: '' })
  files['word/document.xml'] = main
  const r = await read(outer(chunk('afchunk.docx', DOCX_PACKAGE, zip(files))))
  expect(r.warnings.map((x) => [x.code, x.part, x.count])).toEqual([['UNSUPPORTED_ENCODING', 'word/afchunk.docx', 1]])
  expect(r.text).toContain('iç�metin')
})
