// Ek A (spec §11): one regression test per core and PPTX item of the officeparser audit, through the public entry
// points. The items covered elsewhere: A2 (test/unit/zip/inflate.test.ts), A4 and A6 (test/fuzz, globals.test.ts),
// A5 and A8 (test/unit/core/run.test.ts), A9 (test/unit/api/options.test.ts), the alt-producer half of A7
// (test/formats/pptx/slides.test.ts, notes-footers.test.ts), P3's notes and SmartArt halves
// (test/formats/pptx/notes-footers.test.ts, smartart.test.ts), P4 (notes-footers.test.ts), P6
// (test/formats/pptx/slides.test.ts), O2 (test/policy, size-limit) and O3 (no-network.test.ts).
import type { TableBlock } from '../../src/index.ts'
import { extract, extractText } from '../../src/index.ts'
import { extract as extractPptx, extractText as extractPptxText } from '../../src/pptx.ts'
import { normalizeText } from '../../src/text/normalize.ts'
import { pptFile } from '../helpers/cfb.ts'
import { asSuccess, enc, minimalDocx, minimalXlsx, utf16le } from '../helpers/common.ts'
import { buildPptx, CORE, type PptxSpec, shape, slideXml, smartArtDeck } from '../helpers/pptx.ts'

const read = async (spec: PptxSpec) => asSuccess(await extract(buildPptx(spec)))

it('js-officeparser/pptx offers extract and extractText only (spec §6)', async () => {
  expect(Object.keys(await import('../../src/pptx.ts')).sort()).toEqual(['extract', 'extractText'])
})

describe('A1: the format comes from the content alone', () => {
  it('a DOCX or XLSX (whatever its name was) is named as such, with the pre-release that reads it', async () => {
    expect(await extract(minimalDocx())).toMatchObject({
      status: 'error',
      format: 'docx',
      error: { code: 'UNSUPPORTED_FORMAT', message: expect.stringContaining('2.0.0-alpha.1') },
    })
    expect(await extract(minimalXlsx())).toMatchObject({
      status: 'error',
      format: 'xlsx',
      error: { code: 'UNSUPPORTED_FORMAT', message: expect.stringContaining('2.0.0-alpha.2') },
    })
  })
  it('a PPTX given as bare bytes is read by both entry points', async () => {
    const deck = buildPptx({ slides: [{ shapes: shape.title('A') + shape.body(['b']) }] })
    const root = await extract(deck)
    expect([root.status, root.format, root.text]).toEqual(['ok', 'pptx', 'A\n\nb'])
    expect(await extractPptx(deck)).toEqual(root)
    expect(await extractText(deck)).toBe('A\n\nb')
    expect(await extractPptxText(deck)).toBe('A\n\nb')
  })
  it('js-officeparser/pptx names what else it was given: DOCX, PDF, an encrypted PPT', async () => {
    expect(await extractPptx(minimalDocx())).toMatchObject({
      status: 'error',
      format: 'docx',
      error: {
        code: 'UNSUPPORTED_FORMAT',
        message: 'This entry point (js-officeparser/pptx) reads only PPTX files; the input is DOCX.',
      },
    })
    expect(await extractPptx(enc('%PDF-1.7\n'))).toMatchObject({
      status: 'error',
      format: 'pdf',
      error: { code: 'UNSUPPORTED_FORMAT' },
    })
    expect(await extractPptx(pptFile(true))).toMatchObject({
      status: 'error',
      format: 'ppt',
      error: { code: 'ENCRYPTED' },
    })
    await expect(extractPptxText(minimalDocx())).rejects.toMatchObject({ name: 'ExtractError', format: 'docx' })
  })
})

it('A3: the output budget stops the reading: the rest of a 7 MB part is never inflated', async () => {
  const paragraphs = Array.from({ length: 200_000 }, (_, i) => `<a:p><a:r><a:t>p${i}</a:t></a:r></a:p>`).join('')
  const slide = slideXml(shape.textBox(['']).replace(/<a:p>.*<\/a:p>/, () => paragraphs))
  // Read to the end, the slide alone would cross maxTotalBytes.
  expect(slide.length).toBeGreaterThan(6 << 20)
  const deck = buildPptx({ slides: [{ shapes: '' }], extra: { 'ppt/slides/slide1.xml': slide } })
  const r = asSuccess(await extract(deck, { limits: { maxBlocks: 1000, maxTotalBytes: 1 << 20 } }))
  expect(r.status).toBe('partial')
  expect(r.blocks).toHaveLength(1000)
  expect(r.blocks.at(-1)?.text).toBe('p999')
  expect(r.warnings).toEqual([expect.objectContaining({ code: 'OUTPUT_TRUNCATED', limit: 'maxBlocks' })])
})

it('A3: a long text, which the parser sends in pieces of 16 Ki characters, reads whole in every reader', async () => {
  // Written as 'a&lt;' 50,000 times: a piece per letter and per reference, which the parser joins and sends on in
  // pieces of 16 Ki characters, so that it never holds a long text whole. Each reader joins the pieces again.
  const long = 'a<'.repeat(50_000)
  const written = 'a&lt;'.repeat(50_000)
  const M = 'http://schemas.openxmlformats.org/officeDocument/2006/math'
  const equation = shape
    .textBox([''])
    .replace(
      /<a:p>.*<\/a:p>/,
      () => `<a:p><m:oMathPara xmlns:m="${M}"><m:oMath><m:r><m:t>${written}</m:t></m:r></m:oMath></m:oMathPara></a:p>`,
    )
  const shown = (text: string) => (text === long ? 'long' : `${text.length} other characters`)
  const texts = (r: Awaited<ReturnType<typeof read>>) =>
    r.blocks.map((b) => (b.kind === 'table' ? b.rows.map((row) => row.map((c) => shown(String(c)))) : shown(b.text)))

  const dataModel = smartArtDeck({
    data: [{ type: 'doc' }, { text: long }],
    cxn: [{ src: 0, dest: 1 }],
    before: shape.title(long) + shape.table([[long, 'x']]) + equation,
  })
  ;(dataModel.slides[0] as { notes?: string }).notes = shape.body([long])
  dataModel.core = CORE(written, 'Tester')
  const r = await read(dataModel)
  expect(r.status).toBe('ok')
  expect(texts(r)).toEqual(['long', [['long', '1 other characters']], 'long', 'long', 'long'])
  expect(shown(r.metadata.title ?? '')).toBe('long')

  const drawing = await read(smartArtDeck({ data: [{ type: 'doc' }, { text: 'model' }], drawing: [long] }))
  expect(texts(drawing)).toEqual(['long'])
})

describe('A7: namespaces are resolved by URI', () => {
  const CHART = 'http://schemas.openxmlformats.org/drawingml/2006/chart'
  /** A deck that touches every namespace the PPTX reader resolves: shapes, a table, a chart, notes and SmartArt. */
  const deck = (): PptxSpec => {
    const smartArt = smartArtDeck({
      data: [{ type: 'doc' }, { text: 'd1' }, { text: 'd2' }],
      cxn: [
        { src: 0, dest: 1, srcOrd: 0 },
        { src: 0, dest: 2, srcOrd: 1 },
      ],
      before: shape.title('T') + shape.body(['b', { text: 'n', bullet: 'none' }]),
      after:
        shape.table([['x', { text: 'y', gridSpan: 2 }, 'z']], { gridCols: 3 }) +
        shape.graphicFrame(CHART, `<c:chart xmlns:c="${CHART}" r:id="rIdChart"/>`) +
        shape.textBox([{ text: 'k', bullet: 'autonum' }], { hidden: '1' }),
    })
    const slide = { ...(smartArt.slides[0] as PptxSpec['slides'][number]), notes: shape.body(['note']) }
    return { ...smartArt, slides: [slide, { shapes: shape.ph('ftr', 'F') + shape.textBox(['s2']) }] }
  }

  it('Strict OOXML gives the result Transitional gives', async () => {
    const transitional = await read(deck())
    expect(transitional.text).toBe('T\n\nb\n\nn\n\nd1\n\nd2\n\nx | y\n\nnote\n\ns2\n\nF')
    expect(transitional.warnings).toMatchObject([{ code: 'UNSUPPORTED_CONTENT', kind: 'chart' }])
    expect(transitional.metadata).toMatchObject({ title: 'Deck', application: 'Microsoft Office PowerPoint' })
    expect(await read({ ...deck(), strict: true })).toEqual(transitional)
  })
  it('Strict OOXML under other prefixes gives the same result too', async () => {
    const transitional = await read(deck())
    const other = await read({ ...deck(), strict: true, prefixes: { p: 'pml', a: 'dml', r: 'rel' } })
    expect(other).toEqual(transitional)
  })
})

it('A10: UTF-16LE parts with a byte order mark are read as UTF-16', async () => {
  const utf16 = (xml: string) => utf16le(xml.replace('encoding="UTF-8"', 'encoding="UTF-16"'))
  const r = await read({
    slides: [{ shapes: '' }],
    extra: {
      'ppt/slides/slide1.xml': utf16(slideXml(shape.title('Başlık ğüşİı') + shape.textBox(['日本語 👍🏽']))),
      'docProps/core.xml': utf16(CORE('Sunum — çğ', 'Tester')),
    },
  })
  expect([r.status, r.text]).toEqual(['ok', 'Başlık ğüşİı\n\n日本語 👍🏽'])
  expect(r.metadata).toMatchObject({ title: 'Sunum — çğ', author: 'Tester' })
})

it('A11: a timeout fires during a long extraction: it rejects with the TimeoutError', async () => {
  const body = (i: number) => shape.body(Array.from({ length: 500 }, (_, k) => `slide ${i} paragraph ${k}`))
  const deck = buildPptx({ slides: Array.from({ length: 300 }, (_, i) => ({ shapes: body(i) })) })
  await expect(extract(deck, { signal: AbortSignal.timeout(10) })).rejects.toMatchObject({ name: 'TimeoutError' })
})

it('P1: body placeholder paragraphs are list items without a bullet of their own', async () => {
  const r = await read({ slides: [{ shapes: shape.body(['a', 'b']) }] })
  expect(r.blocks.map((b) => [b.kind, b.text])).toEqual([
    ['list-item', 'a'],
    ['list-item', 'b'],
  ])
})

it('P2: numbered lists in two shapes are not numbered on: no numbers at all', async () => {
  const numbered = (text: string) => shape.body([{ text, bullet: 'autonum' }])
  const r = await read({ slides: [{ shapes: numbered('x') + numbered('y') }] })
  expect(r.text).toBe('x\n\ny')
  expect(r.blocks).toMatchObject([
    { kind: 'list-item', ordered: true, level: 0, text: 'x' },
    { kind: 'list-item', ordered: true, level: 0, text: 'y' },
  ])
})

it('P3: a corrupt slide layout or master is never opened: the result is ok', async () => {
  const r = await read({
    slides: [{ shapes: shape.title('A') }],
    extra: { 'ppt/slideLayouts/slideLayout1.xml': '<broken', 'ppt/slideMasters/slideMaster1.xml': '<?xml' },
  })
  expect([r.status, r.text, r.warnings]).toEqual(['ok', 'A', []])
})

it('P5: line breaks and fields in a table cell are kept', async () => {
  const xml =
    '<a:p><a:r><a:t>a</a:t></a:r><a:br/><a:r><a:t>b</a:t></a:r><a:fld type="slidenum"><a:t>7</a:t></a:fld></a:p>'
  const r = await read({ slides: [{ shapes: shape.table([[{ xml }]]) }] })
  expect((r.blocks[0] as TableBlock).rows).toEqual([['a\nb7']])
})

it('P7: dates and slide numbers are dropped; a footer repeated on every slide comes once, at the end', async () => {
  const slide = (title: string) => ({
    shapes: shape.title(title) + shape.ph('dt', '10.12.2026') + shape.ph('sldNum', '3') + shape.ph('ftr', 'Şirket'),
  })
  const r = await read({ slides: [slide('A'), slide('B'), slide('C')] })
  expect(r.text).toBe('A\n\nB\n\nC\n\nŞirket')
  expect(r.blocks.at(-1)?.source).toEqual({ format: 'pptx', slide: 1, hidden: false, part: 'footer' })
})

it('P8: shapes come in shape-tree order, not by position', async () => {
  const r = await read({
    slides: [{ shapes: shape.textBox(['lower'], { y: 5_000_000 }) + shape.textBox(['upper'], { y: 100 }) }],
  })
  expect(r.text).toBe('lower\n\nupper')
})

describe('baseline (Ek A taban çizgisi)', () => {
  it('notes come right after their slide, whatever the notes part is called', async () => {
    const r = await read({
      slides: [
        { shapes: shape.title('A'), notes: shape.body(['n']), notesPart: 'ppt/notesSlides/weird.xml' },
        { shapes: shape.title('B') },
      ],
    })
    expect(r.text).toBe('A\n\nn\n\nB')
    expect(r.blocks[1]?.source).toEqual({ format: 'pptx', slide: 1, hidden: false, part: 'notes' })
  })
  it('the prompt text of layouts and masters never leaks', async () => {
    const r = await read({
      slides: [{ shapes: shape.title('') + shape.body([]) }, { shapes: shape.title('T') }],
      layoutText: 'Click to add title',
    })
    expect(r.text).toBe('T')
    expect(r.text).not.toContain('Click to')
  })
})

it('emoji (ZWJ included), CJK and RTL survive deflate chunking', async () => {
  const big = '👍🏽 👨‍👩‍👧 مرحبا می‌خواهم 日本語 '.repeat(20_000)
  const r = await extract(buildPptx({ slides: [{ shapes: shape.textBox([big]) }] }))
  expect(r.text).toBe(normalizeText(big))
  expect(r.text).toContain('👨‍👩‍👧')
})
