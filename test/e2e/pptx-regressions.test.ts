// Ek A (spec §11): one regression test per core and PPTX item of the officeparser audit, through the public entry
// points. The items covered elsewhere: A2 (test/unit/zip/inflate.test.ts), A4 and A6 (test/fuzz, globals.test.ts),
// A5 and A8 (test/unit/core/run.test.ts), A9 (test/unit/api/options.test.ts), the alt-producer half of A7
// (test/formats/pptx/slides.test.ts, notes-footers.test.ts), P3's notes and SmartArt halves
// (test/formats/pptx/notes-footers.test.ts, smartart.test.ts), P4 (notes-footers.test.ts), P6
// (test/formats/pptx/slides.test.ts), O2 (test/policy, size-limit) and O3 (no-network.test.ts).
import { inflateSync } from 'fflate'
import type { ExtractOptions, ExtractSuccess, TableBlock } from '../../src/index.ts'
import { EDGE_LIMITS, extract, extractText } from '../../src/index.ts'
import { extract as extractPptx, extractText as extractPptxText } from '../../src/pptx.ts'
import { normalizeText } from '../../src/text/normalize.ts'
import { pptFile } from '../helpers/cfb.ts'
import { asSuccess, enc, minimalDocx, minimalXlsx, utf16le } from '../helpers/common.ts'
import { MiB, retainedBytes } from '../helpers/heap.ts'
import { buildPptx, CORE, type PptxSpec, REL, shape, slideXml, smartArtDeck } from '../helpers/pptx.ts'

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
  // A metadata field keeps its first 65,536 characters, joined from several pieces.
  expect(r.metadata.title === long.slice(0, 65_536)).toBe(true)

  const drawing = await read(smartArtDeck({ data: [{ type: 'doc' }, { text: 'model' }], drawing: [long] }))
  expect(texts(drawing)).toEqual(['long'])
})

// The places raw text is joined in before it is normalized, for the A3 tests below.
const NS_M = 'http://schemas.openxmlformats.org/officeDocument/2006/math'
const before = shape.title('Önce') + shape.body(['giriş'])
const points = { cxn: [0, 1].map((k) => ({ src: 0, dest: k + 1, srcOrd: k })) }
/** Decks with `t` in each place raw text is joined before it is normalized, after a title and a paragraph. */
const places: Record<string, (t: string) => PptxSpec> = {
  'text box': (t) => ({ slides: [{ shapes: `${before}${shape.textBox([t])}${shape.body(['sonra'])}` }] }),
  title: (t) => ({ slides: [{ shapes: shape.body(['giriş']) + shape.title(['T', t]) }] }),
  footer: (t) => ({ slides: [{ shapes: before + shape.ph('ftr', t) }] }),
  'table cell': (t) => ({
    slides: [
      {
        shapes:
          before +
          shape.table([
            ['a', 'b'],
            ['c', t],
          ]),
      },
    ],
  }),
  notes: (t) => ({ slides: [{ shapes: before, notes: shape.body(['n', t]) }] }),
  'SmartArt data model': (t) =>
    smartArtDeck({ before, data: [{ type: 'doc' }, { text: 'p' }, { text: t }], ...points }),
  'SmartArt drawing': (t) =>
    smartArtDeck({ before, data: [{ type: 'doc' }, { text: 'p' }, { text: 'q' }], ...points, drawing: ['p', t] }),
  equation: (t) => ({
    slides: [{ shapes: '' }],
    extra: {
      'ppt/slides/slide1.xml': slideXml(
        before +
          shape
            .textBox([''])
            .replace(
              /<a:p>.*<\/a:p>/,
              () =>
                `<a:p><a:r><a:t>x = </a:t></a:r><m:oMath xmlns:m="${NS_M}"><m:r><m:t>${t}</m:t></m:r></m:oMath></a:p>`,
            ),
      ),
    },
  }),
}
const include = { notes: true, headersFooters: true }

describe('A3: a text is held only as far as an output could show it', () => {
  /**
   * Extracts the deck `spec` with a signal that is never aborted but, at every 64th check of it (the parser checks it
   * per chunk), measures the memory retained after a full garbage collection: the most the reading held at once
   * (`held`). `kept` is what is still retained once the result is returned: about what the result holds.
   */
  const heldWhileReading = async (
    spec: PptxSpec,
    options: ExtractOptions = {},
  ): Promise<{ held: number; kept: number; checks: number; r: ExtractSuccess }> => {
    const bytes = buildPptx(spec)
    let checks = 0
    let held = 0
    const base = retainedBytes()
    const signal = {
      reason: undefined,
      addEventListener() {},
      removeEventListener() {},
      get aborted() {
        if (++checks % 64 === 0) held = Math.max(held, retainedBytes() - base)
        return false
      },
    }
    const r = asSuccess(await extract(bytes, { ...options, signal: signal as unknown as AbortSignal }))
    const kept = retainedBytes() - base
    // The deck's text stays reachable to the end, so that freeing it while reading does not hide what reading held.
    expect(spec.slides.length).toBeGreaterThan(0)
    return { held, kept, checks, r }
  }
  /** A deck of one slide with one text box whose only paragraph is `p`, written as given. */
  const deckWith = (p: string): PptxSpec => ({
    slides: [{ shapes: '' }],
    extra: { 'ppt/slides/slide1.xml': slideXml(shape.textBox(['']).replace(/<a:p>.*<\/a:p>/, () => p)) },
  })

  it('one run of 100M characters, under the default limits (maxOutputChars 20M)', async () => {
    // Joined whole, the run alone held about 100 MiB, and normalizing it made two more copies.
    const { held, checks, r } = await heldWhileReading(deckWith(`<a:p><a:r><a:t>${'a'.repeat(1e8)}</a:t></a:r></a:p>`))
    expect(checks).toBeGreaterThan(64 * 50)
    expect(held).toBeLessThan(48 * MiB)
    expect(r).toMatchObject({
      status: 'partial',
      text: '',
      warnings: [{ code: 'OUTPUT_TRUNCATED', limit: 'maxOutputChars' }],
    })
  })
  it('a paragraph of 2M line breaks or of 1M runs', async () => {
    // Joined with `+=`, each break or run cost a 32-byte string node: about 60 and 50 MiB here.
    const breaks = await heldWhileReading(
      deckWith(`<a:p><a:r><a:t>x</a:t></a:r>${'<a:br/>'.repeat(2e6)}<a:r><a:t>y</a:t></a:r></a:p>`),
    )
    expect(breaks.held).toBeLessThan(16 * MiB)
    expect(breaks.r.text === `x${'\n'.repeat(2e6)}y`).toBe(true)
    const runs = await heldWhileReading(deckWith(`<a:p>${'<a:r><a:t>xy</a:t></a:r>'.repeat(1e6)}</a:p>`))
    expect(runs.held).toBeLessThan(16 * MiB)
    expect(runs.r.text === 'xy'.repeat(1e6)).toBe(true)
  })
  /** A paragraph that is one Office Math equation of `inner`. */
  const equation = (inner: string) => deckWith(`<a:p><m:oMath xmlns:m="${NS_M}">${inner}</m:oMath></a:p>`)
  it('an equation of 250k m:t leaves, side by side or as the items of one m:d, with maxOutputChars 1M', async () => {
    // Built whole before the paragraph got it, the equation's 5M characters held about 25 MiB.
    const leaf = `<m:r><m:t>${'q'.repeat(20)}</m:t></m:r>`
    for (const inner of [leaf.repeat(25e4), `<m:d>${`<m:e>${leaf}</m:e>`.repeat(25e4)}</m:d>`]) {
      const { held, r } = await heldWhileReading(equation(inner), { limits: { maxOutputChars: 1e6 } })
      expect(held).toBeLessThan(8 * MiB)
      expect(r.warnings).toMatchObject([{ code: 'OUTPUT_TRUNCATED', limit: 'maxOutputChars' }])
    }
  })
  it('an equation nested 20 deep, with 1M characters at each depth and maxOutputChars 1M', async () => {
    // No single part of it is longer than the limit, but each depth held its own: 20 MiB.
    const depth = `<m:d><m:e><m:r><m:t>${'q'.repeat(1e6)}</m:t></m:r>`
    const { held, r } = await heldWhileReading(equation(depth.repeat(20) + '</m:e></m:d>'.repeat(20)), {
      limits: { maxOutputChars: 1e6 },
    })
    expect(held).toBeLessThan(8 * MiB)
    expect(r.warnings).toMatchObject([{ code: 'OUTPUT_TRUNCATED', limit: 'maxOutputChars' }])
  })
  it('an equation nested 20 deep whose structures give their arguments out of order, 1M characters at each', async () => {
    // A structure's first argument may still come (no schema allows it after the others), so all of it is read: the
    // texts that only an output longer than the limit could show are dropped as it is, else they held 20 MiB.
    const q = `<m:r><m:t>${'q'.repeat(1e6)}</m:t></m:r>`
    const cases = [
      ['<m:f><m:den>', '</m:den></m:f>'],
      ['<m:sSubSup><m:e><m:r><m:t>e</m:t></m:r></m:e><m:sup>', '</m:sup></m:sSubSup>'],
      ['<m:nary><m:e>', '</m:e></m:nary>'],
    ]
    for (const [open, close] of cases) {
      const { held, r } = await heldWhileReading(equation(`${open}${q}`.repeat(20) + (close as string).repeat(20)), {
        limits: { maxOutputChars: 1e6 },
      })
      expect(held).toBeLessThan(8 * MiB)
      expect([r.text, r.warnings]).toMatchObject(['', [{ code: 'OUTPUT_TRUNCATED', limit: 'maxOutputChars' }]])
    }
  })
  it('an equation of 500k one-character m:t leaves, under EDGE_LIMITS', async () => {
    // Built with `+=`, each leaf cost a 32-byte string node: about 16 MiB here.
    const { held, r } = await heldWhileReading(equation('<m:r><m:t>q</m:t></m:r>'.repeat(5e5)), {
      limits: EDGE_LIMITS,
    })
    expect(held).toBeLessThan(8 * MiB)
    expect(r.text === 'q'.repeat(5e5)).toBe(true)
  })
  it('a slide with 200 hidden footers of 100k characters, with maxOutputChars 1M', async () => {
    // Every footer of hidden content was held until the slide was read: about 19 MiB.
    const footers = Array.from({ length: 200 }, (_, i) =>
      shape.ph('ftr', `${String.fromCharCode(97 + (i % 26)).repeat(1e5)}${i}`, { hidden: '1' }),
    )
    const { held, r } = await heldWhileReading(
      { slides: [{ shapes: shape.textBox(['x']) + footers.join('') }] },
      { limits: { maxOutputChars: 1e6 } },
    )
    expect(held).toBeLessThan(8 * MiB)
    expect([r.text, r.hidden.shapes]).toEqual(['x', 200])
  })
  it.each(Object.entries(places))('a text of 20M characters in a %s, with maxOutputChars 1M', async (_, deck) => {
    // Joined whole, the text alone held 20 MiB.
    const { held, checks, r } = await heldWhileReading(deck('a'.repeat(2e7)), {
      include,
      limits: { maxOutputChars: 1e6 },
    })
    expect(checks).toBeGreaterThan(64 * 10)
    expect(held).toBeLessThan(8 * MiB)
    expect(r.warnings).toMatchObject([{ code: 'OUTPUT_TRUNCATED', limit: 'maxOutputChars' }])
  })
  it('a metadata title of 16M characters, which no output limit counts, keeps its first 65,536', async () => {
    // Kept whole, the title held 16 MiB while its part was read, and as much in the result.
    const { held, kept, checks, r } = await heldWhileReading({
      slides: [{ shapes: '' }],
      core: CORE('a'.repeat(16 * MiB), 'b'),
    })
    expect(checks).toBeGreaterThan(64 * 3)
    expect(held).toBeLessThan(4 * MiB)
    expect(kept).toBeLessThan(4 * MiB)
    expect(r.metadata.title === 'a'.repeat(65_536)).toBe(true)
    expect([r.metadata.author, r.status]).toEqual(['b', 'empty'])
  })
})

describe('A3: a text cut where no output can show it gives the output of the whole text', () => {
  const M = 40

  it.each(Object.entries(places))('in a %s, in both output limit modes', async (_, deck) => {
    // Texts whose output is longer than M, however they are written; and one that is just too long.
    const long = ['a'.repeat(5 * M), 'ab \t\u00a0'.repeat(2 * M), 'x\u00ad\n'.repeat(2 * M), '😀'.repeat(M)]
    const tooLong = buildPptx(deck('z'.repeat(M + 1)))
    for (const onOutputLimit of ['truncate', 'error'] as const) {
      const opts = { include, limits: { maxOutputChars: M }, onOutputLimit }
      const expected = await extract(tooLong, opts)
      expect(expected.status).toBe(onOutputLimit === 'truncate' ? 'partial' : 'error')
      for (const t of long) expect(await extract(buildPptx(deck(t)), opts)).toEqual(expected)
    }
  })
  it.each(Object.entries(places))('in a %s, a text whose output is short is held whole', async (place, deck) => {
    const skipped = `${'\u00ad\u200b \t\u00a0'.repeat(10 * M)}`
    for (const [t, output] of [
      [`a${skipped}b`, 'a b'],
      // Line breaks at the end (in a title or an equation, text comes before it).
      [`${skipped}c${skipped}${'\n'.repeat(10 * M)}`, 'c'],
    ]) {
      const r = asSuccess(await extract(buildPptx(deck(t ?? '')), { include, limits: { maxOutputChars: M } }))
      expect([place, r.status, r.text.includes(output ?? '')]).toEqual([place, 'ok', true])
    }
  })
  it('an equation whose arguments come out of order or twice: the hidden summary is that of the whole text', async () => {
    // A visible footer's equation over the limit, its arguments out of order (no schema allows it), and the same
    // equation in schema order on a hidden slide: the hidden footer has the visible one's text, so it adds nothing.
    // Read only as far as the limit, the visible one lost the argument that comes first, and the hidden one counted.
    const L = 'L'.repeat(20)
    const t = (text: string) => `<m:r><m:t>${text}</m:t></m:r>`
    const footer = (inner: string) =>
      shape.ph('ftr', 'EQ').replace(/<a:p>.*<\/a:p>/, () => `<a:p><m:oMath xmlns:m="${NS_M}">${inner}</m:oMath></a:p>`)
    const cases = [
      [
        `<m:f><m:den>${t(L)}</m:den><m:num>${t('N')}</m:num></m:f>`,
        `<m:f><m:num>${t('N')}</m:num><m:den>${t(L)}</m:den></m:f>`,
      ],
      [
        `<m:sSubSup><m:e>${t('e')}</m:e><m:sup>${t(L)}</m:sup><m:sub>${t('s')}</m:sub></m:sSubSup>`,
        `<m:sSubSup><m:e>${t('e')}</m:e><m:sub>${t('s')}</m:sub><m:sup>${t(L)}</m:sup></m:sSubSup>`,
      ],
      [
        `<m:nary><m:e>${t(L)}</m:e><m:sub>${t('i')}</m:sub></m:nary>`,
        `<m:nary><m:sub>${t('i')}</m:sub><m:e>${t(L)}</m:e></m:nary>`,
      ],
      [
        `<m:f><m:num>${t('a')}</m:num><m:den>${t(L)}</m:den><m:num>${t('b')}</m:num></m:f>`,
        `<m:f><m:num>${t('ab')}</m:num><m:den>${t(L)}</m:den></m:f>`,
      ],
    ]
    for (const [unordered, ordered] of cases) {
      const deck = (visible: string) =>
        buildPptx({ slides: [{ shapes: footer(visible) }, { shapes: footer(ordered as string), show: '0' }] })
      for (const hidden of [false, true]) {
        const options = { limits: { maxOutputChars: 10 }, include: { hidden } }
        const r = asSuccess(await extract(deck(unordered as string), options))
        expect(r).toEqual(await extract(deck(ordered as string), options))
        expect([r.status, r.hidden.slides]).toEqual(['partial', 0])
      }
    }
  })
  it('in a table cell, every line break is kept: rows shows them all', async () => {
    const t = `x${'\n'.repeat(10 * M)}y`
    const r = asSuccess(
      await extract(buildPptx(places['table cell']?.(t) ?? { slides: [] }), { limits: { maxOutputChars: M } }),
    )
    const table = r.blocks.at(-1) as TableBlock
    expect([r.status, table.text, table.rows[1]?.[1] === t]).toEqual(['ok', 'a | b\nc | x y', true])
  })
})

describe('spec §9: a deck that names thousands of missing parts gives a small result', () => {
  it('6,000 SmartArt frames whose data parts, named by 1,100 characters each, are missing, under EDGE_LIMITS', async () => {
    // Each name was shown whole up to 1,024 characters in its own warning and remembered by a key of as many, both
    // two-byte strings: 6,000 warnings (14 MiB kept, 6.8 MB of JSON) for a deck of 94 KB; 42 MiB held while reading.
    const frames = 6000
    const spec: PptxSpec = {
      slides: [
        {
          shapes: Array.from({ length: frames }, (_, k) => shape.smartArt({ dm: `rIdD${k}` })).join(''),
          rels: Array.from({ length: frames }, (_, k) => ({
            id: `rIdD${k}`,
            type: REL.diagramData,
            target: `../diagrams/${'x'.repeat(1100)}${k}.xml`,
          })),
        },
      ],
    }
    const bytes = buildPptx(spec)
    let held = 0
    let checks = 0
    const base = retainedBytes()
    const signal = {
      reason: undefined,
      addEventListener() {},
      removeEventListener() {},
      get aborted() {
        if (++checks % 512 === 0) held = Math.max(held, retainedBytes() - base)
        return false
      },
    }
    const r = asSuccess(await extract(bytes, { limits: EDGE_LIMITS, signal: signal as unknown as AbortSignal }))
    const kept = retainedBytes() - base
    expect(spec.slides.length).toBe(1) // the deck spec stays reachable to the end
    expect(checks).toBeGreaterThan(512 * 4)
    expect(r.status).toBe('partial')
    expect(r.warnings).toHaveLength(1001)
    expect(r.warnings[0]?.part).toBe(`ppt/diagrams/${'x'.repeat(1011)}…`)
    expect(r.warnings[1000]).toEqual({
      code: 'PART_SKIPPED',
      message: 'More parts could not be read and were skipped; only the first 1000 are named',
    })
    expect(JSON.stringify(r).length).toBeLessThan(1.2e6)
    expect(kept).toBeLessThan(6 * MiB)
    expect(held).toBeLessThan(30 * MiB)
  })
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

describe('A11: a timeout fires during a long extraction: it rejects with the TimeoutError', () => {
  const body = (i: number) => shape.body(Array.from({ length: 500 }, (_, k) => `slide ${i} paragraph ${k}`))
  const slides = Array.from({ length: 300 }, (_, i) => ({ shapes: body(i) }))
  const inflateRaw = (c: Uint8Array, size: number) => inflateSync(c, { out: new Uint8Array(size) })
  const timesOut = (deck: Uint8Array, options: ExtractOptions = {}) =>
    expect(extract(deck, { ...options, signal: AbortSignal.timeout(10) })).rejects.toMatchObject({
      name: 'TimeoutError',
    })

  it('deflated deck, read with DecompressionStream', async () => {
    await timesOut(buildPptx({ slides }))
  })
  // In the two decks below nothing in the reading itself waits for a macrotask: the stored data is a view of the
  // input, and inflateRaw (here fflate's inflateSync) is synchronous. Only the scheduler's yield lets the timer fire.
  it('stored deck (level 0)', async () => {
    await timesOut(buildPptx({ slides, level: 0 }))
  })
  it('deflated deck, read with a synchronous options.inflateRaw', async () => {
    await timesOut(buildPptx({ slides }), { inflateRaw })
  })
  it('with inflateRaw, inside one large part: the part is parsed slice by slice, not in one go', async () => {
    const big = buildPptx({
      slides: [{ shapes: shape.textBox(Array.from({ length: 150_000 }, (_, i) => `paragraph ${i}`)) }],
    })
    let start = performance.now()
    expect((await extract(big, { inflateRaw })).status).toBe('ok')
    const whole = performance.now() - start
    start = performance.now()
    await timesOut(big, { inflateRaw }) // the timer fires at the first yield after 10 ms
    const stopped = performance.now() - start
    // Yields come about every 50 ms of work; without them inside the part, the timer could only fire after it.
    expect(stopped).toBeLessThan(whole / 3)
  })
  it('with a slow inflateRaw, the abort is noticed right after the call during which it fired', async () => {
    const slow = vi.fn((c: Uint8Array, size: number) => {
      const until = performance.now() + 60 // longer than the scheduler's time slice
      while (performance.now() < until);
      return inflateRaw(c, size)
    })
    await timesOut(buildPptx({ slides: slides.slice(0, 20) }), { inflateRaw: slow })
    expect(slow.mock.calls.length).toBeLessThanOrEqual(1)
  })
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
