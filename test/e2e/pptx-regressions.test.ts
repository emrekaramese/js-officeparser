// Ek A (spec §11): one regression test per core and PPTX item of the officeparser audit, through the public entry
// points. The items covered elsewhere: A2 (test/unit/zip/inflate.test.ts), A4 and A6 (test/fuzz, globals.test.ts),
// A5 and A8 (test/unit/core/run.test.ts), A9 (test/unit/api/options.test.ts), the alt-producer half of A7
// (test/formats/pptx/slides.test.ts, notes-footers.test.ts), P3's notes and SmartArt halves
// (test/formats/pptx/notes-footers.test.ts, smartart.test.ts), P4 (notes-footers.test.ts), P6
// (test/formats/pptx/slides.test.ts), O2 (test/policy, size-limit) and O3 (no-network.test.ts).
import { inflateSync } from 'fflate'
import type { ExtractOptions, TableBlock } from '../../src/index.ts'
import { EDGE_LIMITS, extract, extractText } from '../../src/index.ts'
import { extract as extractPptx, extractText as extractPptxText } from '../../src/pptx.ts'
import { normalizeText } from '../../src/text/normalize.ts'
import { pptFile } from '../helpers/cfb.ts'
import { asSuccess, enc, minimalDocx, minimalXlsx, tt, utf16le } from '../helpers/common.ts'
import { heldWhileReading, MiB, retainedBytes } from '../helpers/heap.ts'
import { buildPptx, CORE, type PptxSpec, PRES_EMPTY, REL, shape, slideXml, smartArtDeck } from '../helpers/pptx.ts'

const read = async (spec: PptxSpec) => asSuccess(await extract(buildPptx(spec)))

it('js-officeparser/pptx offers extract and extractText only (spec §6)', async () => {
  expect(Object.keys(await import('../../src/pptx.ts')).sort()).toEqual(['extract', 'extractText'])
})

describe('A1: the format comes from the content alone', () => {
  it('a DOCX and an XLSX are read', async () => {
    expect(await extract(minimalDocx())).toMatchObject({ status: 'ok', format: 'docx', text: 'Hello' })
    expect(await extract(minimalXlsx())).toMatchObject({ status: 'empty', format: 'xlsx' })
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
  /** A deck of one slide with one text box whose only paragraph is `p`, written as given. */
  const deckWith = (p: string): PptxSpec => ({
    slides: [{ shapes: '' }],
    extra: { 'ppt/slides/slide1.xml': slideXml(shape.textBox(['']).replace(/<a:p>.*<\/a:p>/, () => p)) },
  })

  it('one run of 100M characters, under the default limits (maxOutputChars 20M)', { timeout: 60_000 }, async () => {
    // Joined whole, the run alone held about 100 MiB, and normalizing it made two more copies.
    const { held, checks, r } = await heldWhileReading(
      buildPptx(deckWith(`<a:p><a:r><a:t>${'a'.repeat(1e8)}</a:t></a:r></a:p>`)),
    )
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
      buildPptx(deckWith(`<a:p><a:r><a:t>x</a:t></a:r>${'<a:br/>'.repeat(2e6)}<a:r><a:t>y</a:t></a:r></a:p>`)),
    )
    expect(breaks.held).toBeLessThan(16 * MiB)
    expect(breaks.r.text === `x${'\n'.repeat(2e6)}y`).toBe(true)
    const runs = await heldWhileReading(buildPptx(deckWith(`<a:p>${'<a:r><a:t>xy</a:t></a:r>'.repeat(1e6)}</a:p>`)))
    expect(runs.held).toBeLessThan(16 * MiB)
    expect(runs.r.text === 'xy'.repeat(1e6)).toBe(true)
  })
  /** A paragraph that is one Office Math equation of `inner`. */
  const equation = (inner: string) => deckWith(`<a:p><m:oMath xmlns:m="${NS_M}">${inner}</m:oMath></a:p>`)
  it('an equation of 250k m:t leaves, side by side or as the items of one m:d, with maxOutputChars 1M', async () => {
    // Built whole before the paragraph got it, the equation's 5M characters held about 25 MiB.
    const leaf = `<m:r><m:t>${'q'.repeat(20)}</m:t></m:r>`
    for (const inner of [leaf.repeat(25e4), `<m:d>${`<m:e>${leaf}</m:e>`.repeat(25e4)}</m:d>`]) {
      const { held, r } = await heldWhileReading(buildPptx(equation(inner)), { limits: { maxOutputChars: 1e6 } })
      expect(held).toBeLessThan(8 * MiB)
      expect(r.warnings).toMatchObject([{ code: 'OUTPUT_TRUNCATED', limit: 'maxOutputChars' }])
    }
  })
  it('an equation nested 20 deep, with 1M characters at each depth and maxOutputChars 1M', async () => {
    // No single part of it is longer than the limit, but each depth held its own: 20 MiB.
    const depth = `<m:d><m:e><m:r><m:t>${'q'.repeat(1e6)}</m:t></m:r>`
    const { held, r } = await heldWhileReading(buildPptx(equation(depth.repeat(20) + '</m:e></m:d>'.repeat(20))), {
      limits: { maxOutputChars: 1e6 },
    })
    expect(held).toBeLessThan(8 * MiB)
    expect(r.warnings).toMatchObject([{ code: 'OUTPUT_TRUNCATED', limit: 'maxOutputChars' }])
  })
  it('an equation of 500k one-character m:t leaves, under EDGE_LIMITS', async () => {
    // Built with `+=`, each leaf cost a 32-byte string node: about 16 MiB here.
    const { held, r } = await heldWhileReading(buildPptx(equation('<m:r><m:t>q</m:t></m:r>'.repeat(5e5))), {
      limits: EDGE_LIMITS,
    })
    expect(held).toBeLessThan(8 * MiB)
    expect(r.text === 'q'.repeat(5e5)).toBe(true)
  })
  it('an m:d of 1,500 items of 60k line breaks each, under the default limits', async () => {
    // Held raw between an m:d's separator markers and counted for nothing (5ce1a5c, reverted), its line breaks held
    // about 60 MiB, for a deck of 116 KB whose output is ''. Only `held` (after full collections) is asserted: the
    // afterGC peak also counts old-generation garbage that a minor collection leaves, which depends on the platform
    // (about 2 MiB on macOS, 20 MiB on Linux with Node 24).
    const item = `<m:e><m:r><m:t>${'\n'.repeat(6e4)}</m:t></m:r></m:e>`
    const { held, r } = await heldWhileReading(
      buildPptx(equation(`<m:d><m:e><m:r><m:t>q</m:t></m:r></m:e>${item.repeat(1500)}</m:d>`)),
    )
    expect(held).toBeLessThan(8 * MiB)
    expect([r.text, r.warnings]).toMatchObject(['', [{ code: 'OUTPUT_TRUNCATED', limit: 'maxOutputChars' }]])
  })
  it('a slide with 200 hidden footers of 100k characters, with maxOutputChars 1M', async () => {
    // Every footer of hidden content was held until the slide was read: about 19 MiB.
    const footers = Array.from({ length: 200 }, (_, i) =>
      shape.ph('ftr', `${String.fromCharCode(97 + (i % 26)).repeat(1e5)}${i}`, { hidden: '1' }),
    )
    const { held, r } = await heldWhileReading(
      buildPptx({ slides: [{ shapes: shape.textBox(['x']) + footers.join('') }] }),
      { limits: { maxOutputChars: 1e6 } },
    )
    expect(held).toBeLessThan(8 * MiB)
    expect([r.text, r.hidden.shapes]).toEqual(['x', 200])
  })
  it('a slide with 50k distinct short footers of hidden shapes, under the default limits', async () => {
    // Each text waiting for the end got the array Array#filter builds, with room for 17 owners (about 224 bytes with
    // its owner, against 96), while the slide's own copy was still held: 15.1 MiB held as the next slide was read.
    const footers = Array.from({ length: 5e4 }, (_, i) => shape.ph('ftr', `f${i}`, { hidden: '1' }))
    const { held, r } = await heldWhileReading(
      buildPptx({
        slides: [{ shapes: shape.textBox(['x']) + footers.join('') }, { shapes: shape.textBox(['y'.repeat(1e6)]) }],
      }),
    )
    expect(held).toBeLessThan(12 * MiB)
    expect([r.blocks.length, r.hidden.shapes]).toEqual([2, 5e4])
  })
  it.each(Object.entries(places))('a text of 20M characters in a %s, with maxOutputChars 1M', async (_, deck) => {
    // Joined whole, the text alone held 20 MiB.
    const { held, checks, r } = await heldWhileReading(buildPptx(deck('a'.repeat(2e7))), {
      include,
      limits: { maxOutputChars: 1e6 },
    })
    expect(checks).toBeGreaterThan(64 * 10)
    expect(held).toBeLessThan(8 * MiB)
    expect(r.warnings).toMatchObject([{ code: 'OUTPUT_TRUNCATED', limit: 'maxOutputChars' }])
  })
  it('a metadata title of 16M characters, which no output limit counts, keeps its first 65,536', async () => {
    // Kept whole, the title held 16 MiB while its part was read, and as much in the result.
    const { held, kept, checks, r } = await heldWhileReading(
      buildPptx({
        slides: [{ shapes: '' }],
        core: CORE('a'.repeat(16 * MiB), 'b'),
      }),
    )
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
  it('in a table cell, every line break is kept: rows shows them all', async () => {
    const t = `x${'\n'.repeat(10 * M)}y`
    // What the output needs: its text (22 characters: 'Önce', 'giriş' and 'a\tb\nc\tx y' with their separators) and
    // the 10 * M - 1 line breaks the cell holds beyond its line (decision 13).
    const limits = { maxOutputChars: 22 + 10 * M - 1 }
    const r = asSuccess(await extract(buildPptx(places['table cell']?.(t) ?? { slides: [] }), { limits }))
    const table = r.blocks.at(-1) as TableBlock
    expect([r.status, table.text, table.rows[1]?.[1] === t]).toEqual(['ok', 'a\tb\nc\tx y', true])
  })
})

describe('spec §9: a deck that names thousands of missing parts gives a small result', () => {
  it('6,000 SmartArt frames whose data parts, named by 1,100 characters each, are missing, under EDGE_LIMITS', async () => {
    // Each name was shown whole up to 1,024 characters in its own warning and remembered by a key of as many, both
    // two-byte strings: 6,000 warnings (14 MiB kept, 6.8 MB of JSON) for a deck of 94 KB; 42 MiB held while reading.
    const deckOf = (frames: number): PptxSpec => ({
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
    })
    const spec = deckOf(6000)
    const bytes = buildPptx(spec)
    const small = buildPptx(deckOf(2))
    /** Reads a deck of two frames: what V8 keeps of the last extraction is then this small deck's. */
    const settle = async (): Promise<void> => {
      expect(asSuccess(await extract(small, { limits: EDGE_LIMITS })).status).toBe('partial')
    }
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
    /** Reads the deck and checks the result; gives what is retained while the result is. */
    const read = async (): Promise<number> => {
      const r = asSuccess(await extract(bytes, { limits: EDGE_LIMITS, signal: signal as unknown as AbortSignal }))
      expect(checks).toBeGreaterThan(512 * 4)
      expect(r.status).toBe('partial')
      expect(r.warnings).toHaveLength(1001)
      expect(r.warnings[0]?.part).toBe(`ppt/diagrams/${'x'.repeat(1011)}…`)
      expect(r.warnings[1000]).toEqual({
        code: 'PART_SKIPPED',
        message: 'More parts could not be read and were skipped; only the first 1,000 are named',
      })
      expect(JSON.stringify(r).length).toBeLessThan(1.2e6)
      await settle()
      return retainedBytes()
    }
    // What the result keeps is what letting it go frees: `read` returns, and its frame, which holds the result, is
    // garbage. V8 may keep something of the last extraction outside the result: optimized code may hold a function
    // it called (a package's `has`, say), and through it the package with the deck's rels text, until that code is
    // dropped, which can happen between two measures (Node 22.12 in CI: 14 to 15 MiB, now and then). Both measures
    // are therefore taken right after reading a deck of two frames, so that what V8 may keep is that deck's.
    const withResult = await read()
    await settle()
    const kept = withResult - retainedBytes()
    expect(spec.slides.length).toBe(1) // the deck spec stays reachable to the end
    expect(bytes.length).toBeGreaterThan(0) // and so does the file
    expect(kept).toBeLessThan(6 * MiB)
    expect(held).toBeLessThan(30 * MiB)
  })
  it('100k slide ids that lead nowhere are not held while the deck is read; one warning names the first', async () => {
    // Held one each until the slides were read (about 170 B for an id of 100 characters), they took some 17 MiB here,
    // from a file of 0.54 MiB; a 16 MiB list can name some 160k of them. Now the list is parsed again once the
    // relationships are known, and only the ids that act are held: the first that leads nowhere, and slide 100,001.
    const id = (i: number) => `rIdX${i}`.padEnd(100, 'x')
    const ids = Array.from({ length: 100_000 }, (_, i) => `<p:sldId id="${256 + i}" r:id="${id(i)}"/>`)
    const presentation = PRES_EMPTY.replace(
      '<p:sldIdLst/>',
      `<p:sldIdLst>${ids.join('')}<p:sldId id="1" r:id="rId1"/></p:sldIdLst>`,
    )
    const deck = buildPptx({ slides: [{ shapes: shape.title('A') }], extra: { 'ppt/presentation.xml': presentation } })
    const { held, kept, checks, r } = await heldWhileReading(deck, { limits: EDGE_LIMITS })
    expect(checks).toBeGreaterThan(64 * 4) // measured while the list was parsed, not only after
    expect(Math.max(held, kept)).toBeLessThan(8 * MiB)
    expect([r.status, r.text, r.blocks[0]?.source, r.warnings]).toEqual([
      'partial',
      'A',
      { format: 'pptx', slide: 100_001, hidden: false, part: 'slide' },
      [
        {
          code: 'PART_SKIPPED',
          part: 'ppt/_rels/presentation.xml.rels',
          message: `The part could not be read and was skipped: Relationship ${id(0).slice(0, 40)}… not found or not a slide`,
        },
      ],
    ])
  })
  describe('50k slide relationships in the presentation rels part, under EDGE_LIMITS', () => {
    // Held as one object and one Map entry each (about 300 B) for the whole reading, they took some 15 MiB from a file
    // of 0.25 MiB, and 41 MiB with each listed once. Now only the Id, the kind and the target as written are held, in
    // one string and an index (see Rels), and the slide list holds two numbers per slide relationship it acts on.
    const N = 50_000
    const rels = Array.from(
      { length: N },
      (_, k) => `<Relationship Id="rId${k + 1}" Type="${REL.slide}" Target="slides/slide${k + 1}.xml"/>`,
    )
    const deck = (listed: number) => {
      const ids = Array.from({ length: listed }, (_, k) => `<p:sldId id="${256 + k}" r:id="rId${k + 1}"/>`)
      return buildPptx({
        slides: [{ shapes: shape.title('A') }],
        extra: {
          'ppt/presentation.xml': PRES_EMPTY.replace('<p:sldIdLst/>', `<p:sldIdLst>${ids.join('')}</p:sldIdLst>`),
          'ppt/_rels/presentation.xml.rels': `<Relationships xmlns="http://schemas.openxmlformats.org/package/2006/relationships">${rels.join('')}</Relationships>`,
        },
      })
    }
    /**
     * An extraction that is not measured, so that what the measure sees does not depend on which test runs first: run
     * alone, a test would also count the code compiled while it reads (some 0.5 MiB).
     */
    const warmUp = () => extract(deck(1), { limits: EDGE_LIMITS })

    it('a slide list naming only the first: the deck reads as one slide', async () => {
      await warmUp()
      const { held, kept, checks, r } = await heldWhileReading(deck(1), { limits: EDGE_LIMITS })
      expect(checks).toBeGreaterThan(64 * 4) // measured while the relationships were parsed
      expect(Math.max(held, kept)).toBeLessThan(8 * MiB)
      expect([r.status, r.text, r.warnings]).toEqual(['ok', 'A', []])
    })
    it('each listed once, their slide parts missing: the first 1,000 are named', async () => {
      // Each missing slide part was also held as read (a key of the loop's `seen`): the reading held some 6.9 MiB
      // (7.2M bytes), though each part gives one warning at most. Now a part the archive lacks is not held (see claim),
      // and what is held is about what reading the relationships holds (the test above).
      await warmUp()
      const { held, kept, r } = await heldWhileReading(deck(N), { limits: EDGE_LIMITS })
      expect(Math.max(held, kept)).toBeLessThan(4 * MiB)
      expect([r.status, r.text, r.warnings.length, r.stats.slides]).toEqual(['partial', 'A', 1001, 1])
      expect(r.warnings[0]).toEqual({
        code: 'PART_SKIPPED',
        part: 'ppt/slides/slide2.xml',
        message: 'The part could not be read and was skipped: Part not found',
      })
      expect(r.warnings[999]?.part).toBe('ppt/slides/slide1001.xml')
      expect(r.warnings[1000]).toEqual({
        code: 'PART_SKIPPED',
        message: 'More parts could not be read and were skipped; only the first 1,000 are named',
      })
    }, 120_000) // some 100k checks of the signal, each 64th with a full garbage collection
    it('once the deck is read, nothing of its relationships part is retained', async () => {
      // 20k Ids of 400 characters: some 8 MiB of text were still retained after the extraction, as the subject of the
      // last regular expression run on a target, which was a slice of that text (see Rels.targetAt).
      const bytes = (() => {
        // In a function of its own, so that its strings are garbage before the measure starts.
        const pad = 'x'.repeat(400)
        const others = Array.from(
          { length: 20_000 },
          (_, k) => `<Relationship Id="${pad}${k}" Type="${REL.slideLayout}" Target="slideLayouts/slideLayout1.xml"/>`,
        )
        return buildPptx({
          slides: [{ shapes: shape.title('A') }],
          extra: {
            'ppt/_rels/presentation.xml.rels': `<Relationships xmlns="http://schemas.openxmlformats.org/package/2006/relationships"><Relationship Id="rId1" Type="${REL.slide}" Target="slides/slide1.xml"/>${others.join('')}</Relationships>`,
          },
        })
      })()
      const base = retainedBytes()
      const r = asSuccess(await extract(bytes, { limits: EDGE_LIMITS }))
      expect(retainedBytes() - base).toBeLessThan(4 * MiB)
      expect([r.status, r.text]).toEqual(['ok', 'A'])
    })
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
    expect(transitional.text).toBe(tt('T\n\nb\n\nn\n\nd1\n\nd2\n\nx | y\n\nnote\n\ns2\n\nF'))
    expect(transitional.warnings).toMatchObject([{ code: 'UNSUPPORTED_CONTENT', kind: 'chart' }])
    expect(transitional.metadata).toMatchObject({ title: 'Deck', application: 'Microsoft Office PowerPoint' })
    expect(await read({ ...deck(), strict: true })).toEqual(transitional)
  })
  it('Strict OOXML under other prefixes gives the same result too', async () => {
    const transitional = await read(deck())
    const other = await read({ ...deck(), strict: true, prefixes: { p: 'pml', a: 'dml', r: 'rel' } })
    expect(other).toEqual(transitional)
  })
  it('an a14:m equation is read also when the slide names a14 in mc:Ignorable (XP-25)', async () => {
    // An equation in a paragraph, and one alone in an mc:Choice whose mc:Fallback is a picture's text: both are read,
    // whether or not a14 is in mc:Ignorable.
    const A14 = 'http://schemas.microsoft.com/office/drawing/2010/main'
    const eq = '<a14:m><m:oMathPara><m:oMath><m:r><m:t>πr</m:t></m:r></m:oMath></m:oMathPara></a14:m>'
    const inline = shape.textBox(['Alan:']).replace('<a:endParaRPr', `${eq}<a:endParaRPr`)
    const alone = shape.textBox(['x'], { y: 3_000_000 }).replace(/<a:r>.*?<\/a:r>/, eq)
    const fallback = shape.textBox(['[resim]'], { y: 3_000_000 })
    const alt = `<mc:AlternateContent><mc:Choice Requires="a14">${alone}</mc:Choice><mc:Fallback>${fallback}</mc:Fallback></mc:AlternateContent>`
    const slide = (ignorable: string) => {
      const decls = `xmlns:mc="http://schemas.openxmlformats.org/markup-compatibility/2006" xmlns:a14="${A14}"`
      const root = `<p:sld ${decls} xmlns:m="http://schemas.openxmlformats.org/officeDocument/2006/math"${ignorable} `
      return {
        slides: [{ shapes: '' }],
        extra: { 'ppt/slides/slide1.xml': slideXml(inline + alt).replace('<p:sld ', root) },
      }
    }
    expect([(await read(slide(' mc:Ignorable="a14"'))).text, (await read(slide(''))).text]).toEqual([
      'Alan:πr\n\nπr',
      'Alan:πr\n\nπr',
    ])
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
  it('with inflateRaw, inside one large part: the part is parsed slice by slice, not in one go', {
    timeout: 120_000,
  }, async () => {
    // D13: the part grows until reading it whole takes 450 ms here (at most four doublings), so that the 10 ms timer
    // and the 50 ms slice are small beside it on any machine. From 1,200,000 paragraphs on, the deck goes over
    // DEFAULT_LIMITS.maxBlocks and its slide part over maxEntryBytes: a cut read would end early, so both are lifted.
    const limits = { maxBlocks: Infinity, maxOutputChars: Infinity, maxEntryBytes: Infinity, maxTotalBytes: Infinity }
    const deck = (n: number) =>
      buildPptx({ slides: [{ shapes: shape.textBox(Array.from({ length: n }, (_, i) => `paragraph ${i}`)) }] })
    const timed = async (bytes: Uint8Array): Promise<number> => {
      const start = performance.now()
      expect((await extract(bytes, { inflateRaw, limits })).status).toBe('ok')
      return performance.now() - start
    }
    let paragraphs = 150_000
    let big = deck(paragraphs)
    let whole = await timed(big)
    for (let k = 0; k < 4 && whole < 450; k++) {
      paragraphs *= 2
      big = deck(paragraphs)
      whole = await timed(big)
    }
    const start = performance.now()
    await timesOut(big, { inflateRaw, limits }) // the timer fires at the first yield after 10 ms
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
