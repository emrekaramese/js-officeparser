import { opcReader } from '../../../src/core/run.ts'
import { readPptx } from '../../../src/formats/pptx/read.ts'
import { asSuccess } from '../../helpers/common.ts'
import { buildPptx, type PptxSpec, REL, shape } from '../../helpers/pptx.ts'
import { extractWith, readDeck } from '../../helpers/read.ts'

const read = readDeck // ExtractResult; narrowed with asSuccess before .hidden/.stats are read

const CHART = 'http://schemas.openxmlformats.org/drawingml/2006/chart'
const CHARTEX = 'http://schemas.microsoft.com/office/drawing/2014/chartex'
const OLE = 'http://schemas.openxmlformats.org/presentationml/2006/ole'

it('puts notes right after their slide and footers once at the end', async () => {
  const ftr = shape.ph('ftr', 'Şirkete özel')
  const r = await read({
    slides: [
      { shapes: shape.title('A') + ftr, notes: shape.ph('body', 'Konuşmacı notu') + shape.ph('sldNum', '1') },
      { shapes: shape.title('B') + ftr },
    ],
  })
  expect(r.blocks.map((b) => [b.text, b.source])).toEqual([
    ['A', { format: 'pptx', slide: 1, hidden: false, part: 'slide' }],
    ['Konuşmacı notu', { format: 'pptx', slide: 1, hidden: false, part: 'notes' }],
    ['B', { format: 'pptx', slide: 2, hidden: false, part: 'slide' }],
    ['Şirkete özel', { format: 'pptx', slide: 1, hidden: false, part: 'footer' }],
  ])
  expect(r.blocks[1]?.path).toEqual(['A'])
  const off = await read(
    { slides: [{ shapes: shape.title('A') + ftr, notes: shape.ph('body', 'n') }] },
    { include: { notes: false, headersFooters: false } },
  )
  expect(off.text).toBe('A')
})
it('warns once per part and kind for charts and OLE', async () => {
  const r = await read({
    slides: [{ shapes: shape.graphicFrame(CHART, '') + shape.graphicFrame(CHARTEX, '') + shape.graphicFrame(OLE, '') }],
  })
  expect(r.warnings).toEqual([
    {
      code: 'UNSUPPORTED_CONTENT',
      message: expect.any(String),
      part: 'ppt/slides/slide1.xml',
      kind: 'chart',
      count: 2,
    },
    { code: 'UNSUPPORTED_CONTENT', message: expect.any(String), part: 'ppt/slides/slide1.xml', kind: 'ole', count: 1 },
  ])
  expect(r.status).toBe('partial')
})
it('an image-only deck is partial with an image warning and a hidden-only deck empty, not errors', async () => {
  const images = await read({ slides: [{ shapes: shape.picture() }] })
  expect([images.status, images.warnings.map((w) => [w.code, w.kind, w.count])]).toEqual([
    'partial',
    [['UNSUPPORTED_CONTENT', 'image', 1]],
  ])
  const h = asSuccess(await read({ slides: [{ shapes: shape.title('gizli'), show: '0' }] }))
  expect([h.status, h.hidden.found, h.hidden.slides]).toEqual(['empty', true, 1])
})
it('corrupt notes are skipped with PART_SKIPPED', async () => {
  const r = await read({ slides: [{ shapes: shape.title('A'), notes: '<broken' }] })
  expect([r.status, r.text]).toEqual(['partial', 'A'])
  expect(r.warnings).toContainEqual(
    expect.objectContaining({ code: 'PART_SKIPPED', part: 'ppt/notesSlides/notesSlide1.xml' }),
  )
})
it('real Office chartex markup: one chart warning, no fallback text', async () => {
  const MC = 'xmlns:mc="http://schemas.openxmlformats.org/markup-compatibility/2006"'
  const chartex = `<mc:AlternateContent ${MC}><mc:Choice xmlns:cx1="http://schemas.microsoft.com/office/drawing/2015/9/8/chartex" Requires="cx1">${shape.graphicFrame(
    CHARTEX,
    '',
  )}</mc:Choice><mc:Fallback>${shape.textBox([
    "This chart isn't available in your version of PowerPoint",
  ])}</mc:Fallback></mc:AlternateContent>`
  const r = asSuccess(await read({ slides: [{ shapes: chartex }] }))
  expect([r.status, r.text, r.warnings.map((w) => w.kind)]).toEqual(['partial', '', ['chart']])
})
it('P4: media is never inflated; charts warn', async () => {
  const r = asSuccess(
    await read(
      {
        slides: [{ shapes: shape.title('T') + shape.graphicFrame(CHART, '') }],
        extra: { 'ppt/media/big.bin': new Uint8Array(50 << 20) },
      },
      { limits: { maxTotalBytes: 1 << 20 } },
    ),
  )
  expect([r.status, r.text, r.warnings.map((w) => w.kind)]).toEqual(['ok', 'T', ['chart']])
})
it('hidden slides and hidden frames emit no chart warnings when excluded', async () => {
  const chart = shape.graphicFrame(CHART, '')
  const r = asSuccess(
    await read({
      slides: [
        { shapes: shape.title('A') + shape.graphicFrame(CHART, '', { hidden: '1' }) },
        { shapes: chart, show: '0' },
      ],
    }),
  )
  expect(r.warnings).toEqual([])
})
it('a shared notes part is read once; notes of a skipped slide are still read', async () => {
  const shared = asSuccess(
    await read({
      slides: [
        { shapes: shape.title('A'), notes: shape.ph('body', 'ortak'), notesPart: 'ppt/notesSlides/notesSlide1.xml' },
        { shapes: shape.title('B'), notesPart: 'ppt/notesSlides/notesSlide1.xml' },
      ],
    }),
  )
  expect(shared.text).toBe('A\n\nortak\n\nB')
  const skipped = asSuccess(await read({ slides: [{ shapes: '<broken', notes: shape.ph('body', 'not') }] }))
  expect([skipped.status, skipped.text, skipped.blocks[0]?.path]).toEqual(['partial', 'not', []])
})
it('notes-only slides are units; footer-only slides are not; footers come from every non-excluded slide', async () => {
  const ftr = shape.ph('ftr', 'Şirket')
  const r = asSuccess(
    await read({
      slides: [
        { shapes: '', notes: shape.ph('body', 'n') },
        { shapes: ftr },
        { shapes: shape.ph('ftr', 'Gizli ftr'), show: '0' },
      ],
    }),
  )
  expect([r.text, r.stats.slides]).toEqual(['n\n\nŞirket', 1])
})
it('tables and charts inside groups are found', async () => {
  const r = asSuccess(
    await read({ slides: [{ shapes: shape.group(shape.table([['x']]) + shape.graphicFrame(CHART, '')) }] }),
  )
  expect([r.text, r.warnings.map((w) => w.kind)]).toEqual(['x', ['chart']])
})
it('notes are not read once the output budget has stopped', async () => {
  const r = asSuccess(
    await read(
      { slides: [{ shapes: shape.textBox(['a']) + shape.textBox(['b']), notes: '<broken' }] },
      { limits: { maxBlocks: 1 } },
    ),
  )
  expect([r.status, r.text, r.warnings.map((w) => w.code)]).toEqual(['partial', 'a', ['OUTPUT_TRUNCATED']])
})
it('a corrupt slide .rels skips only its relationships; the slide text stays', async () => {
  const r = asSuccess(
    await read({
      slides: [{ shapes: shape.title('A'), notes: shape.ph('body', 'n') }],
      extra: { 'ppt/slides/_rels/slide1.xml.rels': '<broken' },
    }),
  )
  expect([r.status, r.text]).toEqual(['partial', 'A'])
  expect(r.warnings).toContainEqual(
    expect.objectContaining({ code: 'PART_SKIPPED', part: 'ppt/slides/_rels/slide1.xml.rels' }),
  )
})
it('alt-producer notes match PowerPoint notes', async () => {
  const spec = {
    slides: [{ shapes: shape.title('T') + shape.body(['b'], { type: null }), notes: shape.ph('body', 'n') }],
  }
  const a = await read(spec)
  const b = await read({ ...spec, prefixes: { p: 'pml', a: 'dml', r: 'rel' }, absoluteTargets: true, omitApp: true })
  expect(a.blocks).toHaveLength(3)
  expect(b.blocks).toEqual(a.blocks)
})

// Beyond the brief's list: the rules above that its tests leave open.

it('notes take only the body placeholder, each a:p a paragraph', async () => {
  const notes =
    shape.body(['madde', { text: 'numaralı', bullet: 'autonum' }]) +
    shape.body(['tipsiz'], { type: null }) +
    shape.textBox(['kutu']) +
    shape.ph('ftr', 'not alt bilgisi') +
    shape.ph('hdr', 'üst bilgi') +
    shape.group(shape.body(['grupta']))
  const r = await read({ slides: [{ shapes: shape.title('T'), notes }] })
  expect(r.blocks.map((b) => [b.kind, b.text, b.source.part])).toEqual([
    ['heading', 'T', 'slide'],
    ['paragraph', 'madde', 'notes'],
    ['paragraph', 'numaralı', 'notes'],
    ['paragraph', 'grupta', 'notes'],
  ])
})
it('a notes part whose root is not p:notes is PART_SKIPPED', async () => {
  const r = await read({
    slides: [{ shapes: shape.title('A'), notesPart: 'ppt/notesSlides/notesSlide1.xml' }],
    extra: {
      'ppt/notesSlides/notesSlide1.xml':
        '<p:sld xmlns:p="http://schemas.openxmlformats.org/presentationml/2006/main"><p:cSld><p:spTree/></p:cSld></p:sld>',
    },
  })
  expect([r.status, r.text]).toEqual(['partial', 'A'])
  expect(r.warnings.map((w) => [w.code, w.part, w.message])).toEqual([
    [
      'PART_SKIPPED',
      'ppt/notesSlides/notesSlide1.xml',
      'The part could not be read and was skipped: Unexpected root element <p:sld>',
    ],
  ])
})
it('follows only the first internal notesSlide relationship', async () => {
  const external = { id: 'rIdX', type: REL.notesSlide, target: 'http://example.com/notes.xml', external: true }
  const internal = { id: 'rIdY', type: REL.notesSlide, target: '../notesSlides/notesSlide2.xml' }
  const r = await read({
    slides: [
      { shapes: shape.title('A'), rels: [external, internal] },
      { shapes: shape.title('B'), notes: shape.ph('body', 'n') },
    ],
  })
  expect([r.status, r.text, r.warnings]).toEqual(['ok', 'A\n\nn\n\nB', []])
  expect(r.blocks[1]?.source).toMatchObject({ slide: 1, part: 'notes' })
  const second = { id: 'rIdY', type: REL.notesSlide, target: '../notesSlides/missing.xml' }
  const two = await read({ slides: [{ shapes: shape.title('A'), notes: shape.ph('body', 'n'), rels: [second] }] })
  expect([two.status, two.text, two.warnings]).toEqual(['ok', 'A\n\nn', []])
})
it('notes of a hidden slide: probed when excluded, marked hidden when included', async () => {
  const spec: PptxSpec = {
    slides: [
      { shapes: shape.title('A') },
      { shapes: shape.ph('ftr', 'F'), notes: shape.ph('body', 'gizli not'), show: '0' },
    ],
  }
  const r = asSuccess(await read(spec))
  expect([r.text, r.stats.slides, r.hidden.slides, r.hidden.shapes]).toEqual(['A', 1, 1, 0])
  const all = asSuccess(await read(spec, { include: { hidden: true } }))
  expect(all.blocks.map((b) => [b.text, b.source])).toEqual([
    ['A', { format: 'pptx', slide: 1, hidden: false, part: 'slide' }],
    ['gizli not', { format: 'pptx', slide: 2, hidden: true, part: 'notes' }],
    ['F', { format: 'pptx', slide: 2, hidden: true, part: 'footer' }],
  ])
  expect([all.stats.slides, all.hidden.slides]).toEqual([2, 1])
  // A hidden slide whose notes are empty adds nothing and is not counted.
  const blank = asSuccess(
    await read({ slides: [{ shapes: shape.ph('dt', 'tarih'), notes: shape.ph('body', ' '), show: '0' }] }),
  )
  expect([blank.status, blank.hidden.found]).toEqual(['empty', false])
  // Once the slide's own probe found text the notes are not read: their corruption goes unseen.
  const found = asSuccess(await read({ slides: [{ shapes: shape.title('gizli'), notes: '<broken', show: '0' }] }))
  expect([found.status, found.hidden.slides, found.warnings]).toEqual(['empty', 1, []])
})
it('a hidden body placeholder in the notes is a hidden shape', async () => {
  const spec: PptxSpec = {
    slides: [{ shapes: shape.title('A'), notes: shape.body(['saklı'], { hidden: '1' }) + shape.ph('body', 'açık') }],
  }
  const r = asSuccess(await read(spec))
  expect([r.text, r.hidden.shapes]).toEqual(['A\n\naçık', 1])
  const all = asSuccess(await read(spec, { include: { hidden: true } }))
  expect([all.text, all.hidden.shapes]).toEqual(['A\n\nsaklı\n\naçık', 1])
})
it('charts and OLE objects in the notes are not reported; tables in the notes are not read', async () => {
  const r = await read({
    slides: [{ shapes: shape.title('A'), notes: shape.graphicFrame(CHART, '') + shape.table([['x']]) }],
  })
  expect([r.status, r.text, r.warnings]).toEqual(['ok', 'A', []])
})
it('a hidden chart frame warns when hidden content is included', async () => {
  const r = asSuccess(
    await read(
      {
        slides: [
          { shapes: shape.graphicFrame(OLE, '', { hidden: '1' }) },
          { shapes: shape.graphicFrame(CHART, ''), show: '0' },
        ],
      },
      { include: { hidden: true } },
    ),
  )
  expect(r.warnings.map((w) => [w.kind, w.part])).toEqual([
    ['ole', 'ppt/slides/slide1.xml'],
    ['chart', 'ppt/slides/slide2.xml'],
  ])
  expect(r.hidden.found).toBe(false)
})
it('footers of a skipped slide are dropped; footers keep their first slide and are compared normalized', async () => {
  const r = await read({
    slides: [
      { shapes: `${shape.ph('ftr', 'kayıp')}<broken` },
      { shapes: shape.title('B') + shape.ph('ftr', ' Ortak  metin ') },
      { shapes: shape.ph('ftr', 'Ortak metin') + shape.ph('ftr', 'ikinci') },
    ],
  })
  expect([
    r.status,
    r.blocks.map((b) => [b.text, b.source.part, 'slide' in b.source ? b.source.slide : 0, b.path]),
  ]).toEqual([
    'partial',
    [
      ['B', 'slide', 2, []],
      ['Ortak metin', 'footer', 2, []],
      ['ikinci', 'footer', 3, []],
    ],
  ])
})
it.each([
  ['maxBlocks', { maxBlocks: 3 }],
  ['maxOutputChars', { maxOutputChars: 10 }], // 'f1\n\nf2\n\nf3' fits exactly
] as const)('footers past the output limits (%s) truncate the output', async (limit, limits) => {
  // Footer-only slides, each its own footer: the deck's footers are more than the output can hold.
  const slides = [1, 2, 3, 4, 5, 6].map((n) => ({ shapes: shape.ph('ftr', `f${n}`) }))
  const r = asSuccess(await read({ slides }, { limits }))
  expect([r.status, r.blocks.map((b) => b.text), r.stats.slides]).toEqual(['partial', ['f1', 'f2', 'f3'], 0])
  expect(r.warnings).toEqual([expect.objectContaining({ code: 'OUTPUT_TRUNCATED', limit })])
})
it('notes probed for an excluded hidden slide are left to a later slide that shares them', async () => {
  const notesPart = 'ppt/notesSlides/notesSlide1.xml'
  const spec: PptxSpec = {
    slides: [
      { shapes: '', notes: shape.ph('body', 'ortak'), notesPart, show: '0' },
      { shapes: shape.title('B'), notesPart },
    ],
  }
  const r = asSuccess(await read(spec))
  // The hidden slide is counted by its notes (its probe found text); the visible slide still reads them.
  expect([r.status, r.text, r.stats.slides, r.hidden.slides]).toEqual(['ok', 'B\n\nortak', 1, 1])
  expect(r.blocks[1]?.source).toEqual({ format: 'pptx', slide: 2, hidden: false, part: 'notes' })
  // Included, the hidden slide reads them for real and claims them: the visible slide does not read them again.
  const all = asSuccess(await read(spec, { include: { hidden: true } }))
  expect([all.status, all.text, all.stats.slides, all.hidden.slides]).toEqual(['ok', 'ortak\n\nB', 2, 1])
})
it('text-free excluded hidden slides that share notes count once, as when included', async () => {
  const notesPart = 'ppt/notesSlides/notesSlide1.xml'
  const spec: PptxSpec = {
    slides: [
      { shapes: '', notes: shape.ph('body', 'ortak'), notesPart, show: '0' },
      { shapes: '', notesPart, show: '0' },
    ],
  }
  // The first probe finds the notes' text; the second does not probe the same part again.
  const off = asSuccess(await read(spec))
  expect([off.status, off.text, off.hidden.slides]).toEqual(['empty', '', 1])
  // Included, the first slide reads them and claims them; the second has nothing (spec §8.6: same count).
  const on = asSuccess(await read(spec, { include: { hidden: true } }))
  expect([on.status, on.text, on.hidden.slides]).toEqual(['ok', 'ortak', 1])
})
it('a notes part shared by excluded hidden slides is parsed once', async () => {
  const notesPart = 'ppt/notesSlides/notesSlide1.xml'
  const spec: PptxSpec = {
    slides: [
      { shapes: '', notes: shape.ph('body', 'ortak'), notesPart, show: '0' },
      { shapes: '', notesPart, show: '0' },
      { shapes: '', notesPart, show: '0' },
    ],
  }
  const parsed: string[] = []
  const r = asSuccess(
    await extractWith(
      {
        pptx: opcReader((pkg, mainPart, out) => {
          const parse = pkg.parse.bind(pkg)
          vi.spyOn(pkg, 'parse').mockImplementation((part, handler) => {
            parsed.push(part)
            return parse(part, handler)
          })
          return readPptx(pkg, mainPart, out)
        }),
      },
      buildPptx(spec),
    ),
  )
  expect(parsed).toEqual([
    'ppt/presentation.xml',
    'ppt/slides/slide1.xml',
    notesPart,
    'ppt/slides/slide2.xml',
    'ppt/slides/slide3.xml',
  ])
  expect([r.status, r.hidden.slides]).toEqual(['empty', 1])
})
it('include.notes false opens neither the notes part nor the slide rels', async () => {
  const off = { include: { notes: false } }
  const notes = await read({ slides: [{ shapes: shape.title('A'), notes: '<broken' }] }, off)
  expect([notes.status, notes.text, notes.warnings]).toEqual(['ok', 'A', []])
  // The slide flow needs no other relationship of the slide, so its rels part is never opened.
  const rels = await read(
    {
      slides: [{ shapes: shape.title('A'), notes: shape.ph('body', 'n') }],
      extra: { 'ppt/slides/_rels/slide1.xml.rels': '<broken' },
    },
    off,
  )
  expect([rels.status, rels.text, rels.warnings]).toEqual(['ok', 'A', []])
})

describe('hidden footers are counted alike in both include.hidden modes (spec §8.6)', () => {
  const HIDE = { hidden: '1' } as const
  /** Reads `spec` without and with hidden content, and checks that the hidden summary is the same. */
  const both = async (spec: PptxSpec) => {
    const off = asSuccess(await read(spec))
    const on = asSuccess(await read(spec, { include: { hidden: true } }))
    expect(on.hidden).toEqual({ ...off.hidden, included: true })
    return { off, on }
  }

  it('a hidden slide whose only text is its footer counts as a hidden slide', async () => {
    const spec: PptxSpec = {
      slides: [{ shapes: shape.title('A') }, { shapes: shape.ph('ftr', 'Gizli altbilgi'), show: '0' }],
    }
    const { off, on } = await both(spec)
    expect([off.text, off.hidden]).toMatchObject(['A', { found: true, slides: 1, shapes: 0 }])
    expect(on.text).toBe('A\n\nGizli altbilgi')
    // Without footers, it holds nothing to add.
    const none = asSuccess(await read(spec, { include: { headersFooters: false } }))
    expect([none.text, none.hidden.found]).toEqual(['A', false])
  })
  it('a hidden footer shape, or a hidden group of them, on a visible slide counts as a hidden shape', async () => {
    const { off, on } = await both({
      slides: [
        {
          shapes:
            shape.title('A') +
            shape.ph('ftr', 'G1', HIDE) +
            shape.group(shape.ph('ftr', 'G2') + shape.ph('ftr', 'G3'), HIDE) +
            // Counted once: for its text box already.
            shape.group(shape.textBox(['g']) + shape.ph('ftr', 'G4'), HIDE),
        },
      ],
    })
    expect([off.text, off.hidden]).toMatchObject(['A', { found: true, slides: 0, shapes: 3 }])
    expect(on.text).toBe('A\n\ng\n\nG1\n\nG2\n\nG3\n\nG4')
  })
  it('a hidden slide counted for its other text counts once', async () => {
    const { off } = await both({
      slides: [{ shapes: shape.title('A') }, { shapes: shape.title('B') + shape.ph('ftr', 'F'), show: '0' }],
    })
    expect(off.hidden).toMatchObject({ found: true, slides: 1, shapes: 0 })
  })
  it('a hidden footer that a visible footer shows too adds nothing and is not counted', async () => {
    const { off, on } = await both({
      slides: [
        { shapes: shape.ph('ftr', 'Ortak'), show: '0' },
        { shapes: shape.title('A') + shape.ph('ftr', ' Ortak ', HIDE) },
        { shapes: shape.ph('ftr', 'Ortak') },
      ],
    })
    expect([off.text, on.text, off.hidden.found]).toEqual(['A\n\nOrtak', 'A\n\nOrtak', false])
  })
  it('past maxBlocks entries waiting for the end, a hidden footer counts at once, in both modes alike', async () => {
    const hidden = ['a', 'b', 'c'].map((t) => ({ shapes: shape.ph('ftr', t), show: '0' as const }))
    const spec: PptxSpec = { slides: [...hidden, { shapes: shape.ph('ftr', 'a') }] }
    const limits = { maxBlocks: 2 }
    const off = asSuccess(await read(spec, { limits }))
    const on = asSuccess(await read(spec, { limits, include: { hidden: true } }))
    // Slide 1 waits ('a', its owner: 2 entries) and a visible 'a' takes it back; slides 2 and 3 count at once.
    expect([off.text, off.hidden.complete, off.hidden.slides]).toEqual(['a', true, 2])
    expect([on.status, on.hidden.complete, on.hidden.slides]).toEqual(['partial', false, 2])
  })
  it('a footer counted at once takes up no room among those waiting for the end', async () => {
    const H = (t: string) => ({ shapes: shape.ph('ftr', t), show: '0' as const })
    const V = (t: string) => ({ shapes: shape.ph('ftr', t) })
    // With room for 4 entries, A and B wait; C counts at once; visible A and B take theirs back, so D and E can wait
    // and a visible D and E take them back too. Only C counts, as when all could wait.
    const spec: PptxSpec = { slides: [H('A'), H('B'), H('C'), V('A'), V('B'), H('D'), H('E'), V('D'), V('E')] }
    for (const maxBlocks of [4, 100]) {
      const r = asSuccess(await read(spec, { limits: { maxBlocks, maxOutputChars: 1000 } }))
      expect([maxBlocks, r.text, r.hidden.slides]).toEqual([maxBlocks, 'A\n\nB\n\nD\n\nE', 1])
    }
  })
  it('a footer counted at once takes up no room among those its own slide holds, by entries and by characters', async () => {
    // As above, on one slide: what the slide holds is bounded with what the deck holds (here nothing), so C counts at
    // once and takes up no room there either. Visible A and B make room that D and E then fit in. Only C counts, with
    // the tight limits as with room to spare, in both modes.
    const footers = (a: string, b: string, c: string, d: string, e: string): PptxSpec => {
      const H = (t: string) => shape.ph('ftr', t, HIDE)
      const V = (t: string) => shape.ph('ftr', t)
      return {
        slides: [{ shapes: shape.textBox(['x']) + H(a) + H(b) + H(c) + V(a) + V(b) + H(d) + H(e) + V(d) + V(e) }],
      }
    }
    const cases = [
      // Room for 4 entries: a text and its owner take 2.
      { spec: footers('A', 'B', 'C', 'D', 'E'), tight: { maxBlocks: 4, maxOutputChars: 1000 } },
      // Room for 4 characters, with room for any number of entries.
      { spec: footers('AA', 'BB', 'CC', 'DD', 'EE'), tight: { maxBlocks: 100, maxOutputChars: 4 } },
    ]
    for (const { spec, tight } of cases) {
      for (const limits of [tight, { maxBlocks: 100, maxOutputChars: 1000 }]) {
        for (const hidden of [false, true]) {
          const r = asSuccess(await read(spec, { limits, include: { hidden } }))
          expect([limits, hidden, r.hidden.shapes]).toEqual([limits, hidden, 1])
        }
      }
    }
  })
  it('a hidden group counted for text after its footer takes up no room among those waiting', async () => {
    // The group's footer A is seen before its text: once the group is counted, A waits for nothing. B then waits
    // (2 entries, within maxBlocks 2) and the visible B of slide 2 takes it back: only the group counts.
    const spec: PptxSpec = {
      slides: [
        { shapes: shape.group(shape.ph('ftr', 'A') + shape.textBox(['g']), HIDE) + shape.ph('ftr', 'B', HIDE) },
        { shapes: shape.ph('ftr', 'B') },
      ],
    }
    const r = asSuccess(await read(spec, { limits: { maxBlocks: 2 } }))
    expect([r.text, r.hidden.shapes]).toEqual(['B', 1])
  })
  it('a text waiting since an earlier slide keeps its one entry when a slide adds owners and takes them back', async () => {
    const hiddenSlide = (t: string) => ({ shapes: shape.ph('ftr', t), show: '0' as const })
    // A waits (2 entries of maxBlocks 3). The group's A, then taken back as it counts for its text, leaves A's own
    // entry in place: C does not fit (4 entries) and counts at once, though a visible C comes later.
    const group: PptxSpec = {
      slides: [
        hiddenSlide('A'),
        {
          shapes:
            shape.group(shape.ph('ftr', 'A') + shape.textBox(['g']), HIDE) +
            shape.ph('ftr', 'B') +
            shape.ph('ftr', 'C', HIDE),
        },
        { shapes: shape.ph('ftr', 'C') },
      ],
    }
    const r = asSuccess(await read(group, { limits: { maxBlocks: 3 } }))
    expect([r.text, r.hidden.slides, r.hidden.shapes]).toEqual(['B\n\nC', 1, 2])
    // AAAA waits (4 characters of maxOutputChars 5). A hidden shape's AAAA joins it and a visible AAAA takes both back:
    // nothing waits, so CCCCCC (6) does not fit and counts at once, though a visible CCCCCC comes later.
    const chars: PptxSpec = {
      slides: [
        hiddenSlide('AAAA'),
        { shapes: shape.ph('ftr', 'AAAA', HIDE) + shape.ph('ftr', 'AAAA') + shape.ph('ftr', 'CCCCCC', HIDE) },
        { shapes: shape.ph('ftr', 'CCCCCC') },
      ],
    }
    const c = asSuccess(await read(chars, { limits: { maxOutputChars: 5 } }))
    expect([c.text, c.hidden.slides, c.hidden.shapes]).toEqual(['AAAA', 0, 1])
  })
  it('the footers of a slide that cannot be read are dropped with it, hidden ones too', async () => {
    const spec: PptxSpec = {
      slides: [
        { shapes: `${shape.ph('ftr', 'Gizli', HIDE)}${shape.ph('ftr', 'Görünür')}<broken` },
        { shapes: shape.title('A') },
      ],
    }
    const { off } = await both(spec)
    expect([off.text, off.hidden.found, off.warnings.map((w) => w.code)]).toEqual(['A', false, ['PART_SKIPPED']])
  })
})
