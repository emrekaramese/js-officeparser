import { readPptx } from '../../../src/formats/pptx/read.ts'
import { asSuccess } from '../../helpers/common.ts'
import { buildPptx, type PptxSpec, REL, type RelSpec, type SlideSpec, shape, smartArtDeck } from '../../helpers/pptx.ts'
import { extractWith, readDeck } from '../../helpers/read.ts'

const read = readDeck // ExtractResult; narrowed with asSuccess before .hidden/.stats are read

const DGM = 'http://schemas.openxmlformats.org/drawingml/2006/diagram'
const TABLE = 'http://schemas.openxmlformats.org/drawingml/2006/table'

const tree = (texts: string[]) => ({
  data: [{ type: 'doc' }, ...texts.map((text) => ({ text }))],
  cxn: texts.map((_, i) => ({ src: 0, dest: i + 1, srcOrd: i })),
})

/** A chain doc → n0 → n1 → … → n(n-1) of `n` text points. */
const chain = (n: number) => ({
  data: [{ type: 'doc' }, ...Array.from({ length: n }, (_, i) => ({ text: `n${i}` }))],
  cxn: Array.from({ length: n }, (_, i) => ({ src: i, dest: i + 1 })),
})

/** The one slide of a smartArtDeck. */
const slideOf = (deck: PptxSpec): SlideSpec => deck.slides[0] as SlideSpec

/** The relationship of type `type` from the one slide of a smartArtDeck. */
const relOf = (deck: PptxSpec, type: string): RelSpec => slideOf(deck).rels?.find((r) => r.type === type) as RelSpec

it('prefers the cached drawing (visual order)', async () => {
  const r = await read(smartArtDeck({ ...tree(['İkinci', 'Birinci']), drawing: ['Birinci', 'İkinci'] }))
  expect(r.text).toBe('Birinci\n\nİkinci')
})
it('falls back to the data model ordered by parOf/srcOrd, skipping transitions', async () => {
  const r = await read(
    smartArtDeck({
      data: [
        { type: 'doc' },
        { text: 'B' },
        { text: 'A' },
        { type: 'parTrans', text: 'gizli' },
        { text: 'A1' },
        { text: 'Z' },
      ],
      cxn: [
        { src: 0, dest: 1, srcOrd: 1 },
        { src: 0, dest: 2, srcOrd: 0 },
        { src: 2, dest: 4, srcOrd: 0 },
        { src: 0, dest: 3, srcOrd: 2 },
        { src: 0, dest: 5, srcOrd: 'x' },
        { src: 0, dest: 99 },
      ],
    }),
  )
  expect(r.text).toBe('A\n\nA1\n\nB\n\nZ')
})
it('keeps its place between other shapes and takes the slide path', async () => {
  const r = await read(
    smartArtDeck({ ...tree(['Orta']), before: shape.title('Başlık'), after: shape.textBox(['Son']) }),
  )
  expect(r.blocks.map((b) => [b.text, b.path])).toEqual([
    ['Başlık', []],
    ['Orta', ['Başlık']],
    ['Son', ['Başlık']],
  ])
})
it('a corrupt data part is skipped; the rest of the slide stays', async () => {
  const r = asSuccess(await read(smartArtDeck({ rawData: '<dgm:dataModel', before: shape.title('Kalır') })))
  expect([r.status, r.text]).toEqual(['partial', 'Kalır'])
  expect(r.warnings).toContainEqual(expect.objectContaining({ code: 'PART_SKIPPED', part: 'ppt/diagrams/data1.xml' }))
})
it('the same data part referenced twice is read once', async () => {
  expect((await read(smartArtDeck({ ...tree(['X']), frames: 2 }))).text).toBe('X')
})
it('cycles, shared children and diamonds terminate and visit each node once', async () => {
  const cyc = await read(
    smartArtDeck({
      data: [{ type: 'doc' }, { text: 'a' }, { text: 'b' }],
      cxn: [
        { src: 0, dest: 1 },
        { src: 1, dest: 2 },
        { src: 2, dest: 1 },
      ],
    }),
  )
  expect(cyc.text).toBe('a\n\nb')
  const dia = await read(
    smartArtDeck({
      data: [{ type: 'doc' }, { text: 'a' }, { text: 'b' }, { text: 'c' }],
      cxn: [
        { src: 0, dest: 1, srcOrd: 0 },
        { src: 0, dest: 2, srcOrd: 1 },
        { src: 1, dest: 3 },
        { src: 2, dest: 3 },
      ],
    }),
  )
  expect(dia.text).toBe('a\n\nc\n\nb')
})
it('a 100 000-deep chain does not overflow the stack', async () => {
  const n = 100_000
  const r = asSuccess(
    await read(
      smartArtDeck({
        data: [{ type: 'doc' }, ...Array.from({ length: n }, (_, i) => ({ text: `n${i}` }))],
        cxn: Array.from({ length: n }, (_, i) => ({ src: i, dest: i + 1 })),
      }),
      { limits: { maxBlocks: Infinity, maxOutputChars: Infinity } },
    ),
  )
  expect([r.status, r.blocks.length, r.blocks.at(-1)?.text]).toEqual(['ok', n, `n${n - 1}`])
})
it('a hidden SmartArt frame is excluded and counted', async () => {
  const r = asSuccess(await read(smartArtDeck({ ...tree(['g']), hidden: '1' })))
  expect([r.status, r.hidden.shapes]).toEqual(['empty', 1])
})

it('gives paragraphs of the slide; a slide with only SmartArt is a unit', async () => {
  const r = asSuccess(await read(smartArtDeck(tree(['X', 'Y']))))
  expect(r.blocks).toEqual([
    { kind: 'paragraph', text: 'X', path: [], source: { format: 'pptx', slide: 1, hidden: false, part: 'slide' } },
    { kind: 'paragraph', text: 'Y', path: [], source: { format: 'pptx', slide: 1, hidden: false, part: 'slide' } },
  ])
  expect([r.status, r.stats.slides, r.warnings]).toEqual(['ok', 1, []])
})
it('takes the text of points that are not transitions or presentation points, through parOf only', async () => {
  const r = await read(
    smartArtDeck({
      data: [
        { type: 'doc' },
        { text: 'a' },
        { type: 'sibTrans', text: 'x' },
        { type: 'pres', text: 'y' },
        { type: 'asst', text: 'b' },
        { text: 'c' },
      ],
      cxn: [
        { src: 0, dest: 1, srcOrd: 0 },
        { src: 0, dest: 2, srcOrd: 1 },
        { src: 0, dest: 3, srcOrd: 2 },
        { src: 0, dest: 4, srcOrd: 3 },
        // Only parOf connections make the tree: 'c' hangs from the document by presOf alone.
        { src: 0, dest: 5, srcOrd: 4, type: 'presOf' },
      ],
    }),
  )
  expect(r.text).toBe('a\n\nb')
})
it('reads the text body of each drawing shape and nothing else of the drawing', async () => {
  const r = await read(smartArtDeck({ ...tree(['model']), drawing: ['Bir', ' ', 'İki\nsatır'] }))
  expect(r.blocks.map((b) => b.text)).toEqual(['Bir', 'İki\nsatır'])
})
it('reads a table only from a table frame and SmartArt only from a diagram frame', async () => {
  const deck = smartArtDeck(tree(['X']))
  const tbl =
    '<a:tbl><a:tblGrid/><a:tr h="1"><a:tc><a:txBody><a:bodyPr/><a:p><a:r><a:t>hücre</a:t></a:r></a:p></a:txBody></a:tc></a:tr></a:tbl>'
  const relIds = `<dgm:relIds xmlns:dgm="${DGM}" r:dm="rId2"/>`
  slideOf(deck).shapes = shape.graphicFrame(DGM, tbl) + shape.graphicFrame(TABLE, relIds)
  const r = asSuccess(await read(deck))
  expect([r.status, r.text, r.warnings]).toEqual(['empty', '', []])
})
it('follows r:dm only through an internal diagramData relationship, silently', async () => {
  const cases: Array<Partial<RelSpec>> = [{ external: true }, { type: REL.diagramLayout }, { id: 'rIdOther' }]
  for (const change of cases) {
    const deck = smartArtDeck({ ...tree(['X']), before: shape.title('T') })
    Object.assign(relOf(deck, REL.diagramData), change)
    const r = asSuccess(await read(deck))
    expect([r.status, r.text, r.warnings]).toEqual(['ok', 'T', []])
  }
})
it('a drawing relationship that is external or of another type is not followed: the data model is read', async () => {
  const cases: Array<Partial<RelSpec>> = [{ external: true }, { type: REL.diagramData }]
  for (const change of cases) {
    const deck = smartArtDeck({ ...tree(['model']), drawing: ['çizim'] })
    Object.assign(relOf(deck, REL.diagramDrawing), change)
    const r = asSuccess(await read(deck))
    expect([r.status, r.text, r.warnings]).toEqual(['ok', 'model', []])
  }
})
it('a drawing relationship whose part is missing is not followed: the data model is read, silently', async () => {
  const deck = smartArtDeck({ ...tree(['model']), drawing: ['çizim'] })
  // The data part still names the drawing (dsp:dataModelExt) and the slide keeps the relationship; only the part is gone.
  const { 'ppt/diagrams/drawing1.xml': _drawing, ...rest } = deck.extra ?? {}
  deck.extra = rest
  const r = asSuccess(await read(deck))
  expect([r.status, r.text, r.warnings]).toEqual(['ok', 'model', []])
})
it('a corrupt drawing part is skipped; that SmartArt gives nothing', async () => {
  const deck = smartArtDeck({ ...tree(['model']), drawing: ['çizim'], before: shape.title('Kalır') })
  deck.extra = { ...deck.extra, 'ppt/diagrams/drawing1.xml': '<dsp:drawing' }
  const r = asSuccess(await read(deck))
  expect([r.status, r.text]).toEqual(['partial', 'Kalır'])
  expect(r.warnings).toEqual([expect.objectContaining({ code: 'PART_SKIPPED', part: 'ppt/diagrams/drawing1.xml' })])
})
it('a data or drawing part with another root element is skipped', async () => {
  const data = asSuccess(await read(smartArtDeck({ rawData: `<dgm:layoutDef xmlns:dgm="${DGM}"/>` })))
  expect([data.status, data.warnings]).toEqual([
    'partial',
    [expect.objectContaining({ code: 'PART_SKIPPED', part: 'ppt/diagrams/data1.xml' })],
  ])
  const deck = smartArtDeck({ ...tree(['model']), drawing: ['çizim'] })
  deck.extra = { ...deck.extra, 'ppt/diagrams/drawing1.xml': '<root/>' }
  const drawing = asSuccess(await read(deck))
  expect([drawing.status, drawing.text, drawing.warnings]).toEqual([
    'partial',
    '',
    [expect.objectContaining({ code: 'PART_SKIPPED', part: 'ppt/diagrams/drawing1.xml' })],
  ])
})
it('a corrupt slide rels part gives one PART_SKIPPED; the slide text stays', async () => {
  const deck = smartArtDeck({ ...tree(['X']), before: shape.title('T') })
  deck.extra = { ...deck.extra, 'ppt/slides/_rels/slide1.xml.rels': '<broken' }
  const r = asSuccess(await read(deck))
  expect([r.status, r.text]).toEqual(['partial', 'T'])
  expect(r.warnings).toEqual([
    expect.objectContaining({ code: 'PART_SKIPPED', part: 'ppt/slides/_rels/slide1.xml.rels' }),
  ])
})
it('a drawing part read before is not read again: the data model of the second diagram is read', async () => {
  const deck = smartArtDeck({ ...tree(['model']), drawing: ['çizim'] })
  const slide = slideOf(deck)
  // A second data part, a copy of the first, that names the same drawing.
  slide.shapes += shape.smartArt({ dm: 'rId7' })
  slide.rels?.push({ id: 'rId7', type: REL.diagramData, target: '../diagrams/data2.xml' })
  deck.extra = { ...deck.extra, 'ppt/diagrams/data2.xml': deck.extra?.['ppt/diagrams/data1.xml'] as string }
  expect((await read(deck)).text).toBe('çizim\n\nmodel')
})
it('a hidden SmartArt frame is included with include.hidden and still counted', async () => {
  const r = asSuccess(await read(smartArtDeck({ ...tree(['g']), hidden: 'true' }), { include: { hidden: true } }))
  expect([r.status, r.text, r.hidden.shapes]).toEqual(['ok', 'g', 1])
})
it('a SmartArt frame in a hidden group adds to the group, which is counted once', async () => {
  const cases = [
    shape.group(shape.smartArt(), { hidden: '1' }),
    shape.group(shape.smartArt() + shape.textBox(['metin']), { hidden: '1' }),
    shape.group(shape.smartArt({ hidden: '1' }), { hidden: '1' }),
  ]
  for (const shapes of cases) {
    const deck = smartArtDeck(tree(['g']))
    slideOf(deck).shapes = shapes
    const off = asSuccess(await read(deck))
    expect([off.status, off.hidden.shapes]).toEqual(['empty', 1])
    const on = asSuccess(await read(deck, { include: { hidden: true } }))
    expect([on.status, on.hidden.shapes]).toEqual(['ok', 1])
  }
  // A hidden group whose SmartArt has no text is not counted.
  const empty = smartArtDeck(tree([' ']))
  slideOf(empty).shapes = shape.group(shape.smartArt(), { hidden: '1' })
  expect(asSuccess(await read(empty)).hidden).toEqual(expect.objectContaining({ found: false, shapes: 0 }))
})
it('a left-out hidden frame does not claim the data part: a visible frame on it still shows it', async () => {
  const deck = smartArtDeck(tree(['X']))
  slideOf(deck).shapes = shape.smartArt({ hidden: '1' }) + shape.smartArt()
  const off = asSuccess(await read(deck))
  expect([off.status, off.text, off.hidden.shapes]).toEqual(['ok', 'X', 1])
  // Included, the hidden frame claims it; the visible frame has nothing left to add. The count is the same.
  const on = asSuccess(await read(deck, { include: { hidden: true } }))
  expect([on.status, on.text, on.hidden.shapes]).toEqual(['ok', 'X', 1])
})
it('an excluded hidden slide is counted by its SmartArt; its probe leaves the data part to a later slide', async () => {
  const deck = smartArtDeck(tree(['X']))
  const slide = slideOf(deck)
  deck.slides = [{ ...slide, show: '0' }, { ...slide }]
  const off = asSuccess(await read(deck))
  expect([off.status, off.text, off.stats.slides, off.hidden.slides]).toEqual(['ok', 'X', 1, 1])
  expect(off.blocks[0]?.source).toEqual({ format: 'pptx', slide: 2, hidden: false, part: 'slide' })
  const on = asSuccess(await read(deck, { include: { hidden: true } }))
  expect([on.status, on.text, on.stats.slides, on.hidden.slides]).toEqual(['ok', 'X', 1, 1])
  expect(on.blocks[0]?.source).toEqual({ format: 'pptx', slide: 1, hidden: true, part: 'slide' })
})
it('excluded hidden slides that share a SmartArt probe it once', async () => {
  const deck = smartArtDeck(tree(['X']))
  const slide = slideOf(deck)
  deck.slides = [
    { ...slide, show: '0' },
    { ...slide, show: '0' },
  ]
  const off = asSuccess(await read(deck))
  expect([off.status, off.hidden.slides]).toEqual(['empty', 1])
  const on = asSuccess(await read(deck, { include: { hidden: true } }))
  expect([on.status, on.text, on.hidden.slides]).toEqual(['ok', 'X', 1])
})
it('the output limit stops inside SmartArt text, and nothing after it is read', async () => {
  const deck = smartArtDeck(tree(['a', 'b', 'c']))
  deck.slides.push({ shapes: shape.title('Sonraki') })
  const r = asSuccess(await read(deck, { limits: { maxBlocks: 2 } }))
  expect([r.status, r.text, r.stats.slides]).toEqual(['partial', 'a\n\nb', 1])
  expect(r.warnings).toEqual([expect.objectContaining({ code: 'OUTPUT_TRUNCATED', limit: 'maxBlocks' })])
  // The budget is charged in reading order: the shapes after the frame are read with the slide, before the SmartArt
  // text fills the frame's place, so they are in the output and the SmartArt text is cut instead.
  const after = await read(smartArtDeck({ ...tree(['a', 'b', 'c']), after: shape.textBox(['Son']) }), {
    limits: { maxBlocks: 2 },
  })
  expect([after.status, after.text]).toEqual(['partial', 'a\n\nSon'])
})
it('checks the signal while it walks the data model', async () => {
  const controller = new AbortController()
  const reason = new Error('stop')
  let filled = false
  const result = extractWith(
    {
      pptx: (pkg, mainPart, out) => {
        const parse = pkg.parse.bind(pkg)
        vi.spyOn(pkg, 'parse').mockImplementation(async (part, handler) => {
          await parse(part, handler)
          // Aborted once the data part is read: only the walk of its model can notice before its text is placed.
          if (part === 'ppt/diagrams/data1.xml') controller.abort(reason)
        })
        const fill = out.fill.bind(out)
        vi.spyOn(out, 'fill').mockImplementation((slot, blocks) => {
          filled = true
          return fill(slot, blocks)
        })
        return readPptx(pkg, mainPart, out)
      },
    },
    buildPptx(smartArtDeck(chain(5000))),
    { signal: controller.signal, limits: { maxBlocks: Infinity, maxOutputChars: Infinity } },
  )
  await expect(result).rejects.toBe(reason)
  expect(filled).toBe(false)
})
