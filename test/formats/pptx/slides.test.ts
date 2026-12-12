import type { ExtractOptions } from '../../../src/api/types.ts'
import { ResultBuilder, StopReading } from '../../../src/core/result.ts'
import { readPptx } from '../../../src/formats/pptx/read.ts'
import { type HiddenScope, readSlide, type SlideState } from '../../../src/formats/pptx/slide.ts'
import { toSource } from '../../../src/io/source.ts'
import { openPackage } from '../../../src/opc/package.ts'
import { readZip } from '../../../src/zip/archive.ts'
import { asSuccess, ctx } from '../../helpers/common.ts'
import { buildPptx, type PptxSpec, REL, shape, slideXml, smartArtDeck } from '../../helpers/pptx.ts'
import { readDeck } from '../../helpers/read.ts'

const read = readDeck // ExtractResult; narrowed with asSuccess before .hidden/.stats are read

it('follows sldIdLst order, not file names', async () => {
  const r = await read({
    slides: [{ shapes: shape.title('A') }, { shapes: shape.title('B') }, { shapes: shape.title('C') }],
    order: [2, 0, 1],
  })
  expect(r.text).toBe('C\n\nA\n\nB')
  expect(r.blocks.map((b) => b.source)).toEqual(
    [1, 2, 3].map((slide) => ({ format: 'pptx', slide, hidden: false, part: 'slide' })),
  )
})
it('maps placeholders and text boxes to block kinds', async () => {
  const r = await read({
    slides: [
      {
        shapes: [
          shape.body([
            'Madde 1',
            { text: 'Alt', lvl: 1 },
            { text: 'Numaralı', bullet: 'autonum' },
            { text: 'Düz', bullet: 'none' },
          ]),
          shape.title(['Satış', '2026']),
          shape.subTitle(['Alt başlık']),
          shape.ph('dt', '10.12.2026'),
          shape.ph('sldNum', '7'),
          shape.textBox(['Not', { text: 'Elle madde', bullet: 'char' }]),
          shape.body(['Tipsiz'], { type: null }),
        ].join(''),
      },
    ],
  })
  expect(
    r.blocks.map((b) => [b.kind, b.text, b.path, 'level' in b ? b.level : null, 'ordered' in b ? b.ordered : null]),
  ).toEqual([
    ['list-item', 'Madde 1', ['Satış 2026'], 0, false],
    ['list-item', 'Alt', ['Satış 2026'], 1, false],
    ['list-item', 'Numaralı', ['Satış 2026'], 0, true],
    ['paragraph', 'Düz', ['Satış 2026'], null, null],
    ['heading', 'Satış 2026', [], 1, null],
    ['paragraph', 'Alt başlık', ['Satış 2026'], null, null],
    ['paragraph', 'Not', ['Satış 2026'], null, null],
    ['list-item', 'Elle madde', ['Satış 2026'], 0, false],
    ['list-item', 'Tipsiz', ['Satış 2026'], 0, false],
  ])
})
it('path comes from the first emitted non-empty title', async () => {
  const empty = await read({ slides: [{ shapes: shape.title(' ') + shape.textBox(['x']) }] })
  expect(empty.blocks[0]?.path).toEqual([])
  const hidden = asSuccess(
    await read({ slides: [{ shapes: shape.title('Gizli', { hidden: '1' }) + shape.textBox(['x']) }] }),
  )
  expect([hidden.blocks[0]?.path, hidden.hidden.shapes]).toEqual([[], 1])
  const br = await read({ slides: [{ shapes: shape.title('Satış\n2026') + shape.textBox(['x']) }] })
  expect(br.blocks.map((b) => [b.text, b.path])).toEqual([
    ['Satış\n2026', []],
    ['x', ['Satış\n2026']],
  ])
})
it.each([
  ['0', '1'],
  ['false', 'true'],
] as const)('hidden content (show=%s, hidden=%s) is skipped by default and counted', async (show, hidden) => {
  const spec: PptxSpec = {
    slides: [
      {
        shapes:
          shape.group(shape.textBox(['grupta'])) +
          shape.textBox(['saklı'], { hidden }) +
          shape.group(shape.textBox(['saklı grup']), { hidden }),
      },
      { shapes: shape.title('Gizli slayt') + shape.textBox(['x'], { hidden }), show },
    ],
  }
  const r = asSuccess(await read(spec))
  expect([r.text, r.stats.slides]).toEqual(['grupta', 1])
  expect(r.hidden).toMatchObject({ found: true, included: false, slides: 1, shapes: 2 })
  const all = asSuccess(await read(spec, { include: { hidden: true } }))
  expect(all.text).toBe('grupta\n\nsaklı\n\nsaklı grup\n\nGizli slayt\n\nx')
  expect(all.blocks.at(-1)?.source).toMatchObject({ slide: 2, hidden: true })
  expect(all.hidden).toMatchObject({ found: true, included: true, slides: 1, shapes: 2 }) // the hidden 'x' on the hidden slide is not counted again
})
it('a hidden slide whose only text is in a hidden shape counts as one slide in both modes', async () => {
  const spec: PptxSpec = {
    slides: [{ shapes: shape.title('A') }, { shapes: shape.textBox(['x'], { hidden: '1' }), show: '0' }],
  }
  const r = asSuccess(await read(spec))
  expect([r.text, r.hidden]).toEqual(['A', expect.objectContaining({ found: true, slides: 1, shapes: 0 })])
  const all = asSuccess(await read(spec, { include: { hidden: true } }))
  expect([all.text, all.hidden]).toEqual(['A\n\nx', expect.objectContaining({ found: true, slides: 1, shapes: 0 })])
})
it('hidden date and slide-number placeholders are not hidden content', async () => {
  const r = asSuccess(
    await read({
      slides: [
        {
          shapes:
            shape.textBox(['x']) +
            shape.ph('sldNum', '7', { hidden: '1' }) +
            shape.ph('dt', '1.1.2026', { hidden: '1' }),
        },
      ],
    }),
  )
  expect([r.text, r.hidden.found]).toEqual(['x', false])
})
it('hidden content that produces no text is not counted; whitespace-only slides are not units', async () => {
  const r = asSuccess(
    await read({
      slides: [
        { shapes: shape.textBox([' '], { hidden: '1' }) + shape.textBox(['\u200B'], { hidden: '1' }) },
        { shapes: shape.textBox([' ']) },
      ],
    }),
  )
  expect([r.status, r.hidden.found, r.stats.slides]).toEqual(['empty', false, 0])
})
it('a corrupt hidden slide is still PART_SKIPPED', async () => {
  const r = await read({ slides: [{ shapes: shape.title('A') }, { shapes: '<broken', show: '0' }] })
  expect([r.status, r.text]).toEqual(['partial', 'A'])
  expect(r.warnings.map((w) => [w.code, w.part])).toEqual([['PART_SKIPPED', 'ppt/slides/slide2.xml']])
})
it('skips a corrupt slide without leaking its partial blocks, keeping numbering', async () => {
  const r = await read({
    slides: [
      { shapes: shape.title('A') },
      { shapes: `${shape.textBox(['yarım'])}<p:sp><broken` },
      { shapes: shape.title('C') },
    ],
  })
  expect([r.status, r.text]).toEqual(['partial', 'A\n\nC'])
  expect(r.blocks[1]?.source).toMatchObject({ slide: 3 })
  expect(r.warnings).toContainEqual(expect.objectContaining({ code: 'PART_SKIPPED', part: 'ppt/slides/slide2.xml' }))
})
it('only internal relationships of kind slide are followed', async () => {
  const ext = await read({
    slides: [{ shapes: shape.title('A') }, { shapes: shape.title('B'), presRel: { external: true } }],
  })
  expect([ext.status, ext.text]).toEqual(['partial', 'A'])
  expect(ext.warnings).toContainEqual(
    expect.objectContaining({
      code: 'PART_SKIPPED',
      part: 'ppt/_rels/presentation.xml.rels',
      message: expect.stringContaining('not a slide'),
    }),
  )
  const layout = await read({
    slides: [
      { shapes: shape.title('A') },
      { shapes: '', presRel: { type: REL.slideLayout, target: 'slideLayouts/slideLayout1.xml' } },
    ],
    layoutText: 'Başlık ekle',
  })
  expect([layout.status, layout.text]).toEqual(['partial', 'A'])
})
it('corrupt or missing presentation.xml is CORRUPT with format pptx', async () => {
  const r = await read({ slides: [{ shapes: '' }], extra: { 'ppt/presentation.xml': '<p:presentation' } })
  expect(r).toMatchObject({ status: 'error', format: 'pptx', error: { code: 'CORRUPT', part: 'ppt/presentation.xml' } })
  const m = await read({ slides: [{ shapes: '' }], omit: ['ppt/presentation.xml'] })
  expect(m).toMatchObject({ status: 'error', format: 'pptx', error: { code: 'CORRUPT', part: 'ppt/presentation.xml' } })
})
it('a slide referenced twice is read once', async () => {
  const r = await read({ slides: [{ shapes: shape.title('A') }, { shapes: shape.title('B') }], order: [0, 0, 1] })
  expect(r.text).toBe('A\n\nB')
  expect(r.blocks[1]?.source).toMatchObject({ slide: 3 })
})
it('alt-producer: other prefixes, absolute targets, typeless placeholders, no app.xml give identical blocks', async () => {
  const spec = { slides: [{ shapes: shape.title('T') + shape.body(['b'], { type: null }) }] }
  const a = await read(spec)
  const b = await read({ ...spec, prefixes: { p: 'pml', a: 'dml', r: 'rel' }, absoluteTargets: true, omitApp: true })
  expect(a.blocks).toHaveLength(2)
  expect(b.blocks).toEqual(a.blocks)
})

// Beyond the brief's list: the rules above that its tests leave open.

it('a hidden group is one shape, the hidden shapes inside it included', async () => {
  const inner = shape.textBox(['a'], { hidden: '1' }) + shape.textBox(['b'])
  const spec: PptxSpec = { slides: [{ shapes: shape.title('T') + shape.group(inner, { hidden: 'true' }) }] }
  const r = asSuccess(await read(spec))
  expect([r.text, r.hidden.shapes]).toEqual(['T', 1])
  const all = asSuccess(await read(spec, { include: { hidden: true } }))
  expect([all.text, all.hidden.shapes]).toEqual(['T\n\na\n\nb', 1])
})
it('a hidden slide whose only text is a footer is counted, but is no unit', async () => {
  // include.hidden would add the footer (spec §8.6); a footer is not the slide's own block (spec §8.2).
  const r = asSuccess(await read({ slides: [{ shapes: shape.ph('ftr', 'Şirket'), show: '0' }] }))
  expect([r.status, r.hidden.found, r.hidden.slides, r.stats.slides]).toEqual(['empty', true, 1, 0])
})
it('stops at the output limit: later slides are not read, the stopped slide still counts', async () => {
  const r = asSuccess(
    await read(
      { slides: [{ shapes: shape.title('A') + shape.textBox(['b']) }, { shapes: '<broken' }] },
      { limits: { maxBlocks: 1 } },
    ),
  )
  expect([r.status, r.text, r.stats.slides]).toEqual(['partial', 'A', 1])
  // Slide 2 is malformed: had it been read, a PART_SKIPPED warning would be here too.
  expect(r.warnings.map((w) => w.code)).toEqual(['OUTPUT_TRUNCATED'])
})
it('groups nest: a hidden group in a visible one, groups in a hidden one', async () => {
  const spec: PptxSpec = {
    slides: [
      {
        shapes:
          shape.textBox(['a']) +
          shape.group(
            shape.textBox(['b']) +
              shape.group(shape.textBox(['c']) + shape.textBox(['d'], { hidden: '1' }), { hidden: '1' }) +
              shape.textBox(['e']),
          ) +
          shape.group(
            shape.textBox(['f']) +
              shape.group(shape.textBox(['g']), { hidden: '1' }) +
              shape.group(shape.textBox(['h'])),
            { hidden: 'true' },
          ) +
          shape.group(shape.group(shape.textBox(['i']))) +
          shape.textBox(['j']),
      },
    ],
  }
  // One count per outermost hidden group: the inner one of the visible group, and the hidden outer group.
  const r = asSuccess(await read(spec))
  expect(r.blocks.map((b) => b.text)).toEqual(['a', 'b', 'e', 'i', 'j'])
  expect(r.hidden).toMatchObject({ found: true, included: false, slides: 0, shapes: 2 })
  const all = asSuccess(await read(spec, { include: { hidden: true } }))
  expect(all.blocks.map((b) => b.text)).toEqual(['a', 'b', 'c', 'd', 'e', 'f', 'g', 'h', 'i', 'j'])
  expect(all.hidden).toMatchObject({ found: true, included: true, slides: 0, shapes: 2 })
})
it('a slide referenced twice through targets that differ only in case is read once', async () => {
  const r = await read({
    slides: [
      { shapes: shape.title('A') },
      { shapes: shape.title('B'), presRel: { target: 'slides/SLIDE1.xml' } },
      { shapes: shape.title('C') },
    ],
  })
  expect([r.status, r.text, r.warnings]).toEqual(['ok', 'A\n\nC', []])
  expect(r.blocks.map((b) => b.source)).toMatchObject([{ slide: 1 }, { slide: 3 }])
})
it('a slide part missing from the archive is PART_SKIPPED; the other slides are read', async () => {
  const r = await read({
    slides: [{ shapes: shape.title('A') }, { shapes: shape.title('B') }, { shapes: shape.title('C') }],
    omit: ['ppt/slides/slide2.xml'],
  })
  expect([r.status, r.text]).toEqual(['partial', 'A\n\nC'])
  expect(r.blocks.map((b) => b.source)).toMatchObject([{ slide: 1 }, { slide: 3 }])
  expect(r.warnings.map((w) => [w.code, w.part])).toEqual([['PART_SKIPPED', 'ppt/slides/slide2.xml']])
})

describe('warnings quote what the document names only clipped (spec §9: a small file gives no huge result)', () => {
  const PML = 'http://schemas.openxmlformats.org/presentationml/2006/main'
  const RELS = 'http://schemas.openxmlformats.org/officeDocument/2006/relationships'
  const long = 'x'.repeat(5_000_000)
  /** What a message quotes of `s`: its first 40 characters, then an ellipsis. */
  const clipped = (s: string) => `${s.slice(0, 40)}…`
  /** What a warning's `part` shows of a part name `s`: its first 1,024 characters, then an ellipsis. */
  const shown = (s: string) => `${s.slice(0, 1024)}…`
  /** The warnings of `spec` read with `opts`, after checking that the whole result stays small. */
  const warnings = async (spec: PptxSpec, opts?: ExtractOptions) => {
    const r = asSuccess(await read(spec, opts))
    expect(JSON.stringify(r).length).toBeLessThan(10_000)
    return r.warnings.map((w) => [w.code, w.part, w.message])
  }

  it('a slide id with a relationship id of 5M characters that leads nowhere', async () => {
    const presentation = `<p:presentation xmlns:p="${PML}" xmlns:r="${RELS}"><p:sldIdLst><p:sldId id="256" r:id="${long}"/></p:sldIdLst></p:presentation>`
    expect(
      await warnings({ slides: [{ shapes: shape.title('A') }], extra: { 'ppt/presentation.xml': presentation } }),
    ).toEqual([
      [
        'PART_SKIPPED',
        'ppt/_rels/presentation.xml.rels',
        `The part could not be read and was skipped: Relationship ${clipped(long)} not found or not a slide`,
      ],
    ])
  })
  it('a slide, notes slide or SmartArt data part whose target of 5M characters names no part', async () => {
    const target = `${long}.xml`
    const missing = (folder: string) => [
      'PART_SKIPPED',
      shown(`ppt/${folder}/${target}`),
      'The part could not be read and was skipped: Part not found',
    ]
    expect(await warnings({ slides: [{ shapes: shape.title('A'), presRel: { target: `slides/${target}` } }] })).toEqual(
      [missing('slides')],
    )
    const notes = { id: 'rId9', type: REL.notesSlide, target: `../notesSlides/${target}` }
    expect(
      await warnings({ slides: [{ shapes: shape.title('A'), rels: [notes] }] }, { include: { notes: true } }),
    ).toEqual([missing('notesSlides')])
    const diagram = smartArtDeck({ data: [{ type: 'doc' }] })
    const rels = (diagram.slides[0]?.rels ?? []).map((r) =>
      r.type === REL.diagramData ? { ...r, target: `../diagrams/${target}` } : r,
    )
    expect(await warnings({ ...diagram, slides: [{ shapes: diagram.slides[0]?.shapes ?? '', rels }] })).toEqual([
      missing('diagrams'),
    ])
  })
  it('missing parts whose names differ only past their first 40 characters, or 1,024, each skipped once', async () => {
    const missing = (part: string) => [
      'PART_SKIPPED',
      part,
      'The part could not be read and was skipped: Part not found',
    ]
    // Names a document may well have: shown whole, and two warnings.
    const guid = 'slide-0a1b2c3d-4e5f-6789-abcd-ef01234567'
    const targets = [`${guid}89.xml`, `${guid}80.xml`]
    const slides = targets.map((target) => ({ shapes: shape.title('A'), presRel: { target: `slides/${target}` } }))
    expect(await warnings({ slides })).toEqual(targets.map((t) => missing(`ppt/slides/${t}`)))
    const notesTarget = '../notesSlides/notesSlide-for-the-first-slide-of-the-deck.xml'
    const notes = { id: 'rId9', type: REL.notesSlide, target: notesTarget }
    expect(await warnings({ slides: [{ shapes: shape.title('A'), rels: [notes] }] })).toEqual([
      missing('ppt/notesSlides/notesSlide-for-the-first-slide-of-the-deck.xml'),
    ])
    // Crafted names of 5M characters that differ only at their end: two warnings, each shown clipped (the same name
    // again is not followed again, spec §9).
    const crafted = [`${long}a.xml`, `${long}b.xml`, `${long}a.xml`]
    const many = crafted.map((target) => ({ shapes: shape.title('A'), presRel: { target: `slides/${target}` } }))
    expect(await warnings({ slides: many })).toEqual(crafted.slice(0, 2).map((t) => missing(shown(`ppt/slides/${t}`))))
  })
})

const IGNORABLE_ROOT = (local: string) =>
  `<x:${local} xmlns:x="urn:example:x" xmlns:mc="http://schemas.openxmlformats.org/markup-compatibility/2006" mc:Ignorable="x"><x:cSld/></x:${local}>`
describe('root elements', () => {
  it('a slide whose root is ignorable is skipped, not read as empty (D06)', async () => {
    const r = await readDeck({
      slides: [{ shapes: shape.textBox(['Merhaba']) }],
      extra: { 'ppt/slides/slide1.xml': IGNORABLE_ROOT('sld') },
    })
    expect(r).toMatchObject({ status: 'partial', warnings: [{ code: 'PART_SKIPPED', part: 'ppt/slides/slide1.xml' }] })
  })
  it('a main part whose root is ignorable is CORRUPT (D06)', async () => {
    const r = await readDeck({ slides: [], extra: { 'ppt/presentation.xml': IGNORABLE_ROOT('presentation') } })
    expect(r).toMatchObject({ status: 'error', error: { code: 'CORRUPT', part: 'ppt/presentation.xml' } })
  })
  const PML = 'http://schemas.openxmlformats.org/presentationml/2006/main'
  const RELS = 'http://schemas.openxmlformats.org/officeDocument/2006/relationships'
  /** `xml` with the Transitional PresentationML, DrawingML and relationship namespaces swapped for Strict ones. */
  const strict = (xml: string) =>
    xml
      .replaceAll(PML, 'http://purl.oclc.org/ooxml/presentationml/main')
      .replaceAll('http://schemas.openxmlformats.org/drawingml/2006/main', 'http://purl.oclc.org/ooxml/drawingml/main')
      .replaceAll(RELS, 'http://purl.oclc.org/ooxml/officeDocument/relationships')
  /** A main part with root `root` listing one slide, rId1. */
  const presentation = (root: string) =>
    `<p:${root} xmlns:p="${PML}" xmlns:r="${RELS}"><p:sldIdLst><p:sldId id="256" r:id="rId1"/></p:sldIdLst></p:${root}>`

  it('a presentation part whose root is not p:presentation is CORRUPT', async () => {
    const r = await read({
      slides: [{ shapes: shape.title('A') }],
      extra: { 'ppt/presentation.xml': presentation('notesMaster') },
    })
    expect(r).toMatchObject({
      status: 'error',
      format: 'pptx',
      error: { code: 'CORRUPT', part: 'ppt/presentation.xml', message: 'Unexpected root element <p:notesMaster>' },
    })
  })
  it('a slide part whose root is not p:sld is PART_SKIPPED, the others read and numbered as before', async () => {
    const layout = slideXml(shape.title('L')).replace(/(<\/?p:)sld(?=[\s>])/g, '$1sldLayout')
    const r = await read({
      slides: [{ shapes: shape.title('A') }, { shapes: '' }, { shapes: shape.title('C') }],
      extra: { 'ppt/slides/slide2.xml': layout },
    })
    expect([r.status, r.text]).toEqual(['partial', 'A\n\nC'])
    expect(r.blocks.map((b) => b.source)).toMatchObject([{ slide: 1 }, { slide: 3 }])
    expect(r.warnings.map((w) => [w.code, w.part, w.message])).toEqual([
      [
        'PART_SKIPPED',
        'ppt/slides/slide2.xml',
        'The part could not be read and was skipped: Unexpected root element <p:sldLayout>',
      ],
    ])
  })
  it('Strict-namespace presentation and slide roots are read', async () => {
    const r = await read({
      slides: [{ shapes: '' }],
      extra: {
        'ppt/presentation.xml': strict(presentation('presentation')),
        'ppt/slides/slide1.xml': strict(slideXml(shape.title('S') + shape.textBox(['x']))),
      },
    })
    expect([r.status, r.text, r.warnings]).toEqual(['ok', 'S\n\nx', []])
  })
})
it('reads text in an element of the Word 2010 or VML namespaces that mc:Ignorable names; an unknown one stays skipped', async () => {
  // Known namespaces are never ignorable (DOCX reads w14:checkbox, which Word marks ignorable); PowerPoint writes none
  // of these in a text body, so only a crafted slide shows the difference.
  const prefixes = ['w14', 'wps', 'wpg', 'v', 'o', 'z']
  const decls =
    'xmlns:mc="http://schemas.openxmlformats.org/markup-compatibility/2006"' +
    ' xmlns:w14="http://schemas.microsoft.com/office/word/2010/wordml"' +
    ' xmlns:wps="http://schemas.microsoft.com/office/word/2010/wordprocessingShape"' +
    ' xmlns:wpg="http://schemas.microsoft.com/office/word/2010/wordprocessingGroup"' +
    ' xmlns:v="urn:schemas-microsoft-com:vml" xmlns:o="urn:schemas-microsoft-com:office:office"' +
    ` xmlns:z="urn:example:z" mc:Ignorable="${prefixes.join(' ')}"`
  const runs = prefixes.map((p) => `<${p}:x><a:r><a:t> ${p}</a:t></a:r></${p}:x>`).join('')
  const sp =
    '<p:sp><p:nvSpPr><p:cNvPr id="0" name="T"/><p:cNvSpPr txBox="1"/><p:nvPr/></p:nvSpPr><p:spPr/>' +
    `<p:txBody><a:bodyPr/><a:p><a:r><a:t>a</a:t></a:r>${runs}</a:p></p:txBody></p:sp>`
  const slide = slideXml(sp).replace('<p:sld ', `<p:sld ${decls} `)
  const r = await read({ slides: [{ shapes: '' }], extra: { 'ppt/slides/slide1.xml': slide } })
  expect([r.text, r.warnings]).toEqual(['a w14 wps wpg v o', []])
})
it('names a root element of the Word 2010 or VML namespaces by its namespace key', async () => {
  const r = await read({
    slides: [{ shapes: shape.textBox(['x']) }],
    extra: { 'ppt/slides/slide1.xml': '<v:shape xmlns:v="urn:schemas-microsoft-com:vml"/>' },
  })
  expect(r).toMatchObject({
    status: 'partial',
    warnings: [
      {
        code: 'PART_SKIPPED',
        part: 'ppt/slides/slide1.xml',
        message: 'The part could not be read and was skipped: Unexpected root element <v:shape>',
      },
    ],
  })
})
it('a corrupt presentation rels part is CORRUPT: it belongs to the main part', async () => {
  const r = await read({
    slides: [{ shapes: shape.title('A') }],
    extra: { 'ppt/_rels/presentation.xml.rels': '<broken' },
  })
  expect(r).toMatchObject({
    status: 'error',
    format: 'pptx',
    error: { code: 'CORRUPT', part: 'ppt/_rels/presentation.xml.rels' },
  })
})
it('a missing presentation rels part is CORRUPT when slides are listed: nothing could be read', async () => {
  const rels = 'ppt/_rels/presentation.xml.rels'
  const r = await read({ slides: [{ shapes: shape.title('A') }], omit: [rels] })
  expect(r).toMatchObject({
    status: 'error',
    format: 'pptx',
    error: { code: 'CORRUPT', part: rels, message: 'The presentation has no relationships part' },
  })
  // A presentation that lists no slide needs none.
  const none = asSuccess(await read({ slides: [], omit: [rels] }))
  expect([none.status, none.warnings]).toEqual(['empty', []])
})
it('checks the signal between slides, even when no slide part is read', async () => {
  const controller = new AbortController()
  const reason = new Error('stop')
  const c = ctx({ signal: controller.signal })
  const layout = { type: REL.slideLayout, target: 'slideLayouts/slideLayout1.xml' }
  const bytes = buildPptx({ slides: [{ shapes: '', presRel: layout }], order: [0, 0, 0] })
  const pkg = await openPackage(await readZip(await toSource(bytes, 1e9), c), c)
  const rel = pkg.rel.bind(pkg)
  // The first lookup parses the rels part (which checks the signal itself); the second is answered from the cache.
  const lookups = vi.spyOn(pkg, 'rel').mockImplementation((source, id) => {
    if (lookups.mock.calls.length === 2) controller.abort(reason)
    return rel(source, id)
  })
  await expect(readPptx(pkg, 'ppt/presentation.xml', new ResultBuilder('pptx', c.opts))).rejects.toBe(reason)
  expect(lookups).toHaveBeenCalledTimes(2)
})

describe('readSlide', () => {
  /**
   * Reads slide 1 of `spec` into a fresh builder: its state, the footers it saw, the finished result and whether it
   * threw StopReading.
   */
  async function readFirst(spec: PptxSpec, opts?: ExtractOptions) {
    const c = ctx(opts)
    const pkg = await openPackage(await readZip(await toSource(buildPptx(spec), 1e9), c), c)
    const out = new ResultBuilder('pptx', c.opts)
    const footers: Array<{ text: string; scope: HiddenScope | undefined; hidden: boolean }> = []
    const sink = {
      see: (text: string, scope: HiddenScope | undefined, hidden: boolean) => footers.push({ text, scope, hidden }),
    }
    const state: SlideState = { hidden: false, title: undefined, footers: sink, probeFound: false }
    let stopped = false
    try {
      await readSlide(
        pkg,
        'ppt/slides/slide1.xml',
        { slide: 1, include: c.opts.include, seen: new Set(), probed: new Set() },
        out,
        state,
      )
    } catch (err) {
      if (!(err instanceof StopReading)) throw err
      stopped = true
    }
    return { state, footers, result: out.finish({}), stopped }
  }

  it('collects normalized footer texts, hidden ones with their hidden shape, whatever include.hidden is', async () => {
    const shapes =
      shape.title('T') +
      shape.ph('ftr', 'Şirkete  özel') +
      shape.ph('ftr', ' ') +
      shape.ph('ftr', 'Gizli', { hidden: '1' }) +
      shape.textBox(['x'])
    const footers = [
      { text: 'Şirkete özel', scope: undefined, hidden: false },
      { text: 'Gizli', scope: expect.objectContaining({ text: false }), hidden: false },
    ]
    const visible = await readFirst({ slides: [{ shapes }] })
    expect(visible.stopped).toBe(false)
    expect(visible.state).toMatchObject({ hidden: false, title: 'T', probeFound: false })
    expect(visible.footers).toEqual(footers)
    // The slide reader does not count a hidden footer: the deck's reader does, once it knows the visible footers.
    expect([visible.result.text, visible.result.hidden.found]).toEqual(['T\n\nx', false])
    const all = await readFirst({ slides: [{ shapes }] }, { include: { hidden: true } })
    expect(all.footers).toEqual(footers)
  })

  it('reads no footer text when include.headersFooters is off', async () => {
    const shapes = shape.title('T') + shape.ph('ftr', 'Şirkete özel') + shape.ph('ftr', 'Gizli', { hidden: '1' })
    const off = await readFirst({ slides: [{ shapes }] }, { include: { headersFooters: false, hidden: true } })
    expect([off.footers, off.result.text, off.result.hidden.found]).toEqual([[], 'T', false])
  })

  it('reads an excluded hidden slide into a probe that stops at the first text', async () => {
    const { state, result, stopped } = await readFirst({
      slides: [{ shapes: `${shape.textBox([' '])}${shape.title('T')}<broken`, show: 'false' }],
    })
    // The probe stopped at 'T', before the malformed end of the part.
    expect(stopped).toBe(true)
    expect(state).toMatchObject({ hidden: true, title: undefined, probeFound: true })
    expect([result.blocks, result.hidden.found]).toEqual([[], false])
  })
})
