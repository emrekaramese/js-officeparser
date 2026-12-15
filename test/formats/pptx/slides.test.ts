import { inflateSync } from 'fflate'
import type { ExtractOptions } from '../../../src/api/types.ts'
import { ByteBudget } from '../../../src/core/budget.ts'
import { ResultBuilder, StopReading } from '../../../src/core/result.ts'
import { opcReader } from '../../../src/core/run.ts'
import { readPptx } from '../../../src/formats/pptx/read.ts'
import { type HiddenScope, readSlide, type SlideState } from '../../../src/formats/pptx/slide.ts'
import { toSource } from '../../../src/io/source.ts'
import { openPackage } from '../../../src/opc/package.ts'
import { readZip } from '../../../src/zip/archive.ts'
import { asSuccess, ctx } from '../../helpers/common.ts'
import {
  buildFiles,
  buildPptx,
  type PptxSpec,
  PRES_EMPTY,
  REL,
  shape,
  slideXml,
  smartArtDeck,
} from '../../helpers/pptx.ts'
import { crc32, type RawEntry, rawZip } from '../../helpers/raw-zip.ts'
import { extractWith, readDeck } from '../../helpers/read.ts'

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
    ['Satış 2026', []],
    ['x', ['Satış 2026']],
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
describe('the slide list (p:sldIdLst)', () => {
  const RELS_PART = 'ppt/_rels/presentation.xml.rels'
  const skipped = (reason: string) => `The part could not be read and was skipped: ${reason}`
  /**
   * `spec` with a `p:sldIdLst` of one `p:sldId` per item of `ids` instead of the generated one: its `r:id`, or none for
   * null. The generated presentation relationships stay: rId1… for the slides of `spec.order`, then the master's.
   */
  const listing = (spec: PptxSpec, ids: ReadonlyArray<string | null>): PptxSpec => {
    const items = ids.map((id, k) => `<p:sldId id="${256 + k}"${id === null ? '' : ` r:id="${id}"`}/>`)
    const presentation = PRES_EMPTY.replace('<p:sldIdLst/>', `<p:sldIdLst>${items.join('')}</p:sldIdLst>`)
    return { ...spec, extra: { ...spec.extra, 'ppt/presentation.xml': presentation } }
  }
  /** More entries than are held while the list is parsed (1,024): such a list is parsed again. */
  const LONG = 5000
  /**
   * Reads `spec` listing `ids`, and again with LONG entries `pad` after them, which must change nothing (a slide named
   * before, or '' after an entry that leads nowhere); both must give the same result, which is returned.
   */
  const readListing = async (spec: PptxSpec, ids: ReadonlyArray<string | null>, pad: string, opts?: ExtractOptions) => {
    const r = asSuccess(await read(listing(spec, ids), opts))
    expect(await read(listing(spec, [...ids, ...Array<string>(LONG).fill(pad)]), opts)).toEqual(r)
    return r
  }
  /** Opens `spec` as a package, with a fresh context of `opts`. */
  const open = async (spec: PptxSpec, opts?: ExtractOptions) => {
    const c = ctx(opts)
    return openPackage(await readZip(await toSource(buildPptx(spec), 1e9), c), c)
  }

  it('numbers each slide by its position in the list, the entries that lead nowhere counted', async () => {
    // rId1 and rId2 name slides 1 and 2, rId3 slide 3 as an external target, rId4 the master; rIdX names nothing.
    const spec: PptxSpec = {
      slides: [{ shapes: shape.title('A') }, { shapes: shape.title('B') }, { shapes: '', presRel: { external: true } }],
    }
    const r = await readListing(spec, ['', null, 'rIdX', 'rId4', 'rId3', 'rId2', 'rId1'], 'rId2')
    expect([r.status, r.text]).toEqual(['partial', 'B\n\nA'])
    expect(r.blocks.map((b) => b.source)).toMatchObject([{ slide: 6 }, { slide: 7 }])
    expect(r.warnings).toEqual([
      { code: 'PART_SKIPPED', part: RELS_PART, message: skipped('A slide id has no relationship id') },
    ])
  })
  it('warns once, for the first entry that leads nowhere, in its place among the warnings of the slides', async () => {
    const spec: PptxSpec = {
      slides: [{ shapes: shape.title('A') }, { shapes: shape.title('B') }, { shapes: shape.title('C') }],
      omit: ['ppt/slides/slide1.xml', 'ppt/slides/slide2.xml'],
    }
    const r = await readListing(spec, ['rId1', 'rIdX', '', 'rId3', 'rId2'], '')
    expect([r.status, r.text]).toEqual(['partial', 'C'])
    expect(r.blocks.map((b) => b.source)).toMatchObject([{ slide: 4 }])
    expect(r.warnings.map((w) => [w.part, w.message])).toEqual([
      ['ppt/slides/slide1.xml', skipped('Part not found')],
      [RELS_PART, skipped('Relationship rIdX not found or not a slide')],
      ['ppt/slides/slide2.xml', skipped('Part not found')],
    ])
  })
  it('gives no warning for an entry that leads nowhere once the output has stopped before it', async () => {
    const spec: PptxSpec = {
      slides: [{ shapes: shape.title('A') + shape.textBox(['b']) }, { shapes: shape.title('C') }],
    }
    const ids = ['rId1', 'rIdX', 'rId2']
    const cut = await readListing(spec, ids, 'rId1', { limits: { maxBlocks: 1 } })
    expect([cut.status, cut.text, cut.warnings.map((w) => w.code)]).toEqual(['partial', 'A', ['OUTPUT_TRUNCATED']])
    // Slide 1's two blocks fit: the output stops at slide 3's, after the warning.
    const later = await readListing(spec, ids, 'rId1', { limits: { maxBlocks: 2 } })
    expect([later.text, later.warnings.map((w) => [w.code, w.part])]).toEqual([
      'A\n\nb',
      [
        ['PART_SKIPPED', RELS_PART],
        ['OUTPUT_TRUNCATED', undefined],
      ],
    ])
  })
  it('reads a slide part named by several entries once, at the first of them', async () => {
    // rId1 and rId3 name slide 1, rId2 slide 2 (order [0, 1, 0]); rId4 is the master's.
    const spec: PptxSpec = { slides: [{ shapes: shape.title('A') }, { shapes: shape.title('B') }], order: [0, 1, 0] }
    const r = await readListing(spec, ['rId3', 'rId2', 'rId1', 'rId3', 'rId2'], 'rId1')
    expect([r.status, r.text, r.warnings]).toEqual(['ok', 'A\n\nB', []])
    expect(r.blocks.map((b) => b.source)).toMatchObject([{ slide: 1 }, { slide: 2 }])
    // One that cannot be read is not tried again either.
    const missing = await readListing({ ...spec, omit: ['ppt/slides/slide1.xml'] }, ['rId1', 'rId2', 'rId3'], 'rId1')
    expect([missing.text, missing.warnings.map((w) => w.part)]).toEqual(['B', ['ppt/slides/slide1.xml']])
  })
  it('of a relationship Id written twice, follows the first; the Id "" names no slide', async () => {
    const rel = (id: string, type: string, target: string, external = false) =>
      `<Relationship Id="${id}" Type="${type}" Target="${target}"${external ? ' TargetMode="External"' : ''}/>`
    const rels =
      '<Relationships xmlns="http://schemas.openxmlformats.org/package/2006/relationships">' +
      rel('rId1', REL.slide, 'slides/slide1.xml', true) +
      rel('rId1', REL.slide, 'slides/slide1.xml') +
      rel('rId2', REL.slideLayout, 'slideLayouts/slideLayout1.xml') +
      rel('rId2', REL.slide, 'slides/slide2.xml') +
      rel('rId3', REL.slide, 'slides/slide3.xml') +
      rel('rId3', REL.slideLayout, 'slideLayouts/slideLayout1.xml') +
      rel('', REL.slide, 'slides/slide2.xml') +
      '</Relationships>'
    const spec: PptxSpec = {
      slides: [{ shapes: shape.title('A') }, { shapes: shape.title('B') }, { shapes: shape.title('C') }],
      extra: { [RELS_PART]: rels },
    }
    // rId1's first relationship is external and rId2's a layout: they lead nowhere; the first of them warns.
    const r = await readListing(spec, ['rId1', 'rId2', 'rId3', ''], '')
    expect(r.text).toBe('C')
    expect(r.blocks.map((b) => b.source)).toMatchObject([{ slide: 3 }])
    expect(r.warnings.map((w) => w.message)).toEqual([skipped('Relationship rId1 not found or not a slide')])
  })
  it('does not read as a slide a part read before as notes', async () => {
    // Slide 1's notes relationship names slide 2's part: read as notes (and skipped, its root being p:sld), it is not
    // read again when the list names it.
    const notes = { id: 'rId9', type: REL.notesSlide, target: 'slide2.xml' }
    const spec: PptxSpec = { slides: [{ shapes: shape.title('A'), rels: [notes] }, { shapes: shape.title('B') }] }
    const r = await readListing(spec, ['rId1', 'rId2'], 'rId1', { include: { notes: true } })
    expect([r.text, r.warnings.map((w) => [w.part, w.message])]).toEqual([
      'A',
      [['ppt/slides/slide2.xml', skipped('Unexpected root element <p:sld>')]],
    ])
  })
  it('without a presentation rels part, any entry is CORRUPT, even one without an r:id; an empty list is not', async () => {
    const spec: PptxSpec = { slides: [{ shapes: shape.title('A') }], omit: [RELS_PART] }
    const corrupt = { code: 'CORRUPT', part: RELS_PART, message: 'The presentation has no relationships part' }
    for (const ids of [[null], [''], ['rIdX'], ['rId1'], Array<null>(LONG).fill(null)])
      expect(await read(listing(spec, ids))).toMatchObject({ status: 'error', error: corrupt })
    const none = asSuccess(await read(listing(spec, [])))
    expect([none.status, none.warnings]).toEqual(['empty', []])
  })
  it('reads the presentation rels part after the list, and only for an entry with an r:id', async () => {
    const spec: PptxSpec = { slides: [{ shapes: shape.title('A') }], extra: { [RELS_PART]: '<broken' } }
    // A broken rels part fails the deck only when an id is looked up in it.
    const idless = asSuccess(await read(listing(spec, [null, ''])))
    expect([idless.status, idless.warnings.map((w) => w.message)]).toEqual([
      'partial',
      [skipped('A slide id has no relationship id')],
    ])
    expect(await read(listing(spec, ['', 'rId1']))).toMatchObject({ status: 'error', error: { part: RELS_PART } })
    // The list is parsed first: a wrong root fails the deck, whether the rels part is broken or missing.
    const root = PRES_EMPTY.replaceAll('p:presentation', 'p:notesMaster')
    const error = { code: 'CORRUPT', part: 'ppt/presentation.xml', message: 'Unexpected root element <p:notesMaster>' }
    for (const deck of [spec, { slides: spec.slides, omit: [RELS_PART] }])
      expect(await read({ ...deck, extra: { ...deck.extra, 'ppt/presentation.xml': root } })).toMatchObject({ error })
  })
  it('holds the ids of up to 1,024 entries and 65,536 characters; past that parses the list again, charged once', async () => {
    /** Reads a deck listing `ids` after slide 1: its text, and how often the presentation part was parsed. */
    const reading = async (ids: string[]) => {
      const pkg = await open(listing({ slides: [{ shapes: shape.title('A') }] }, ['rId1', ...ids]))
      const size = pkg.zip.get('ppt/presentation.xml')?.uncompressedSize
      const charge = vi.spyOn(ByteBudget.prototype, 'charge')
      const out = new ResultBuilder('pptx', pkg.ctx.opts)
      // Each parse charges a budget; the second one a budget of its own, which counts toward no limit.
      const calls: Array<{ delta: number; budget: unknown }> = []
      try {
        await readPptx(pkg, 'ppt/presentation.xml', out)
      } finally {
        const { mock } = charge
        mock.calls.forEach(([part, , delta], i) => {
          if (part === 'ppt/presentation.xml') calls.push({ delta, budget: mock.contexts[i] })
        })
        charge.mockRestore()
      }
      const budgets = new Set(calls.map((call) => call.budget))
      const charged = calls.filter((call) => call.budget === pkg.ctx.bytes).reduce((n, call) => n + call.delta, 0)
      expect(charged).toBe(size)
      return { text: out.finish({}).text, parses: budgets.size }
    }
    expect(await reading(Array<string>(1023).fill('rId1'))).toEqual({ text: 'A', parses: 1 })
    expect(await reading(Array<string>(1024).fill('rId1'))).toEqual({ text: 'A', parses: 2 })
    // rId1 (4 characters) and one more id: 65,536 characters in all, then 65,537.
    expect(await reading(['x'.repeat(65_532)])).toEqual({ text: 'A', parses: 1 })
    expect(await reading(['x'.repeat(65_533)])).toEqual({ text: 'A', parses: 2 })
  })
  it('calls an inflateRaw option with the same arguments when it parses the list again', async () => {
    const spec = listing({ slides: [{ shapes: shape.title('A') }] }, ['rId1', ...Array<string>(LONG).fill('rId1')])
    const size = new TextEncoder().encode(spec.extra?.['ppt/presentation.xml'] as string).length
    const inflateRaw = vi.fn((c: Uint8Array, n: number, _max: number) => inflateSync(c, { out: new Uint8Array(n + 1) }))
    // Below maxEntryBytes, what is left of maxTotalBytes is the maxBytes of each call.
    const r = asSuccess(await read(spec, { inflateRaw, limits: { maxTotalBytes: 10_000_000 } }))
    expect(r.text).toBe('A')
    const calls = inflateRaw.mock.calls.filter(([, n]) => n === size).map(([, n, max]) => [n, max])
    expect(calls).toHaveLength(2)
    expect(calls[1]).toEqual(calls[0])
    expect(calls[0]?.[1]).toBeLessThan(10_000_000)
  })
  it('reads the list again as it first did with an inflateRaw option that uses maxBytes', async () => {
    // The presentation's deflate data holds 10 spaces past its declared size, and exactly that size is left of
    // maxTotalBytes: a hook that decompresses at most maxBytes cuts the spaces off, on both parses alike.
    const inflateRaw = (c: Uint8Array, n: number, max: number) =>
      inflateSync(c, { out: new Uint8Array(Math.min(max, n + 1)) })
    const encoder = new TextEncoder()
    const files = buildFiles(listing({ slides: [] }, Array<null>(2000).fill(null)))
    const presentation = encoder.encode(files['ppt/presentation.xml'] as string)
    const bytes = rawZip(
      Object.entries(files).map(([name, content]): RawEntry => {
        const data = typeof content === 'string' ? encoder.encode(content) : content
        if (name !== 'ppt/presentation.xml') return { name, data, method: 8 }
        const padded = encoder.encode(`${files[name] as string}${' '.repeat(10)}`)
        // The CRC-32 is that of what both hooks give: the declared size, without the spaces.
        return { name, data: padded, method: 8, declaredSize: data.length, crc: crc32(data) }
      }),
    )
    // What is charged before the presentation, measured with a hook that cuts each part to its declared size.
    const charge = vi.spyOn(ByteBudget.prototype, 'charge')
    let before = 0
    try {
      const exact = (c: Uint8Array, n: number) => inflateSync(c, { out: new Uint8Array(n) })
      await extractWith({ pptx: opcReader(readPptx) }, bytes, { inflateRaw: exact })
      const first = charge.mock.calls.findIndex(([part]) => part === 'ppt/presentation.xml')
      for (const [, , delta] of charge.mock.calls.slice(0, first)) before += delta
    } finally {
      charge.mockRestore()
    }
    const r = await extractWith({ pptx: opcReader(readPptx) }, bytes, {
      inflateRaw,
      limits: { maxTotalBytes: before + presentation.length },
    })
    expect(r).toMatchObject({
      status: 'partial',
      warnings: [{ code: 'PART_SKIPPED', message: skipped('A slide id has no relationship id') }],
    })
  })
  it('checks the signal as a long list is parsed: an abort there stops the reading before the relationships', async () => {
    const controller = new AbortController()
    const reason = new Error('stop')
    const pkg = await open(listing({ slides: [] }, Array<string>(100_000).fill('rIdX')), { signal: controller.signal })
    const rels = vi.spyOn(pkg, 'rels')
    // The parser calls it every 64K tokens; the list has 100k elements.
    vi.spyOn(pkg.ctx.scheduler, 'check').mockImplementationOnce(() => controller.abort(reason))
    await expect(readPptx(pkg, 'ppt/presentation.xml', new ResultBuilder('pptx', pkg.ctx.opts))).rejects.toBe(reason)
    expect(rels).not.toHaveBeenCalled()
  })
  it('checks the signal as a long list is parsed again: an abort there rejects as in the first parse', async () => {
    const controller = new AbortController()
    const reason = new Error('stop')
    const pkg = await open(listing({ slides: [] }, Array<string>(100_000).fill('rIdX')), { signal: controller.signal })
    // The relationships are read between the two parses: from then on, the parser's next check aborts.
    const rels = pkg.rels.bind(pkg)
    let between = false
    vi.spyOn(pkg, 'rels').mockImplementation(async (part) => {
      const list = await rels(part)
      between = true
      return list
    })
    const { scheduler } = pkg.ctx
    const check = scheduler.check.bind(scheduler)
    const checks = vi.spyOn(scheduler, 'check').mockImplementation(() => {
      if (between) controller.abort(reason)
      check()
    })
    await expect(readPptx(pkg, 'ppt/presentation.xml', new ResultBuilder('pptx', pkg.ctx.opts))).rejects.toBe(reason)
    expect(between).toBe(true)
    expect(controller.signal.aborted).toBe(true)
    expect(checks).toHaveBeenCalled()
  })
  it('checks the signal between the slides of the list, even after an entry that reads no part', async () => {
    const controller = new AbortController()
    const reason = new Error('stop')
    const layout = { type: REL.slideLayout, target: 'slideLayouts/slideLayout1.xml' }
    const spec: PptxSpec = { slides: [{ shapes: '', presRel: layout }, { shapes: shape.title('B') }] }
    const pkg = await open(spec, { signal: controller.signal })
    const parse = vi.spyOn(pkg, 'parse')
    const out = new ResultBuilder('pptx', pkg.ctx.opts)
    // The first entry names the layout: it warns, and the slide after it is never read.
    vi.spyOn(out, 'skipPart').mockImplementation(() => controller.abort(reason))
    await expect(readPptx(pkg, 'ppt/presentation.xml', out)).rejects.toBe(reason)
    expect(parse.mock.calls.map(([part]) => part)).toEqual(['ppt/presentation.xml'])
  })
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

it('a deck of pictures only is partial and counts the pictures of each slide', async () => {
  const r = asSuccess(
    await read({ slides: [{ shapes: shape.picture() + shape.picture() }, { shapes: shape.picture() }] }),
  )
  expect([r.status, r.text, r.warnings.map((x) => [x.code, x.kind, x.part, x.count])]).toEqual([
    'partial',
    '',
    [
      ['UNSUPPORTED_CONTENT', 'image', 'ppt/slides/slide1.xml', 2],
      ['UNSUPPORTED_CONTENT', 'image', 'ppt/slides/slide2.xml', 1],
    ],
  ])
  const titled = asSuccess(await read({ slides: [{ shapes: shape.title('Başlık') + shape.picture() }] }))
  expect([titled.status, titled.warnings]).toEqual(['ok', []])
  const inHiddenGroup = asSuccess(await read({ slides: [{ shapes: shape.group(shape.picture(), { hidden: '1' }) }] }))
  expect([inHiddenGroup.status, inHiddenGroup.warnings]).toEqual(['empty', []])
})
