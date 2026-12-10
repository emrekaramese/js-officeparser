import fc from 'fast-check'
import { DocError } from '../../../src/api/errors.ts'
import { isSkippable } from '../../../src/core/part-policy.ts'
import { toSource } from '../../../src/io/source.ts'
import { readMetadata } from '../../../src/opc/core-props.ts'
import { openPackage } from '../../../src/opc/package.ts'
import { relsPartFor, resolveTarget } from '../../../src/opc/part-name.ts'
import { relKind } from '../../../src/opc/rels.ts'
import type { XmlHandler } from '../../../src/xml/parse.ts'
import { normalizeZipName, readZip } from '../../../src/zip/archive.ts'
import { ctx, enc } from '../../helpers/common.ts'
import { APP, CORE, CT_PPTX, PKG_RELS, PRES_EMPTY, zipOf, zipOfRaw } from '../../helpers/pptx.ts'
import { zip } from '../../helpers/zip.ts'

const RELS = (...rels: string[]) =>
  `<Relationships xmlns="http://schemas.openxmlformats.org/package/2006/relationships">${rels.join('')}</Relationships>`
const REL = (id: string, type: string, target: string, extra = '') =>
  `<Relationship Id="${id}" Type="${type}" Target="${target}"${extra}/>`
const T = 'http://schemas.openxmlformats.org/officeDocument/2006/relationships/'
const CORE_TYPE = 'http://schemas.openxmlformats.org/package/2006/relationships/metadata/core-properties'
const NO_EVENTS: XmlHandler = { start: () => {}, end: () => {}, text: () => {} }

const RESOLVE_CASES: [string, string, string][] = [
  ['ppt/slides/slide1.xml', '../media/a.png', 'ppt/media/a.png'],
  ['ppt/presentation.xml', 'slides/slide2.xml', 'ppt/slides/slide2.xml'],
  ['ppt/presentation.xml', '/ppt/slides/slide3.xml', 'ppt/slides/slide3.xml'],
  ['', 'ppt/presentation.xml', 'ppt/presentation.xml'],
  ['ppt/slides/slide1.xml', '../notesSlides/notes%201.xml', 'ppt/notesSlides/notes 1.xml'],
  ['ppt/slides/slide1.xml', '../media/%C3%A7.png', 'ppt/media/ç.png'],
  // bozuk kaçışlar: fırlatmaz, hedef olduğu gibi kalır
  ['ppt/presentation.xml', 'slides/s%ZZ.xml', 'ppt/slides/s%ZZ.xml'],
  ['ppt/presentation.xml', 's%E0%A4.xml', 'ppt/s%E0%A4.xml'],
  ['ppt/slides/slide1.xml', '../media/100%.png', 'ppt/media/100%.png'],
  ['ppt/presentation.xml', '%E0%A4%A', 'ppt/%E0%A4%A'],
  ['ppt/presentation.xml', '../../../x.xml', 'x.xml'],
]
const DOT_CASES: [string, string, string][] = [
  ['ppt/slides/slide1.xml', './../media/./b.png', 'ppt/media/b.png'],
  ['ppt/slides/slide1.xml', '..//media/c.png', 'ppt/media/c.png'],
  ['ppt/slides/slide1.xml', '/../../d.xml', 'd.xml'],
  ['ppt/presentation.xml', '%2E%2E/e.xml', 'e.xml'],
]
const BACKSLASH_CASES: [string, string, string][] = [
  ['ppt/slides/slide1.xml', '..\\media\\a.png', 'ppt/media/a.png'],
  ['', '/ppt%5Cslides%5Cslide1.xml', 'ppt/slides/slide1.xml'],
  ['ppt/presentation.xml', 'slides\\slide1.xml', 'ppt/slides/slide1.xml'],
  ['ppt/slides/slide1.xml', '..%5C..%5C..%5Cx.xml', 'x.xml'],
  ['ppt/slides/slide1.xml', '.\\..\\media\\.\\b.png', 'ppt/media/b.png'],
  // A written leading `\` is a leading `/`: the target is resolved from the root.
  ['ppt/presentation.xml', '\\ppt\\slides\\slide1.xml', 'ppt/slides/slide1.xml'],
  // An escaped separator never makes a target root-relative, but it still separates segments.
  ['ppt/presentation.xml', '%5Cslides%5Cslide1.xml', 'ppt/slides/slide1.xml'],
  ['ppt/presentation.xml', '%2Fslides%2Fslide1.xml', 'ppt/slides/slide1.xml'],
  // The source part is read the same way.
  ['ppt\\slides\\slide1.xml', '../media/a.png', 'ppt/media/a.png'],
  ['/ppt/slides/slide1.xml', 'a.png', 'ppt/slides/a.png'],
]
it.each(RESOLVE_CASES)('resolveTarget(%s, %s) = %s', (s, t, r) => expect(resolveTarget(s, t)).toBe(r))
it.each(DOT_CASES)('resolveTarget(%s, %s) = %s (dot and empty segments)', (s, t, r) =>
  expect(resolveTarget(s, t)).toBe(r),
)
it.each(BACKSLASH_CASES)('resolveTarget(%s, %s) = %s (backslash separators)', (s, t, r) =>
  expect(resolveTarget(s, t)).toBe(r),
)
it('resolveTarget gives canonical part names: normalizeZipName leaves them unchanged', () => {
  for (const [s, t] of [...RESOLVE_CASES, ...DOT_CASES, ...BACKSLASH_CASES]) {
    const r = resolveTarget(s, t)
    expect(normalizeZipName(r)).toBe(r)
  }
  const name = fc.string({
    unit: fc.constantFrom('/', '\\', '.', '%', '2', '5', 'C', 'E', 'F', 'a', 'ç'),
    maxLength: 24,
  })
  fc.assert(
    fc.property(name, name, (s, t) => {
      const r = resolveTarget(s, t)
      expect(normalizeZipName(r)).toBe(r)
      if (r !== '') for (const segment of r.split('/')) expect(['', '.', '..']).not.toContain(segment)
    }),
  )
})
it('relsPartFor', () => {
  expect(relsPartFor('ppt/slides/slide1.xml')).toBe('ppt/slides/_rels/slide1.xml.rels')
  expect(relsPartFor('')).toBe('_rels/.rels')
  expect(relsPartFor('ppt\\slides\\slide1.xml')).toBe('ppt/slides/_rels/slide1.xml.rels')
})
it('relKind uses the last path segment (Transitional, Strict, Microsoft)', () => {
  expect(relKind('http://schemas.openxmlformats.org/officeDocument/2006/relationships/slide')).toBe('slide')
  expect(relKind('http://purl.oclc.org/ooxml/officeDocument/relationships/officeDocument')).toBe('officeDocument')
  expect(relKind('http://schemas.microsoft.com/office/2007/relationships/diagramDrawing')).toBe('diagramDrawing')
})
it('reads rels, content types and metadata; missing rels are empty', async () => {
  const pkg = await openPackage(
    ...(await zipOf({
      '[Content_Types].xml': CT_PPTX,
      '_rels/.rels': PKG_RELS,
      'ppt/presentation.xml': PRES_EMPTY,
      'docProps/core.xml': CORE('Q4 Plan', 'Ayşe'),
      'docProps/app.xml': APP(12),
    })),
  )
  expect((await pkg.rels('')).find((r) => r.kind === 'officeDocument')?.target).toBe('ppt/presentation.xml')
  expect(await pkg.rels('ppt/slides/slide9.xml')).toEqual([])
  expect(pkg.contentType('ppt/presentation.xml')).toBe(
    'application/vnd.openxmlformats-officedocument.presentationml.presentation.main+xml',
  )
  expect(await readMetadata(pkg)).toEqual({
    title: 'Q4 Plan',
    author: 'Ayşe',
    application: 'Microsoft Office PowerPoint',
    slides: 12,
  })
})
it('broken metadata XML is silent and the other part is still read', async () => {
  const pkg = await openPackage(
    ...(await zipOf({ '_rels/.rels': PKG_RELS, 'docProps/core.xml': '<broken', 'docProps/app.xml': APP(3) })),
  )
  expect(await readMetadata(pkg)).toEqual({ application: 'Microsoft Office PowerPoint', slides: 3 })
  // Fields read before the part broke are dropped with it.
  const cut = await openPackage(
    ...(await zipOf({
      'docProps/core.xml': CORE('t', 'a').replace('</cp:coreProperties>', ''),
      'docProps/app.xml': APP(4),
    })),
  )
  expect(await readMetadata(cut)).toEqual({ application: 'Microsoft Office PowerPoint', slides: 4 })
})
it('security limits and structural zip errors in metadata are not swallowed', async () => {
  const deep = `<cp:coreProperties xmlns:cp="http://schemas.openxmlformats.org/package/2006/metadata/core-properties">${'<x>'.repeat(600)}${'</x>'.repeat(600)}</cp:coreProperties>`
  const a = await openPackage(...(await zipOf({ '_rels/.rels': PKG_RELS, 'docProps/core.xml': deep })))
  await expect(readMetadata(a)).rejects.toMatchObject({ code: 'LIMIT_EXCEEDED', limit: 'maxXmlDepth' })
  const [z, ctx] = await zipOfRaw([
    { name: '_rels/.rels', data: enc(PKG_RELS) },
    { name: 'docProps/core.xml', localName: 'docProps/evil.xml', data: enc(CORE('t', 'a')) },
  ])
  await expect(readMetadata(await openPackage(z, ctx))).rejects.toMatchObject({ code: 'CORRUPT', format: 'zip' })
})
it('[Content_Types].xml: broken is empty, limits are not swallowed', async () => {
  const p = await openPackage(...(await zipOf({ '[Content_Types].xml': '<broken', '_rels/.rels': PKG_RELS })))
  expect(p.contentType('ppt/presentation.xml')).toBeUndefined()
  const deep = `<Types xmlns="http://schemas.openxmlformats.org/package/2006/content-types">${'<x>'.repeat(600)}${'</x>'.repeat(600)}</Types>`
  await expect(openPackage(...(await zipOf({ '[Content_Types].xml': deep })))).rejects.toMatchObject({
    code: 'LIMIT_EXCEEDED',
    limit: 'maxXmlDepth',
  })
})
it('isSkippable', () => {
  expect(isSkippable(new DocError('CORRUPT', 'x', { part: 'a' }))).toBe(true)
  expect(isSkippable(new DocError('ENCRYPTED', 'x', { part: 'a' }))).toBe(true)
  expect(isSkippable(new DocError('CORRUPT', 'x', { part: 'a', format: 'zip' }))).toBe(false)
  expect(isSkippable(new DocError('LIMIT_EXCEEDED', 'x', { limit: 'maxXmlDepth' }))).toBe(false)
  expect(isSkippable(new Error('x'))).toBe(false)
})

it('resolves relationship targets against their source part; external targets stay as written', async () => {
  const pkg = await openPackage(
    ...(await zipOf({
      'ppt/slides/_rels/slide1.xml.rels': RELS(
        REL('rId1', `${T}image`, '../media/image1.png'),
        REL('rId2', `${T}hyperlink`, '../x/a%20b.html', ' TargetMode="External"'),
        REL('rId1', `${T}slideLayout`, '../slideLayouts/slideLayout1.xml'),
        '<Relationship Id="rId3" Target="../media/no-type.png"/>',
      ),
    })),
  )
  const rels = await pkg.rels('ppt/slides/slide1.xml')
  expect(rels).toEqual([
    { id: 'rId1', type: `${T}image`, kind: 'image', target: 'ppt/media/image1.png', external: false },
    { id: 'rId2', type: `${T}hyperlink`, kind: 'hyperlink', target: '../x/a%20b.html', external: true },
    {
      id: 'rId1',
      type: `${T}slideLayout`,
      kind: 'slideLayout',
      target: 'ppt/slideLayouts/slideLayout1.xml',
      external: false,
    },
  ])
  // Cached by part name, which is compared case-insensitively.
  expect(await pkg.rels('PPT/Slides/Slide1.xml')).toBe(rels)
  // The first of two relationships with one Id wins.
  expect((await pkg.rel('ppt/slides/slide1.xml', 'rId1'))?.kind).toBe('image')
  expect(await pkg.rel('ppt/slides/slide1.xml', 'rId9')).toBeUndefined()
  expect(await pkg.rel('ppt/slides/slide2.xml', 'rId1')).toBeUndefined()
})
it('targets written with backslashes find their part, its rels and its children', async () => {
  const pkg = await openPackage(
    ...(await zipOf({
      'ppt/_rels/presentation.xml.rels': RELS(REL('rId1', `${T}slide`, 'slides\\slide1.xml')),
      'ppt/slides/slide1.xml': '<a/>',
      'ppt/slides/_rels/slide1.xml.rels': RELS(REL('rId1', `${T}image`, '..\\media\\i.png')),
      'ppt/media/i.png': 'png',
    })),
  )
  const slide = (await pkg.rel('ppt/presentation.xml', 'rId1'))?.target
  expect(slide).toBe('ppt/slides/slide1.xml')
  const image = (await pkg.rel(slide ?? '', 'rId1'))?.target
  expect(image).toBe('ppt/media/i.png')
  expect(pkg.has(image ?? '')).toBe(true)
})
it('broken relationships are CORRUPT for their rels part; parsing a missing part is CORRUPT', async () => {
  const pkg = await openPackage(...(await zipOf({ 'ppt/slides/_rels/slide1.xml.rels': '<broken' })))
  const err = await pkg.rels('ppt/slides/slide1.xml').catch((e: unknown) => e)
  expect(err).toBeInstanceOf(DocError)
  expect(err).toMatchObject({ code: 'CORRUPT', part: 'ppt/slides/_rels/slide1.xml.rels' })
  expect(isSkippable(err)).toBe(true)
  // The failure is cached too.
  await expect(pkg.rel('ppt/slides/slide1.xml', 'rId1')).rejects.toBe(err)
  const missing = await pkg.parse('ppt/slides/slide2.xml', NO_EVENTS).catch((e: unknown) => e)
  expect(missing).toBeInstanceOf(DocError)
  expect(missing).toMatchObject({ code: 'CORRUPT', message: 'Part not found', part: 'ppt/slides/slide2.xml' })
  expect(isSkippable(missing)).toBe(true)
})
it('content types: overrides by normalized part name, defaults by extension', async () => {
  const ct =
    '<Types xmlns="http://schemas.openxmlformats.org/package/2006/content-types">' +
    '<Default Extension="XML" ContentType="application/xml"/>' +
    '<Override PartName="/PPT/Notes%201.xml" ContentType="n"/>' +
    '<Override PartName="/ppt/notes 1.xml" ContentType="second"/>' +
    '</Types>'
  const pkg = await openPackage(...(await zipOf({ '[Content_Types].xml': ct, 'ppt/a.xml': '<a/>' })))
  expect([...pkg.overrides]).toEqual([['ppt/notes 1.xml', 'n']])
  expect(pkg.contentType('ppt/Notes 1.xml')).toBe('n')
  expect(pkg.contentType('ppt/slides/slide1.Xml')).toBe('application/xml')
  expect(pkg.contentType('ppt/media/a.png')).toBeUndefined()
  expect(pkg.contentType('ppt/media/xml')).toBeUndefined()
  expect(pkg.has('PPT/A.xml')).toBe(true)
  expect(pkg.has('ppt/b.xml')).toBe(false)
  const none = await openPackage(...(await zipOf({ 'ppt/a.xml': '<a/>' })))
  expect(none.overrides.size).toBe(0)
  expect(none.contentType('ppt/a.xml')).toBeUndefined()
})
it('[Content_Types].xml that breaks after some overrides, or is encrypted, counts as empty', async () => {
  const cut = CT_PPTX.replace('</Types>', '')
  const p = await openPackage(...(await zipOf({ '[Content_Types].xml': cut })))
  expect(p.overrides.size).toBe(0)
  expect(p.contentType('ppt/presentation.xml')).toBeUndefined()
  expect(p.contentType('_rels/.rels')).toBeUndefined()
  const encrypted = await openPackage(
    ...(await zipOfRaw([{ name: '[Content_Types].xml', data: enc(CT_PPTX), flags: 1 }])),
  )
  expect(encrypted.overrides.size).toBe(0)
})
it('a structural zip error in [Content_Types].xml is not swallowed', async () => {
  // The local name has the central name's length, so only reading the entry finds the mismatch.
  const [z, c] = await zipOfRaw([{ name: '[Content_Types].xml', localName: '[Content_Evils].xml', data: enc(CT_PPTX) }])
  await expect(openPackage(z, c)).rejects.toMatchObject({ code: 'CORRUPT', format: 'zip' })
})
it('maps every metadata field; blank values and invalid counts are left out', async () => {
  const core =
    '<cp:coreProperties xmlns:cp="http://schemas.openxmlformats.org/package/2006/metadata/core-properties"' +
    ' xmlns:dc="http://purl.org/dc/elements/1.1/" xmlns:dcterms="http://purl.org/dc/terms/"' +
    ' xmlns:xsi="http://www.w3.org/2001/XMLSchema-instance">' +
    '<dc:title> T </dc:title><dc:subject>S</dc:subject><dc:creator>A</dc:creator><cp:keywords>k1; k2</cp:keywords>' +
    '<dc:description>D &amp; E</dc:description><cp:lastModifiedBy>M</cp:lastModifiedBy>' +
    '<dcterms:created xsi:type="dcterms:W3CDTF">2026-01-02T03:04:05Z</dcterms:created>' +
    '<dcterms:modified xsi:type="dcterms:W3CDTF">\n 2026-02-03T04:05:06Z </dcterms:modified>' +
    '<cp:category>C</cp:category><dc:title>second title</dc:title>' +
    '</cp:coreProperties>'
  const app =
    '<Properties xmlns="http://schemas.openxmlformats.org/officeDocument/2006/extended-properties">' +
    '<Application>  </Application><Pages>x</Pages><Words> 42 </Words><Slides>-1</Slides>' +
    '</Properties>'
  const pkg = await openPackage(...(await zipOf({ 'docProps/core.xml': core, 'docProps/app.xml': app })))
  expect(await readMetadata(pkg)).toEqual({
    title: 'T',
    subject: 'S',
    author: 'A',
    keywords: 'k1; k2',
    description: 'D & E',
    lastModifiedBy: 'M',
    created: '2026-01-02T03:04:05Z',
    modified: '2026-02-03T04:05:06Z',
    words: 42,
  })
  const counts = (v: string) =>
    `<Properties xmlns="http://schemas.openxmlformats.org/officeDocument/2006/extended-properties"><Pages>${v}</Pages></Properties>`
  for (const [v, expected] of [
    ['7', { pages: 7 }],
    ['+007', { pages: 7 }],
    ['1.5', {}],
    ['', {}],
    ['99999999999999999999', {}],
  ] as const)
    expect(await readMetadata(await openPackage(...(await zipOf({ 'docProps/app.xml': counts(v) }))))).toEqual(expected)
})
it('metadata falls back to docProps when the package rels lack it or are broken; Strict kinds are found', async () => {
  const none = await openPackage(...(await zipOf({ 'docProps/core.xml': CORE('a', 'b') })))
  expect(await readMetadata(none)).toEqual({ title: 'a', author: 'b' })
  const broken = await openPackage(...(await zipOf({ '_rels/.rels': '<broken', 'docProps/app.xml': APP(2) })))
  expect(await readMetadata(broken)).toEqual({ application: 'Microsoft Office PowerPoint', slides: 2 })
  const dangling = await openPackage(
    ...(await zipOf({ '_rels/.rels': RELS(REL('rId1', CORE_TYPE, 'gone.xml')), 'docProps/core.xml': CORE('c', 'd') })),
  )
  expect(await readMetadata(dangling)).toEqual({ title: 'c', author: 'd' })
  const strictApp = APP(5).replace(
    'http://schemas.openxmlformats.org/officeDocument/2006/extended-properties',
    'http://purl.oclc.org/ooxml/officeDocument/extendedProperties',
  )
  const strict = await openPackage(
    ...(await zipOf({
      '_rels/.rels': RELS(
        REL('rId1', 'http://purl.oclc.org/ooxml/officeDocument/relationships/extendedProperties', 'props/app.xml'),
        REL('rId2', CORE_TYPE, '/props/core.xml'),
      ),
      'props/app.xml': strictApp,
      'props/core.xml': CORE('s', 'c'),
      'docProps/app.xml': APP(9),
      'docProps/core.xml': CORE('wrong', 'wrong'),
    })),
  )
  expect(await readMetadata(strict)).toEqual({
    title: 's',
    author: 'c',
    application: 'Microsoft Office PowerPoint',
    slides: 5,
  })
})
it('a package rels error that is not skippable is not swallowed by readMetadata', async () => {
  const deep = RELS(`${'<x>'.repeat(600)}${'</x>'.repeat(600)}`)
  const pkg = await openPackage(...(await zipOf({ '_rels/.rels': deep, 'docProps/app.xml': APP(1) })))
  await expect(readMetadata(pkg)).rejects.toMatchObject({ code: 'LIMIT_EXCEEDED', limit: 'maxXmlDepth' })
})
it('aborts pass through openPackage and readMetadata', async () => {
  const files = { '[Content_Types].xml': CT_PPTX, '_rels/.rels': PKG_RELS, 'docProps/core.xml': CORE('t', 'a') }
  const reason = new Error('stop')
  const open = async () => {
    const controller = new AbortController()
    const c = ctx({ signal: controller.signal })
    return { controller, zip: await readZip(await toSource(zip(files), 1e9), c), c }
  }
  const first = await open()
  first.controller.abort(reason)
  await expect(openPackage(first.zip, first.c)).rejects.toBe(reason)
  const second = await open()
  const pkg = await openPackage(second.zip, second.c)
  second.controller.abort(reason)
  await expect(readMetadata(pkg)).rejects.toBe(reason)
})
