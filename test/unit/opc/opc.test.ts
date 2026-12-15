import fc from 'fast-check'
import { DocError, InputReadError } from '../../../src/api/errors.ts'
import type { Ctx } from '../../../src/core/context.ts'
import { isSkippable } from '../../../src/core/part-policy.ts'
import { type ByteSource, toSource } from '../../../src/io/source.ts'
import { readMetadata } from '../../../src/opc/core-props.ts'
import { openPackage } from '../../../src/opc/package.ts'
import { partKey, relsPartFor, resolveTarget, resolveTargetUndecoded } from '../../../src/opc/part-name.ts'
import { Rels, relKind } from '../../../src/opc/rels.ts'
import type { XmlHandler } from '../../../src/xml/parse.ts'
import { normalizeZipName, readZip, type ZipArchive } from '../../../src/zip/archive.ts'
import { ctFor, ctx, enc } from '../../helpers/common.ts'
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
  ['ppt/presentation.xml', 'slides\\slide1.xml', 'ppt/slides/slide1.xml'],
  ['ppt/slides/slide1.xml', '.\\..\\media\\.\\b.png', 'ppt/media/b.png'],
  // A written leading `\` is a leading `/`: the target is resolved from the root.
  ['ppt/presentation.xml', '\\ppt\\slides\\slide1.xml', 'ppt/slides/slide1.xml'],
  // The source part is read the same way.
  ['ppt\\slides\\slide1.xml', '../media/a.png', 'ppt/media/a.png'],
  ['/ppt/slides/slide1.xml', 'a.png', 'ppt/slides/a.png'],
]
/**
 * Escapes are decoded per segment, after the split on `/` and `\`. A segment that decodes to a separator keeps its
 * spelling as written (OPC forbids escaped separators), so `%2F` and `%5C` neither split nor make a target
 * root-relative; a segment with a malformed escape keeps its spelling while the others are still decoded.
 */
const SEGMENT_CASES: [string, string, string][] = [
  ['ppt/presentation.xml', 'a%2F..%2F..%2Fb.xml', 'ppt/a%2F..%2F..%2Fb.xml'],
  ['ppt/presentation.xml', '%2Fppt/slides/s.xml', 'ppt/%2Fppt/slides/s.xml'],
  ['ppt/presentation.xml', 'notes%201.xml', 'ppt/notes 1.xml'],
  ['ppt/slides/s.xml', '%2E%2E/x.xml', 'ppt/x.xml'],
  ['', '/ppt%5Cslides%5Cslide1.xml', 'ppt%5Cslides%5Cslide1.xml'],
  ['ppt/slides/slide1.xml', '..%5C..%5C..%5Cx.xml', 'ppt/slides/..%5C..%5C..%5Cx.xml'],
  ['ppt/presentation.xml', '%5Cslides%5Cslide1.xml', 'ppt/%5Cslides%5Cslide1.xml'],
  ['ppt/presentation.xml', '%2Fslides%2Fslide1.xml', 'ppt/%2Fslides%2Fslide1.xml'],
  ['ppt/presentation.xml', '%2e%2E%5Cx.xml', 'ppt/%2e%2E%5Cx.xml'],
  ['ppt/presentation.xml', 'notes%201/s%ZZ.xml', 'ppt/notes 1/s%ZZ.xml'],
  ['ppt/presentation.xml', 's%E0%A4/%C3%A7.png', 'ppt/s%E0%A4/ç.png'],
]
it.each(RESOLVE_CASES)('resolveTarget(%s, %s) = %s', (s, t, r) => expect(resolveTarget(s, t)).toBe(r))
it.each(SEGMENT_CASES)('resolveTarget(%s, %s) = %s (escapes decoded per segment)', (s, t, r) =>
  expect(resolveTarget(s, t)).toBe(r),
)
it('a target written with `\\` resolves like its `/` form', () => {
  for (const [s, t] of [
    ['ppt/presentation.xml', 'slides\\slide1.xml'],
    ['ppt/slides/slide1.xml', '..\\media\\i.png'],
  ] as const) {
    expect(resolveTarget(s, t)).toBe(resolveTarget(s, t.replaceAll('\\', '/')))
  }
  expect(resolveTarget('ppt/slides/slide1.xml', '..\\media\\i.png')).toBe('ppt/media/i.png')
})
it('resolveTargetUndecoded keeps every escape as written', () => {
  expect(resolveTargetUndecoded('ppt/presentation.xml', 'notes%201.xml')).toBe('ppt/notes%201.xml')
  expect(resolveTargetUndecoded('ppt/slides/s.xml', '%2E%2E/x.xml')).toBe('ppt/slides/%2E%2E/x.xml')
  expect(resolveTargetUndecoded('ppt/slides/s.xml', '..\\media\\i.png')).toBe('ppt/media/i.png')
  expect(resolveTargetUndecoded('', '/ppt/notes%201.xml')).toBe('ppt/notes%201.xml')
})
it('partKey is one key for every spelling of a part name', () => {
  expect(partKey('PPT\\Slides\\Slide1.XML')).toBe(partKey('/ppt/slides/slide1.xml'))
  expect(partKey('/ppt/slides/slide1.xml')).toBe('ppt/slides/slide1.xml')
})
it.each(DOT_CASES)('resolveTarget(%s, %s) = %s (dot and empty segments)', (s, t, r) =>
  expect(resolveTarget(s, t)).toBe(r),
)
it.each(BACKSLASH_CASES)('resolveTarget(%s, %s) = %s (backslash separators)', (s, t, r) =>
  expect(resolveTarget(s, t)).toBe(r),
)
it('resolveTarget gives canonical part names: normalizeZipName leaves them unchanged', () => {
  for (const [s, t] of [...RESOLVE_CASES, ...DOT_CASES, ...BACKSLASH_CASES, ...SEGMENT_CASES]) {
    for (const r of [resolveTarget(s, t), resolveTargetUndecoded(s, t)]) expect(normalizeZipName(r)).toBe(r)
  }
  const name = fc.string({
    unit: fc.constantFrom('/', '\\', '.', '%', '2', '5', 'C', 'E', 'F', 'a', 'ç'),
    maxLength: 24,
  })
  fc.assert(
    fc.property(name, name, (s, t) => {
      for (const r of [resolveTarget(s, t), resolveTargetUndecoded(s, t)]) {
        expect(normalizeZipName(r)).toBe(r)
        if (r !== '') for (const segment of r.split('/')) expect(['', '.', '..']).not.toContain(segment)
      }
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
it('does not count leading whitespace towards the metadata field cap (D14)', async () => {
  const core =
    '<cp:coreProperties xmlns:cp="http://schemas.openxmlformats.org/package/2006/metadata/core-properties"' +
    ' xmlns:dc="http://purl.org/dc/elements/1.1/">' +
    `<dc:title>${' '.repeat(70_000)}Başlık</dc:title>` +
    `<dc:subject>${'\n'.repeat(70_000)}${'s'.repeat(65_536)}x</dc:subject>` +
    '</cp:coreProperties>'
  const metadata = await readMetadata(await openPackage(...(await zipOf({ 'docProps/core.xml': core }))))
  expect(metadata.title).toBe('Başlık')
  expect(metadata.subject === 's'.repeat(65_536)).toBe(true)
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
  expect((await pkg.rels('')).first('officeDocument')?.target).toBe('ppt/presentation.xml')
  expect(await pkg.rels('ppt/slides/slide9.xml')).toBe(Rels.EMPTY)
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
it('keeps at most maxEntries Override and Default elements of [Content_Types].xml', async () => {
  const defaults = Array.from({ length: 50 }, (_, i) => `<Default Extension="e${i}" ContentType="d${i}"/>`).join('')
  const overrides = Array.from({ length: 50 }, (_, i) => `<Override PartName="/p/${i}.xml" ContentType="t${i}"/>`).join(
    '',
  )
  const ct = `<Types xmlns="http://schemas.openxmlformats.org/package/2006/content-types">${defaults}${overrides}</Types>`
  const c = ctx({ limits: { maxEntries: 4 } })
  const pkg = await openPackage(
    await readZip(await toSource(zip({ '[Content_Types].xml': ct, 'p/0.xml': '<a/>' }), 1e9), c),
    c,
  )
  expect([...pkg.overrides]).toEqual([
    ['p/0.xml', 't0'],
    ['p/1.xml', 't1'],
    ['p/2.xml', 't2'],
    ['p/3.xml', 't3'],
  ])
  expect([pkg.contentType('x/a.e3'), pkg.contentType('x/a.e4')]).toEqual(['d3', undefined])
})
it('isSkippable', () => {
  expect(isSkippable(new DocError('CORRUPT', 'x', { part: 'a' }))).toBe(true)
  expect(isSkippable(new DocError('ENCRYPTED', 'x', { part: 'a' }))).toBe(true)
  expect(isSkippable(new DocError('CORRUPT', 'x', { part: 'a', format: 'zip' }))).toBe(false)
  expect(isSkippable(new DocError('LIMIT_EXCEEDED', 'x', { limit: 'maxXmlDepth' }))).toBe(false)
  expect(isSkippable(new Error('x'))).toBe(false)
})

it('keeps the followed relationships, targets resolved against their source part; the others only hide their Id', async () => {
  const STRICT = 'http://purl.oclc.org/ooxml/officeDocument/relationships/'
  const pkg = await openPackage(
    ...(await zipOf({
      'ppt/slides/_rels/slide1.xml.rels': RELS(
        REL('rId1', `${T}notesSlide`, '../notesSlides/notesSlide1.xml'),
        REL('rId2', `${T}diagramData`, '../x/a%20b.xml', ' TargetMode="External"'),
        REL('rId1', `${T}diagramData`, '../diagrams/data1.xml'),
        REL('rId4', `${T}image`, '../media/image1.png'),
        '<Relationship Id="rId3" Target="../media/no-type.png"/>',
        '<Relationship Id="rId5" Type="x/diagramData"/>',
        REL('rId2', `${T}diagramData`, 'data2.xml'),
        REL('rId4', `${STRICT}diagramDrawing`, '/ppt/diagrams/drawing1.xml'),
        REL('', `${STRICT}extendedProperties`, '../../docProps/app.xml'),
        REL('rId6', 'diagramData', 'data3.xml'),
      ),
    })),
  )
  const rels = await pkg.rels('ppt/slides/slide1.xml')
  // Of the relationships with a Type and a Target, the internal ones of a followed kind, in document order.
  expect(rels.length).toBe(8)
  expect([...rels.of('notesSlide', 'diagramData', 'diagramDrawing', 'extendedProperties')]).toEqual([
    { id: 'rId1', kind: 'notesSlide', target: 'ppt/notesSlides/notesSlide1.xml' },
    { id: 'rId1', kind: 'diagramData', target: 'ppt/diagrams/data1.xml' },
    { id: 'rId2', kind: 'diagramData', target: 'ppt/slides/data2.xml' },
    { id: 'rId4', kind: 'diagramDrawing', target: 'ppt/diagrams/drawing1.xml' },
    { id: '', kind: 'extendedProperties', target: 'docProps/app.xml' },
    { id: 'rId6', kind: 'diagramData', target: 'ppt/slides/data3.xml' },
  ])
  expect([...rels.of('diagramDrawing')].map((r) => r.id)).toEqual(['rId4'])
  expect(rels.first('diagramData')?.id).toBe('rId1')
  expect(rels.first('slide')).toBeUndefined()
  // Cached by part name, which is compared case-insensitively.
  expect(await pkg.rels('PPT/Slides/Slide1.xml')).toBe(rels)
  // A lookup by Id finds the first relationship with the Id, if it is followed: an external one, or one of a kind not
  // followed, hides the later ones.
  expect(rels.get('rId1')).toEqual({ id: 'rId1', kind: 'notesSlide', target: 'ppt/notesSlides/notesSlide1.xml' })
  expect([rels.get('rId2'), rels.get('rId4'), rels.get('rId3'), rels.get('rId9')]).toEqual([
    undefined,
    undefined,
    undefined,
    undefined,
  ])
  expect([rels.indexOf('rId1'), rels.indexOf('rId2'), rels.indexOf('rId6'), rels.indexOf('RID6')]).toEqual([
    0, -1, 7, -1,
  ])
  expect(rels.get('')?.kind).toBe('extendedProperties')
  expect([rels.kindAt(0), rels.kindAt(1), rels.kindAt(3), rels.kindAt(-1), rels.kindAt(8)]).toEqual([
    'notesSlide',
    undefined,
    undefined,
    undefined,
    undefined,
  ])
  // Every relationship keeps its Id; only a followed one has a target.
  expect([rels.idAt(1), rels.idAt(3), rels.idAt(5), rels.idAt(6)]).toEqual(['rId2', 'rId4', 'rId4', ''])
  expect(rels.targetAt(5)).toBe('ppt/diagrams/drawing1.xml')
  for (const index of [1, 3, -1, 8]) expect(() => rels.targetAt(index)).toThrow(RangeError)
  expect((await pkg.rels('ppt/slides/slide2.xml')).get('rId1')).toBeUndefined()
})
it('follows the relationships of a workbook and of a worksheet, in Transitional and Strict spellings', async () => {
  const STRICT = 'http://purl.oclc.org/ooxml/officeDocument/relationships/'
  const MS = 'http://schemas.microsoft.com/office/2006/relationships/'
  for (const base of [T, STRICT]) {
    const pkg = await openPackage(
      ...(await zipOf({
        'xl/_rels/workbook.xml.rels': RELS(
          REL('rId1', `${base}worksheet`, 'worksheets/sheet1.xml'),
          REL('rId2', `${base}chartsheet`, 'chartsheets/sheet2.xml'),
          REL('rId3', `${base}dialogsheet`, '/xl/dialogsheets/sheet3.xml'),
          REL('rId4', `${MS}xlMacrosheet`, 'macrosheets/sheet4.xml'),
          REL('rId5', `${MS}xlIntlMacrosheet`, 'macrosheets/sheet5.xml'),
          REL('rId6', `${base}sharedStrings`, 'sharedStrings.xml'),
          REL('rId7', `${base}styles`, 'styles.xml'),
          REL('rId8', `${base}theme`, 'theme/theme1.xml'),
          REL('rId9', `${base}worksheet`, 'https://example.com/sheet.xml', ' TargetMode="External"'),
        ),
        'xl/worksheets/_rels/sheet1.xml.rels': RELS(
          REL('rIdDr1', `${base}drawing`, '../drawings/drawing1.xml'),
          REL('rIdVml', `${base}vmlDrawing`, '../drawings/vmlDrawing1.vml'),
        ),
      })),
    )
    const book = await pkg.rels('xl/workbook.xml')
    expect([...book.of('worksheet', 'chartsheet', 'dialogsheet', 'xlMacrosheet', 'xlIntlMacrosheet')]).toEqual([
      { id: 'rId1', kind: 'worksheet', target: 'xl/worksheets/sheet1.xml' },
      { id: 'rId2', kind: 'chartsheet', target: 'xl/chartsheets/sheet2.xml' },
      { id: 'rId3', kind: 'dialogsheet', target: 'xl/dialogsheets/sheet3.xml' },
      { id: 'rId4', kind: 'xlMacrosheet', target: 'xl/macrosheets/sheet4.xml' },
      { id: 'rId5', kind: 'xlIntlMacrosheet', target: 'xl/macrosheets/sheet5.xml' },
    ])
    expect([book.first('sharedStrings'), book.first('styles')]).toEqual([
      { id: 'rId6', kind: 'sharedStrings', target: 'xl/sharedStrings.xml' },
      { id: 'rId7', kind: 'styles', target: 'xl/styles.xml' },
    ])
    // A theme is not followed, nor is an external relationship of a followed kind.
    expect([book.kindAt(7), book.get('rId8'), book.get('rId9')]).toEqual([undefined, undefined, undefined])
    const sheet = await pkg.rels('xl/worksheets/sheet1.xml')
    expect(sheet.get('rIdDr1')).toEqual({ id: 'rIdDr1', kind: 'drawing', target: 'xl/drawings/drawing1.xml' })
    expect(sheet.get('rIdVml')).toBeUndefined()
  }
})
it('sorts the relationships by Id with the signal checked: an abort while they are sorted rejects', async () => {
  // 3,000 Ids that share a prefix of 1,000 characters: sorting them compares some 35M characters.
  const prefix = 'x'.repeat(1000)
  const many = Array.from({ length: 3000 }, (_, k) => REL(`${prefix}${(k * 7919) % 3000}`, `${T}slide`, `s${k}.xml`))
  const files = { '[Content_Types].xml': CT_PPTX, 'ppt/_rels/presentation.xml.rels': RELS(...many) }
  const open = async () => {
    const controller = new AbortController()
    const c = ctx({ signal: controller.signal })
    return { controller, pkg: await openPackage(await readZip(await toSource(zip(files), 1e9), c), c) }
  }
  // Parsing the part alone ticks the scheduler this many times.
  const parsed = await open()
  const parseTicks = vi.spyOn(parsed.pkg.ctx.scheduler, 'tick')
  await parsed.pkg.parse('ppt/_rels/presentation.xml.rels', NO_EVENTS)
  const parsing = parseTicks.mock.calls.length
  // Reading the relationships parses it the same way, then sorts: abort at the second tick after the parse.
  const { controller, pkg } = await open()
  const { scheduler } = pkg.ctx
  const tick = scheduler.tick.bind(scheduler)
  const reason = new Error('stop')
  const ticks = vi.spyOn(scheduler, 'tick').mockImplementation(() => {
    if (ticks.mock.calls.length === parsing + 2) controller.abort(reason)
    return tick()
  })
  await expect(pkg.rels('ppt/presentation.xml')).rejects.toBe(reason)
  expect(ticks).toHaveBeenCalledTimes(parsing + 2)
})
it('finds each Id by its first relationship among many, however they sort', async () => {
  const ids = ['rId1', 'rId10', 'rId1 ', 'RID1', 'rId', 'ç', '😀', '\uE000', 'a', 'rId10', '', 'rId1']
  const many = Array.from({ length: 3000 }, (_, k) => `x${(k * 7919) % 3000}`)
  const all = [...ids, ...many, ...ids]
  const kinds = ['notesSlide', 'image', 'diagramData']
  const pkg = await openPackage(
    ...(await zipOf({
      'ppt/slides/_rels/slide1.xml.rels': RELS(
        ...all.map((id, k) => REL(id.replace('&', '&amp;'), `${T}${kinds[k % 3]}`, `t${k}.xml`)),
      ),
    })),
  )
  const rels = await pkg.rels('ppt/slides/slide1.xml')
  expect(rels.length).toBe(all.length)
  for (const id of new Set([...all, 'rId2', 'x', 'x3000', 'rI', '😀😀'])) {
    const k = all.indexOf(id)
    const expected =
      k === -1 || kinds[k % 3] === 'image' ? undefined : { id, kind: kinds[k % 3], target: `ppt/slides/t${k}.xml` }
    expect([id, rels.get(id)]).toEqual([id, expected])
  }
})
it('finds each Id as a Map of first relationships would, when the Ids share long prefixes', async () => {
  // Ids from a few long prefixes and short endings, so that the sort and the search meet long runs of equal characters.
  const prefixes = ['', 'r'.repeat(60), `${'ab'.repeat(30)}é`, `${'r'.repeat(59)}s`]
  const ending = fc.array(fc.constantFrom('a', 'b', 'é', '😀', 'r'), { maxLength: 4 }).map((cs) => cs.join(''))
  const id = fc.tuple(fc.constantFrom(...prefixes), ending).map(([p, e]) => p + e)
  await fc.assert(
    fc.asyncProperty(fc.array(fc.tuple(id, fc.boolean()), { maxLength: 60 }), fc.array(id), async (rels, others) => {
      const xml = rels.map(([i, followed], k) => REL(i, `${T}${followed ? 'notesSlide' : 'image'}`, `t${k}.xml`))
      const pkg = await openPackage(...(await zipOf({ 'ppt/slides/_rels/slide1.xml.rels': RELS(...xml) })))
      const read = await pkg.rels('ppt/slides/slide1.xml')
      const first = new Map<string, number>()
      for (const [k, [i]] of rels.entries()) if (!first.has(i)) first.set(i, k)
      // idKey names each Id that a relationship has, followed or not, by a number of its own below length.
      const named = new Map<number, string>()
      for (const i of [...rels.map(([i]) => i), ...others]) {
        const k = first.get(i)
        expect([i, read.indexOf(i)]).toEqual([i, k !== undefined && rels[k]?.[1] ? k : -1])
        const key = read.idKey(i)
        expect([i, key === -1]).toEqual([i, k === undefined])
        if (key === -1) continue
        expect(key).toBeLessThan(read.length)
        expect(named.get(key) ?? i).toBe(i)
        named.set(key, i)
      }
    }),
    { numRuns: 200 },
  )
})
it('targets written with backslashes find their part, its rels and its children', async () => {
  const pkg = await openPackage(
    ...(await zipOf({
      'ppt/_rels/presentation.xml.rels': RELS(REL('rId1', `${T}slide`, 'slides\\slide1.xml')),
      'ppt/slides/slide1.xml': '<a/>',
      'ppt/slides/_rels/slide1.xml.rels': RELS(REL('rId1', `${T}notesSlide`, '..\\notesSlides\\n.xml')),
      'ppt/notesSlides/n.xml': '<n/>',
    })),
  )
  const slide = (await pkg.rels('ppt/presentation.xml')).get('rId1')?.target
  expect(slide).toBe('ppt/slides/slide1.xml')
  const notes = (await pkg.rels(slide ?? '')).get('rId1')?.target
  expect(notes).toBe('ppt/notesSlides/n.xml')
  expect(pkg.has(notes ?? '')).toBe(true)
})
it('broken relationships are CORRUPT for their rels part; parsing a missing part is CORRUPT', async () => {
  const pkg = await openPackage(...(await zipOf({ 'ppt/slides/_rels/slide1.xml.rels': '<broken' })))
  const err = await pkg.rels('ppt/slides/slide1.xml').catch((e: unknown) => e)
  expect(err).toBeInstanceOf(DocError)
  expect(err).toMatchObject({ code: 'CORRUPT', part: 'ppt/slides/_rels/slide1.xml.rels' })
  expect(isSkippable(err)).toBe(true)
  // The failure is cached too.
  await expect(pkg.rels('PPT/slides/slide1.xml')).rejects.toBe(err)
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
  // The PartName as written is a key too, for a part stored under its escaped name; the first one wins for a key.
  expect([...pkg.overrides]).toEqual([
    ['ppt/notes 1.xml', 'n'],
    ['ppt/notes%201.xml', 'n'],
  ])
  expect(pkg.contentType('ppt/Notes 1.xml')).toBe('n')
  expect(pkg.contentType('ppt/Notes%201.xml')).toBe('n')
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
it('keeps at most the first 65,536 characters of a metadata text field, without splitting a surrogate pair', async () => {
  const MAX = 65_536
  const core =
    '<cp:coreProperties xmlns:cp="http://schemas.openxmlformats.org/package/2006/metadata/core-properties"' +
    ' xmlns:dc="http://purl.org/dc/elements/1.1/">' +
    `<dc:title>${'a'.repeat(2 ** 20)}</dc:title><dc:creator>${'b'.repeat(MAX - 1)}😀c</dc:creator>` +
    `<dc:subject>${'s'.repeat(MAX)}</dc:subject><cp:keywords>k</cp:keywords>` +
    '</cp:coreProperties>'
  const app =
    '<Properties xmlns="http://schemas.openxmlformats.org/officeDocument/2006/extended-properties">' +
    `<Application>${'x'.repeat(MAX + 1)}</Application><Slides>3</Slides></Properties>`
  const pkg = await openPackage(...(await zipOf({ 'docProps/core.xml': core, 'docProps/app.xml': app })))
  const metadata = await readMetadata(pkg)
  // Compared field by field: a failing toEqual would print megabytes.
  expect(Object.keys(metadata)).toEqual(['title', 'subject', 'author', 'keywords', 'application', 'slides'])
  expect(metadata.title === 'a'.repeat(MAX)).toBe(true)
  expect(metadata.author === 'b'.repeat(MAX - 1)).toBe(true)
  expect(metadata.subject === 's'.repeat(MAX)).toBe(true)
  expect(metadata.application === 'x'.repeat(MAX)).toBe(true)
  expect([metadata.keywords, metadata.slides]).toEqual(['k', 3])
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

describe('ZIP items stored under URI-escaped names', () => {
  const NOTES = 'application/vnd.openxmlformats-officedocument.presentationml.notesSlide+xml'
  const notes = (stored: Record<string, string>) =>
    zipOf({
      '[Content_Types].xml': ctFor('/ppt/notes%201.xml', NOTES),
      'ppt/_rels/presentation.xml.rels': RELS(REL('rId1', `${T}notesSlide`, 'notes%201.xml')),
      ...stored,
    })
  const roots = async (pkg: Awaited<ReturnType<typeof openPackage>>, part: string) => {
    const names: string[] = []
    await pkg.parse(part, { start: (n) => names.push(n.local), end: () => {}, text: () => {} })
    return names
  }

  it('a target is the escaped name when only that is stored; the part and its content type are found', async () => {
    const pkg = await openPackage(...(await notes({ 'ppt/notes%201.xml': '<escaped/>' })))
    const target = (await pkg.rels('ppt/presentation.xml')).get('rId1')?.target ?? ''
    expect(target).toBe('ppt/notes%201.xml')
    expect(pkg.has(target)).toBe(true)
    expect(await roots(pkg, target)).toEqual(['escaped'])
    expect(pkg.contentType(target)).toBe(NOTES)
  })
  it('the decoded name stays primary', async () => {
    const decoded = await openPackage(...(await notes({ 'ppt/notes 1.xml': '<decoded/>' })))
    expect((await decoded.rels('ppt/presentation.xml')).get('rId1')?.target).toBe('ppt/notes 1.xml')
    expect(decoded.contentType('ppt/notes 1.xml')).toBe(NOTES)
    const both = await openPackage(
      ...(await notes({ 'ppt/notes%201.xml': '<escaped/>', 'ppt/notes 1.xml': '<decoded/>' })),
    )
    const target = (await both.rels('ppt/presentation.xml')).get('rId1')?.target ?? ''
    expect(target).toBe('ppt/notes 1.xml')
    expect(await roots(both, target)).toEqual(['decoded'])
    // A target that names no stored part resolves to the decoded name.
    const none = await openPackage(...(await notes({})))
    expect((await none.rels('ppt/presentation.xml')).get('rId1')?.target).toBe('ppt/notes 1.xml')
  })
})

it('rels resolve against the stored name of the source part, whatever spelling asked first', async () => {
  const files = {
    'ppt/slides/slide1.xml': '<s/>',
    'ppt/slides/_rels/slide1.xml.rels': RELS(
      REL('rId1', `${T}diagramData`, '../media/image1.png'),
      REL('rId2', `${T}diagramData`, 'sub/chart1.xml'),
    ),
  }
  const pkg = await openPackage(...(await zipOf(files)))
  const targets = async (part: string) => [...(await pkg.rels(part)).of('diagramData')].map((r) => r.target)
  expect(await targets('PPT/Slides/Slide1.xml')).toEqual(['ppt/media/image1.png', 'ppt/slides/sub/chart1.xml'])
  expect(await targets('ppt/slides/slide1.xml')).toEqual(['ppt/media/image1.png', 'ppt/slides/sub/chart1.xml'])
  // Without a stored source part, the given spelling is used, normalized.
  const orphan = await openPackage(
    ...(await zipOf({ 'ppt/slides/_rels/slide1.xml.rels': files['ppt/slides/_rels/slide1.xml.rels'] })),
  )
  expect([...(await orphan.rels('\\PPT\\Slides\\Slide1.xml')).of('diagramData')].map((r) => r.target)).toEqual([
    'PPT/media/image1.png',
    'PPT/Slides/sub/chart1.xml',
  ])
})

/** Opens `files` from a source whose reads of `part`'s local header and data throw `error`. */
async function failingReads(files: Record<string, string>, part: string, error: Error): Promise<[ZipArchive, Ctx]> {
  const c = ctx()
  const inner = await toSource(zip(files), 1e9)
  let failFrom = Number.POSITIVE_INFINITY
  let failTo = Number.POSITIVE_INFINITY
  const source: ByteSource = {
    size: inner.size,
    read: async (offset, length) => {
      if (offset >= failFrom && offset < failTo) throw error
      return inner.read(offset, length)
    },
  }
  const z = await readZip(source, c)
  const entry = z.get(part)
  if (entry === undefined) throw new Error(`No entry ${part}`)
  failFrom = entry.localHeaderOffset
  failTo = entry.dataLimit
  return [z, c]
}

it.each([
  ['an InputReadError', () => new InputReadError(new Error('disk gone'))],
  ['a plain Error', () => new Error('boom')],
])('%s from the input passes through openPackage and readMetadata unchanged', async (_, make) => {
  const files = {
    '[Content_Types].xml': CT_PPTX,
    '_rels/.rels': PKG_RELS,
    'docProps/core.xml': CORE('t', 'a'),
    'docProps/app.xml': APP(1),
  }
  const ct = make()
  await expect(openPackage(...(await failingReads(files, '[Content_Types].xml', ct)))).rejects.toBe(ct)
  for (const part of ['docProps/core.xml', 'docProps/app.xml']) {
    const err = make()
    const pkg = await openPackage(...(await failingReads(files, part, err)))
    await expect(readMetadata(pkg)).rejects.toBe(err)
  }
})

it('a structural zip error in the package rels is not swallowed by readMetadata', async () => {
  // The local name has the central name's length, so only reading the entry finds the mismatch.
  const [z, c] = await zipOfRaw([
    { name: '_rels/.rels', localName: '_rels/.relz', data: enc(PKG_RELS) },
    { name: 'docProps/core.xml', data: enc(CORE('t', 'a')) },
  ])
  await expect(readMetadata(await openPackage(z, c))).rejects.toMatchObject({
    code: 'CORRUPT',
    format: 'zip',
    part: '_rels/.rels',
  })
})
