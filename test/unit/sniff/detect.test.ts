import { inflateSync } from 'fflate'
import { DocError } from '../../../src/api/errors.ts'
import type { ExtractOptions } from '../../../src/api/types.ts'
import { detectFormat } from '../../../src/index.ts'
import { type ByteSource, toSource } from '../../../src/io/source.ts'
import { detect } from '../../../src/sniff/detect.ts'
import { sniffMagic } from '../../../src/sniff/magic.ts'
import { UNSUPPORTED_RUNTIME_MESSAGE } from '../../../src/zip/inflate.ts'
import { cfb, fib, xlsWb } from '../../helpers/cfb.ts'
import {
  ctFor,
  ctx,
  DOCX_MAIN,
  enc,
  encryptedOdf,
  MANIFEST_ENCRYPTED,
  minimalDocx,
  minimalXlsb,
  minimalXlsx,
} from '../../helpers/common.ts'
import { buildPptx, CT_PPTX, PKG_RELS, PPTX_MAIN, PRES_EMPTY } from '../../helpers/pptx.ts'
import { rawZip } from '../../helpers/raw-zip.ts'
import { zip } from '../../helpers/zip.ts'

const ODT = 'application/vnd.oasis.opendocument.text'
const WORD = 'application/vnd.openxmlformats-officedocument.wordprocessingml.document.main+xml'
const XLSX_TYPE = 'application/vnd.openxmlformats-officedocument.spreadsheetml.sheet.main+xml'
const detectBytes = async (bytes: Uint8Array, checkEncryption = true, opts?: ExtractOptions) =>
  detect(await toSource(bytes, 1e9), ctx(opts), checkEncryption)
const deepXml = (root: string) => `<${root}>${'<x>'.repeat(600)}${'</x>'.repeat(600)}</${root}>`
const officeDocumentRels = (target: string) =>
  '<Relationships xmlns="http://schemas.openxmlformats.org/package/2006/relationships">' +
  `<Relationship Id="rId1" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/officeDocument" Target="${target}"/>` +
  '</Relationships>'
/** A pptx whose `_rels/.rels` has a local header naming another entry: a structural ZIP problem of that entry. */
const brokenRelsHeader = () =>
  rawZip([
    { name: '[Content_Types].xml', data: enc(CT_PPTX) },
    { name: '_rels/.rels', data: enc(PKG_RELS), localName: '_rels/.relz' },
    { name: 'ppt/presentation.xml', data: enc(PRES_EMPTY) },
  ])

describe('detectFormat', () => {
  it.each([
    ['pptx via content type', buildPptx({ slides: [{ shapes: '' }] }), 'pptx'],
    ['pptx without content types', buildPptx({ slides: [{ shapes: '' }], omitContentTypes: true }), 'pptx'],
    [
      'docx',
      zip({ '[Content_Types].xml': ctFor('word/document.xml', DOCX_MAIN), 'word/document.xml': '<w/>' }),
      'docx',
    ],
    [
      'xlsm',
      zip({
        '[Content_Types].xml': ctFor('xl/workbook.xml', 'application/vnd.ms-excel.sheet.macroEnabled.main+xml'),
        'xl/workbook.xml': '<x/>',
      }),
      'xlsx',
    ],
    [
      'xlsb',
      zip({
        '[Content_Types].xml': ctFor('xl/workbook.bin', 'application/vnd.ms-excel.sheet.binary.macroEnabled.main'),
        'xl/workbook.bin': 'x',
      }),
      'xlsb',
    ],
    [
      'odp',
      zip({ mimetype: 'application/vnd.oasis.opendocument.presentation', 'content.xml': '<x/>' }, { level: 0 }),
      'odp',
    ],
    ['plain zip', zip({ 'a.txt': 'x' }), 'zip'],
    ['pdf', enc('%PDF-1.7\n…'), 'pdf'],
    ['rtf', enc('{\\rtf1 hi}'), 'rtf'],
    ['empty', new Uint8Array(0), 'unknown'],
    ['cfb doc', cfb({ WordDocument: fib(false) }), 'doc'],
  ])('%s', async (_, bytes, expected) => expect(await detectFormat(bytes)).toBe(expected))

  it('reports encrypted ODF and legacy files through detect()', async () => {
    const d = await detect(await toSource(encryptedOdf(ODT), 1e9), ctx(), true)
    expect([d.format, d.encrypted]).toEqual(['odt', true])
    expect(await detectFormat(cfb({ WordDocument: fib(true) }))).toBe('doc') // detectFormat does not check encryption
    const legacy = await detectBytes(cfb({ WordDocument: fib(true) }))
    expect([legacy.format, legacy.encrypted]).toEqual(['doc', true])
  })

  it('declared main part decides the format even if the part is missing', async () => {
    const d = await detect(await toSource(buildPptx({ slides: [], omit: ['ppt/presentation.xml'] }), 1e9), ctx(), true)
    expect([d.format, d.mainPart]).toEqual(['pptx', 'ppt/presentation.xml'])
  })

  it('a broken _rels/.rels falls back to the override; a too-deep [Content_Types].xml is not swallowed', async () => {
    const d = await detect(
      await toSource(buildPptx({ slides: [], extra: { '_rels/.rels': '<broken' } }), 1e9),
      ctx(),
      true,
    )
    expect([d.format, d.mainPart]).toEqual(['pptx', 'ppt/presentation.xml'])
    const deep = buildPptx({
      slides: [],
      extra: {
        '[Content_Types].xml': `<Types xmlns="http://schemas.openxmlformats.org/package/2006/content-types">${'<x>'.repeat(600)}${'</x>'.repeat(600)}</Types>`,
      },
    })
    await expect(detect(await toSource(deep, 1e9), ctx(), true)).rejects.toMatchObject({
      code: 'LIMIT_EXCEEDED',
      limit: 'maxXmlDepth',
      part: '[Content_Types].xml',
      format: 'zip', // the container is known
    })
    expect(await detectFormat(deep)).toBe('zip')
  })

  it('detectFormat never throws on broken documents', async () => {
    const b = buildPptx({ slides: [{ shapes: '' }] })
    expect(await detectFormat(b.subarray(0, b.length - 30))).toBe('zip')
    expect(await detectFormat(cfb({ WordDocument: fib(false) }).subarray(0, 600))).toBe('cfb')
  })

  it('detectFormat rethrows I/O errors and aborts', async () => {
    const boom = new Error('reset')
    await expect(detectFormat(new ReadableStream({ pull: (c) => c.error(boom) }))).rejects.toBe(boom)
    const reason = new Error('x')
    await expect(detectFormat(new Uint8Array(4), { signal: AbortSignal.abort(reason) })).rejects.toBe(reason)
    // Aborted beforehand: the stream is never read
    const pull = vi.fn()
    await expect(
      detectFormat(new ReadableStream({ pull }, { highWaterMark: 0 }), { signal: AbortSignal.abort(reason) }),
    ).rejects.toBe(reason)
    expect(pull).not.toHaveBeenCalled()
  })

  it('rejects with the UNSUPPORTED_RUNTIME message without DecompressionStream, and reads the archive with inflateRaw', async () => {
    // A runtime without DecompressionStream cannot inflate [Content_Types].xml: not a problem of the document.
    vi.stubGlobal('DecompressionStream', undefined)
    try {
      await expect(detectFormat(buildPptx({ slides: [] }))).rejects.toThrow(UNSUPPORTED_RUNTIME_MESSAGE)
      const inflateRaw = (c: Uint8Array, size: number) => inflateSync(c, { out: new Uint8Array(size + 1) })
      expect(await detectFormat(buildPptx({ slides: [] }), { inflateRaw })).toBe('pptx')
    } finally {
      vi.unstubAllGlobals()
    }
    expect(await detectFormat(buildPptx({ slides: [] }))).toBe('pptx')
  })

  it('recognises the minimal docx and xlsx helpers', async () => {
    expect(await detectFormat(minimalDocx())).toBe('docx')
    expect(await detectFormat(minimalXlsx())).toBe('xlsx')
  })

  it('checks the input type before anything else, even with an aborted signal', async () => {
    const signal = AbortSignal.abort(new Error('x'))
    await expect(detectFormat('report.pptx' as never, { signal })).rejects.toThrow(TypeError)
    await expect(detectFormat(42 as never)).rejects.toThrow(TypeError)
  })

  it('validates signal and limits through the extract option rules', async () => {
    const b = buildPptx({ slides: [] })
    await expect(detectFormat(b, { limits: { maxEntries: -1 } })).rejects.toThrow(RangeError)
    await expect(detectFormat(b, { limits: { maxEntrys: 1 } as never })).rejects.toThrow(TypeError)
    await expect(detectFormat(b, { signal: 'now' as never })).rejects.toThrow(TypeError)
    await expect(detectFormat(b, null as never)).rejects.toThrow(TypeError)
    // undefined-valued keys are absent; the other extract options are accepted and ignored
    expect(await detectFormat(b, { signal: undefined, limits: undefined } as never)).toBe('pptx')
    const shared: ExtractOptions = { include: { notes: false }, onOutputLimit: 'error' }
    expect(await detectFormat(b, shared)).toBe('pptx')
  })

  it('applies the limits it is given and falls back to the magic-level result', async () => {
    const b = buildPptx({ slides: [{ shapes: '' }] })
    expect(await detectFormat(b, { limits: { maxInputBytes: 100 } })).toBe('unknown') // input larger than allowed
    expect(await detectFormat(b, { limits: { maxEntries: 2 } })).toBe('zip')
    expect(await detectFormat(b, { limits: { maxXmlDepth: 1 } })).toBe('zip') // [Content_Types].xml is too deep
    expect(await detectFormat(cfb({ WordDocument: fib(false) }), { limits: { maxTotalBytes: 100 } })).toBe('cfb')
  })

  it('returns pdf, rtf and unknown without reading further, whatever follows the magic bytes', async () => {
    expect(await detectFormat(enc('%PDF-'))).toBe('pdf')
    expect(await detectFormat(enc('%PDF'))).toBe('unknown')
    expect(await detectFormat(new Blob([enc('{\\rtf1')]))).toBe('rtf')
    expect(await detectFormat(enc('PK\x03'))).toBe('unknown')
  })

  it('maps a failing Blob read to its original error', async () => {
    const failure = new Error('NotReadableError')
    const blob = {
      size: 4096,
      slice: () => ({ arrayBuffer: () => Promise.reject(failure) }),
      arrayBuffer: () => Promise.reject(failure),
    }
    await expect(detectFormat(blob as never)).rejects.toBe(failure)
  })

  it('reports an abort that happens while the document is being read', async () => {
    const reason = new Error('late')
    const controller = new AbortController()
    let reads = 0
    const bytes = buildPptx({ slides: [{ shapes: '' }] })
    const blob = {
      size: bytes.length,
      slice: (start: number, end: number) => ({
        arrayBuffer: async () => {
          if (++reads === 3) controller.abort(reason)
          return bytes.slice(start, end).buffer
        },
      }),
      arrayBuffer: async () => bytes.slice().buffer,
    }
    await expect(detectFormat(blob as never, { signal: controller.signal })).rejects.toBe(reason)
  })
})

describe('sniffMagic', () => {
  it.each([
    [[0x50, 0x4b, 0x03, 0x04], 'zip'],
    [[0xd0, 0xcf, 0x11, 0xe0, 0xa1, 0xb1, 0x1a, 0xe1], 'cfb'],
    [[...enc('%PDF-1.4')], 'pdf'],
    [[...enc('{\\rtf1')], 'rtf'],
    [[0x50, 0x4b, 0x05, 0x06], 'unknown'], // an empty ZIP archive has no local header at byte 0
    [[0xd0, 0xcf, 0x11, 0xe0, 0xa1, 0xb1, 0x1a], 'unknown'],
    [[...enc('{\\RTF1')], 'unknown'],
    [[], 'unknown'],
  ])('%j → %s', (head, expected) => expect(sniffMagic(new Uint8Array(head))).toBe(expected))
})

describe('detect', () => {
  it('returns the package and the main part of an OOXML file', async () => {
    const d = await detectBytes(buildPptx({ slides: [{ shapes: '' }] }))
    expect(d).toMatchObject({ format: 'pptx', encrypted: false, mainPart: 'ppt/presentation.xml' })
    expect(d.pkg?.has('ppt/slides/slide1.xml')).toBe(true)
  })

  it('takes the main part from the officeDocument relationship when it names a declared main part', async () => {
    const ct =
      '<Types xmlns="http://schemas.openxmlformats.org/package/2006/content-types">' +
      `<Override PartName="/ppt/a.xml" ContentType="${PPTX_MAIN}"/>` +
      `<Override PartName="/ppt/b.xml" ContentType="${PPTX_MAIN}"/>` +
      '</Types>'
    const files = { '[Content_Types].xml': ct, 'ppt/a.xml': PRES_EMPTY, 'ppt/B.xml': PRES_EMPTY }
    const viaRels = await detectBytes(zip({ ...files, '_rels/.rels': officeDocumentRels('/ppt/b.xml') }))
    expect([viaRels.format, viaRels.mainPart]).toEqual(['pptx', 'ppt/B.xml']) // the stored name
    const viaOverride = await detectBytes(zip(files))
    expect([viaOverride.format, viaOverride.mainPart]).toEqual(['pptx', 'ppt/a.xml'])
  })

  it('the officeDocument relationship decides the format and the main part, whatever the order of the Overrides (CEK-7)', async () => {
    const types = (first: string, second: string) =>
      `<Types xmlns="http://schemas.openxmlformats.org/package/2006/content-types">${first}${second}</Types>`
    const word = `<Override PartName="/word/document.xml" ContentType="${WORD}"/>`
    const book = `<Override PartName="/xl/workbook.xml" ContentType="${XLSX_TYPE}"/>`
    const files = { 'word/document.xml': '<w/>', 'xl/workbook.xml': '<x/>' }
    for (const ct of [types(word, book), types(book, word)])
      for (const strict of [true, false]) {
        const toBook = zip({
          '[Content_Types].xml': ct,
          '_rels/.rels': officeDocumentRels('xl/workbook.xml'),
          ...files,
        })
        expect(await detectBytes(toBook, strict)).toMatchObject({ format: 'xlsx', mainPart: 'xl/workbook.xml' })
        const toWord = zip({
          '[Content_Types].xml': ct,
          '_rels/.rels': officeDocumentRels('word/document.xml'),
          ...files,
        })
        expect(await detectBytes(toWord, strict)).toMatchObject({ format: 'docx', mainPart: 'word/document.xml' })
      }
    // Without the relationship the first Override decides, as before.
    expect(await detectBytes(zip({ '[Content_Types].xml': types(word, book), ...files }))).toMatchObject({
      format: 'docx',
    })
  })
  it('an XLSB declared by the bin Default stays an XLSB when a part sits at an earlier standard path', async () => {
    const ct =
      '<Types xmlns="http://schemas.openxmlformats.org/package/2006/content-types"><Default Extension="bin" ContentType="application/vnd.ms-excel.sheet.binary.macroEnabled.main"/><Default Extension="xml" ContentType="application/xml"/></Types>'
    const files = { '[Content_Types].xml': ct, 'xl/workbook.bin': new Uint8Array(0), 'word/document.xml': '<w/>' }
    const trapped = zip({ ...files, '_rels/.rels': officeDocumentRels('xl/workbook.bin') })
    for (const strict of [true, false])
      expect(await detectBytes(trapped, strict)).toMatchObject({ format: 'xlsb', mainPart: 'xl/workbook.bin' })
    expect(await detectFormat(trapped)).toBe('xlsb')
    // Without the relationship the standard paths decide, in their order.
    expect(await detectBytes(zip(files))).toMatchObject({ format: 'docx' })
  })
  it('reads _rels/.rels before the standard path: a limit it breaks fails extract, naming the standard-path format; detectFormat falls back', async () => {
    const bytes = zip({ '_rels/.rels': deepXml('Relationships'), 'ppt/presentation.xml': PRES_EMPTY })
    await expect(detectBytes(bytes)).rejects.toMatchObject({
      code: 'LIMIT_EXCEEDED',
      limit: 'maxXmlDepth',
      part: '_rels/.rels',
      format: 'pptx',
    })
    expect(await detectBytes(bytes, false)).toMatchObject({ format: 'pptx', mainPart: 'ppt/presentation.xml' })
  })
  it('a runtime that cannot inflate _rels/.rels fails extract and detectFormat alike, without a fallback answer', async () => {
    const ct =
      '<Types xmlns="http://schemas.openxmlformats.org/package/2006/content-types">' +
      `<Override PartName="/word/document.xml" ContentType="${WORD}"/>` +
      `<Override PartName="/ppt/presentation.xml" ContentType="${PPTX_MAIN}"/></Types>`
    const bytes = rawZip([
      { name: '[Content_Types].xml', data: enc(ct) },
      { name: '_rels/.rels', data: enc(officeDocumentRels('ppt/presentation.xml')), method: 8 },
      { name: 'word/document.xml', data: enc('<w/>') },
      { name: 'ppt/presentation.xml', data: enc(PRES_EMPTY) },
    ])
    expect(await detectFormat(bytes)).toBe('pptx')
    vi.stubGlobal('DecompressionStream', undefined)
    try {
      await expect(detectFormat(bytes)).rejects.toThrow(UNSUPPORTED_RUNTIME_MESSAGE)
      await expect(detectBytes(bytes)).rejects.toMatchObject({ code: 'UNSUPPORTED_RUNTIME', part: '_rels/.rels' })
    } finally {
      vi.unstubAllGlobals()
    }
  })
  it('does not read the relationships of a ZIP that names no OOXML main part: an ODF file with a broken _rels/.rels', async () => {
    const odt = zip({ mimetype: ODT, 'content.xml': '<x/>', '_rels/.rels': deepXml('Relationships') }, { level: 0 })
    for (const strict of [true, false]) expect(await detectBytes(odt, strict)).toMatchObject({ format: 'odt' })
    expect(await detectFormat(odt)).toBe('odt')
    expect(await detectBytes(zip({ a: 'b', '_rels/.rels': deepXml('Relationships') }))).toMatchObject({ format: 'zip' })
    // A main type that only a Default declares still lets the relationship name a main part at any path.
    const ct =
      '<Types xmlns="http://schemas.openxmlformats.org/package/2006/content-types"><Default Extension="bin" ContentType="application/vnd.ms-excel.sheet.binary.macroEnabled.main"/></Types>'
    const book = zip({
      '[Content_Types].xml': ct,
      'book/main.bin': new Uint8Array(0),
      '_rels/.rels': officeDocumentRels('book/main.bin'),
    })
    expect(await detectBytes(book)).toMatchObject({ format: 'xlsb', mainPart: 'book/main.bin', inputFormat: 'xlsb' })
  })
  it('of several officeDocument relationships, the first whose target is stored with a main content type counts', async () => {
    const rel = (id: string, target: string) =>
      `<Relationship Id="${id}" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/officeDocument" Target="${target}"/>`
    const rels = `<Relationships xmlns="http://schemas.openxmlformats.org/package/2006/relationships">${rel('rId1', 'missing.xml')}${rel('rId2', 'word/document.xml')}${rel('rId3', 'xl/workbook.xml')}${rel('rId4', 'ppt/presentation.xml')}</Relationships>`
    const ct =
      '<Types xmlns="http://schemas.openxmlformats.org/package/2006/content-types">' +
      `<Override PartName="/ppt/presentation.xml" ContentType="${PPTX_MAIN}"/>` +
      `<Override PartName="/xl/workbook.xml" ContentType="${XLSX_TYPE}"/></Types>`
    const bytes = zip({
      '[Content_Types].xml': ct,
      '_rels/.rels': rels,
      'word/document.xml': '<w/>',
      'xl/workbook.xml': '<x/>',
      'ppt/presentation.xml': PRES_EMPTY,
    })
    for (const strict of [true, false])
      expect(await detectBytes(bytes, strict)).toMatchObject({ format: 'xlsx', mainPart: 'xl/workbook.xml' })
  })

  it('ignores an officeDocument relationship to a part without a main content type', async () => {
    const d = await detectBytes(
      zip({
        '[Content_Types].xml': ctFor('ppt/presentation.xml', PPTX_MAIN),
        '_rels/.rels': officeDocumentRels('word/document.xml'),
        'ppt/presentation.xml': PRES_EMPTY,
        'word/document.xml': '<w/>',
      }),
    )
    expect([d.format, d.mainPart]).toEqual(['pptx', 'ppt/presentation.xml'])
  })

  it('names the main part as stored when it comes from an override or the standard path', async () => {
    const stored = { 'PPT/Presentation.XML': PRES_EMPTY }
    const viaOverride = await detectBytes(
      zip({ '[Content_Types].xml': ctFor('ppt/presentation.xml', PPTX_MAIN), ...stored }),
    )
    expect([viaOverride.format, viaOverride.mainPart]).toEqual(['pptx', 'PPT/Presentation.XML'])
    const viaPath = await detectBytes(zip(stored))
    expect([viaPath.format, viaPath.mainPart]).toEqual(['pptx', 'PPT/Presentation.XML'])
  })

  it('prefers the spelling of an escaped override PartName that is stored', async () => {
    // System.IO.Packaging stores URI-escaped item names: the raw PartName names the entry, the decoded one does not.
    const d = await detectBytes(
      zip({ '[Content_Types].xml': ctFor('ppt/my%20deck.xml', PPTX_MAIN), 'ppt/my%20deck.xml': PRES_EMPTY }),
    )
    expect([d.format, d.mainPart]).toEqual(['pptx', 'ppt/my%20deck.xml'])
  })

  it('prefers a declared main part that is stored over one that is missing', async () => {
    const ct =
      '<Types xmlns="http://schemas.openxmlformats.org/package/2006/content-types">' +
      `<Override PartName="/word/document.xml" ContentType="${DOCX_MAIN}"/>` +
      `<Override PartName="/ppt/presentation.xml" ContentType="${PPTX_MAIN}"/>` +
      '</Types>'
    const d = await detectBytes(zip({ '[Content_Types].xml': ct, 'ppt/presentation.xml': PRES_EMPTY }))
    expect([d.format, d.mainPart]).toEqual(['pptx', 'ppt/presentation.xml'])
  })

  it('matches main content types ignoring case', async () => {
    const d = await detectBytes(
      zip({
        '[Content_Types].xml': ctFor('book.xml', 'Application/VND.MS-Excel.Sheet.MacroEnabled.Main+XML'),
        'book.xml': '<x/>',
      }),
    )
    expect([d.format, d.mainPart]).toEqual(['xlsx', 'book.xml'])
  })

  it.each([
    [WORD, 'docx', 'docx'],
    ['application/vnd.openxmlformats-officedocument.wordprocessingml.template.main+xml', 'dotx', 'docx'],
    ['application/vnd.ms-word.document.macroEnabled.main+xml', 'docm', 'docx'],
    ['application/vnd.ms-word.template.macroEnabledTemplate.main+xml', 'dotm', 'docx'],
    [XLSX_TYPE, 'xlsx', 'xlsx'],
    ['application/vnd.openxmlformats-officedocument.spreadsheetml.template.main+xml', 'xltx', 'xlsx'],
    ['Application/VND.MS-Excel.Sheet.MacroEnabled.Main+XML', 'xlsm', 'xlsx'],
    ['application/vnd.ms-excel.template.macroEnabled.main+xml', 'xltm', 'xlsx'],
    ['application/vnd.ms-excel.sheet.binary.macroEnabled.main', 'xlsb', 'xlsb'],
    ['application/vnd.openxmlformats-officedocument.presentationml.presentation.main+xml', 'pptx', 'pptx'],
    ['application/vnd.openxmlformats-officedocument.presentationml.slideshow.main+xml', 'ppsx', 'pptx'],
    ['application/vnd.openxmlformats-officedocument.presentationml.template.main+xml', 'potx', 'pptx'],
    ['application/vnd.ms-powerpoint.presentation.macroEnabled.main+xml', 'pptm', 'pptx'],
    ['application/vnd.ms-powerpoint.slideshow.macroEnabled.main+xml', 'ppsm', 'pptx'],
    ['application/vnd.ms-powerpoint.template.macroEnabled.main+xml', 'potm', 'pptx'],
    ['application/vnd.ms-excel.main', 'xlsb', 'xlsb'],
    ['application/vnd.ms-excel.addin.macroEnabled.main+xml', 'xlam', 'xlsx'],
    ['application/vnd.ms-powerpoint.addin.macroEnabled.main+xml', 'ppam', 'pptx'],
  ])('names %s as input format %s of the %s family', async (type, inputFormat, format) => {
    const d = await detectBytes(zip({ '[Content_Types].xml': ctFor('main.xml', type), 'main.xml': '<x/>' }))
    expect([d.format, d.mainPart, d.inputFormat]).toEqual([format, 'main.xml', inputFormat])
  })

  it('gives a standard-path main part without a main content type the family base format', async () => {
    expect((await detectBytes(zip({ 'xl/workbook.bin': new Uint8Array(0) }))).inputFormat).toBe('xlsb')
    expect((await detectBytes(zip({ 'word/document.xml': '<w/>' }))).inputFormat).toBe('docx')
  })

  it('names an XLSB whose main type comes from the bin Default, as Excel writes it', async () => {
    const d = await detectBytes(
      zip({
        '[Content_Types].xml':
          '<Types xmlns="http://schemas.openxmlformats.org/package/2006/content-types"><Default Extension="bin" ContentType="application/vnd.ms-excel.sheet.binary.macroEnabled.main"/><Default Extension="xml" ContentType="application/xml"/></Types>',
        'xl/workbook.bin': new Uint8Array(0),
      }),
    )
    expect([d.format, d.mainPart, d.inputFormat]).toEqual(['xlsb', 'xl/workbook.bin', 'xlsb'])
  })

  it('ignores a main content type of another family', async () => {
    const types = (ext: string, type: string) =>
      `<Types xmlns="http://schemas.openxmlformats.org/package/2006/content-types"><Default Extension="${ext}" ContentType="${type}"/></Types>`
    expect(
      await detectBytes(zip({ '[Content_Types].xml': types('xml', WORD), 'xl/workbook.xml': '<w/>' })),
    ).toMatchObject({ format: 'xlsx', inputFormat: 'xlsx' })
    expect(
      await detectBytes(zip({ '[Content_Types].xml': types('bin', XLSX_TYPE), 'xl/workbook.bin': new Uint8Array(0) })),
    ).toMatchObject({ format: 'xlsb', inputFormat: 'xlsb' })
  })

  it('names ODF, CFB and RTF inputs, encrypted ones too, and nothing else', async () => {
    const of = async (b: Uint8Array) => (await detectBytes(b)).inputFormat
    expect(await of(cfb({ WordDocument: fib(false) }))).toBe('doc')
    expect(await of(cfb({ Workbook: xlsWb(true) }))).toBe('xls')
    expect(await of(enc('{\\rtf1 x}'))).toBe('rtf')
    expect(await of(zip({ mimetype: ODT, 'content.xml': '<x/>' }, { level: 0 }))).toBe('odt')
    expect(await of(encryptedOdf(ODT))).toBe('odt')
    for (const b of [
      enc('%PDF-1.4'),
      zip({ a: 'b' }),
      cfb({ Other: new Uint8Array(3) }),
      cfb({ EncryptedPackage: new Uint8Array(8) }),
      enc('plain'),
    ])
      expect(await of(b)).toBeUndefined()
  })

  it('leaves inputFormat out without checkEncryption', async () => {
    expect('inputFormat' in (await detectBytes(minimalXlsb(), false))).toBe(false)
  })

  it('ignores content types that are not main types and falls back to the standard paths in order', async () => {
    const notMain = ctFor('ppt/presentation.xml', 'application/xml')
    const docFirst = await detectBytes(
      zip({ '[Content_Types].xml': notMain, 'ppt/presentation.xml': PRES_EMPTY, 'word/document.xml': '<w/>' }),
    )
    expect([docFirst.format, docFirst.mainPart]).toEqual(['docx', 'word/document.xml'])
    const xlsxFirst = await detectBytes(zip({ 'xl/workbook.bin': 'x', 'xl/workbook.xml': '<x/>' }))
    expect([xlsxFirst.format, xlsxFirst.mainPart]).toEqual(['xlsx', 'xl/workbook.xml'])
    const xlsb = await detectBytes(zip({ 'xl/workbook.bin': 'x', 'ppt/presentation.xml': PRES_EMPTY }))
    expect([xlsb.format, xlsb.mainPart]).toEqual(['xlsb', 'xl/workbook.bin'])
  })

  it('rethrows package relationship errors that are not skippable, naming the declared format', async () => {
    const tooDeep = buildPptx({ slides: [], extra: { '_rels/.rels': deepXml('Relationships') } })
    await expect(detectBytes(tooDeep)).rejects.toMatchObject({
      code: 'LIMIT_EXCEEDED',
      limit: 'maxXmlDepth',
      part: '_rels/.rels',
      format: 'pptx',
    })
    const tooBig = buildPptx({ slides: [], extra: { '_rels/.rels': `${PKG_RELS}${' '.repeat(5000)}` } })
    await expect(detectBytes(tooBig, true, { limits: { maxEntryBytes: 4096 } })).rejects.toMatchObject({
      code: 'LIMIT_EXCEEDED',
      limit: 'maxEntryBytes',
      part: '_rels/.rels',
      format: 'pptx',
    })
    await expect(detectBytes(tooBig, true, { limits: { maxTotalBytes: 4096 } })).rejects.toMatchObject({
      code: 'LIMIT_EXCEEDED',
      limit: 'maxTotalBytes',
      part: '_rels/.rels',
      format: 'pptx',
    })
    // A structural ZIP problem keeps its format.
    await expect(detectBytes(brokenRelsHeader())).rejects.toMatchObject({
      code: 'CORRUPT',
      part: '_rels/.rels',
      format: 'zip',
    })
  })

  it('detectFormat reads the package relationships too; a relationships part it cannot read counts as missing', async () => {
    const tooDeep = buildPptx({ slides: [], extra: { '_rels/.rels': deepXml('Relationships') } })
    expect(await detectFormat(tooDeep)).toBe('pptx')
    const tooBig = buildPptx({ slides: [], extra: { '_rels/.rels': `${PKG_RELS}${' '.repeat(5000)}` } })
    expect(await detectFormat(tooBig, { limits: { maxEntryBytes: 4096 } })).toBe('pptx')
    expect(await detectFormat(brokenRelsHeader())).toBe('pptx')
    // Without readable relationships, the main part is the one [Content_Types].xml declares.
    expect(await detectBytes(tooDeep, false)).toMatchObject({ format: 'pptx', mainPart: 'ppt/presentation.xml' })
    const ct =
      '<Types xmlns="http://schemas.openxmlformats.org/package/2006/content-types">' +
      `<Override PartName="/ppt/a.xml" ContentType="${PPTX_MAIN}"/>` +
      `<Override PartName="/ppt/b.xml" ContentType="${PPTX_MAIN}"/>` +
      '</Types>'
    const twoMains = zip({
      '[Content_Types].xml': ct,
      'ppt/a.xml': PRES_EMPTY,
      'ppt/b.xml': PRES_EMPTY,
      '_rels/.rels': officeDocumentRels('/ppt/b.xml'),
    })
    expect(await detectBytes(twoMains, false)).toMatchObject({ format: 'pptx', mainPart: 'ppt/b.xml' })
    expect(await detectBytes(twoMains, true)).toMatchObject({ format: 'pptx', mainPart: 'ppt/b.xml' })
  })

  it('names the most specific format known in a DocError that has none', async () => {
    // [Content_Types].xml and mimetype are read when only the container is known.
    const pptx = buildPptx({ slides: [] })
    for (const limit of ['maxEntryBytes', 'maxTotalBytes'] as const)
      await expect(detectBytes(pptx, true, { limits: { [limit]: 100 } })).rejects.toMatchObject({
        code: 'LIMIT_EXCEEDED',
        limit,
        part: '[Content_Types].xml',
        format: 'zip',
      })
    const odt = zip(
      { mimetype: ODT, 'META-INF/manifest.xml': `${MANIFEST_ENCRYPTED}${' '.repeat(5000)}` },
      { level: 0 },
    )
    for (const limit of ['maxEntryBytes', 'maxTotalBytes'] as const)
      await expect(detectBytes(odt, true, { limits: { [limit]: 10 } })).rejects.toMatchObject({
        code: 'LIMIT_EXCEEDED',
        limit,
        part: 'mimetype',
        format: 'zip',
      })
    // The manifest is read once the mimetype has named the format.
    for (const limit of ['maxEntryBytes', 'maxTotalBytes'] as const)
      await expect(detectBytes(odt, true, { limits: { [limit]: 4096 } })).rejects.toMatchObject({
        code: 'LIMIT_EXCEEDED',
        limit,
        part: 'META-INF/manifest.xml',
        format: 'odt',
      })
    // The rest of the error is kept: a DocError the inflateRaw hook throws stands for any such error.
    const cause = new Error('inner')
    const inflateRaw = () => {
      throw new DocError('LIMIT_EXCEEDED', 'boom', { part: 'p', limit: 'maxEntryBytes', cause })
    }
    const err = await detectBytes(pptx, true, { inflateRaw }).catch((e: unknown) => e)
    expect(err).toBeInstanceOf(DocError)
    expect(err).toMatchObject({ code: 'LIMIT_EXCEEDED', message: 'boom', part: 'p', limit: 'maxEntryBytes' })
    expect(err).toMatchObject({ format: 'zip' })
    expect((err as DocError).cause).toBe(cause)
  })

  it.each([
    ['application/vnd.oasis.opendocument.text', 'odt'],
    ['application/vnd.oasis.opendocument.spreadsheet', 'ods'],
    ['application/vnd.oasis.opendocument.presentation', 'odp'],
  ])('recognises the ODF mimetype %s', async (mimetype, format) => {
    const d = await detectBytes(zip({ mimetype, 'content.xml': '<x/>' }, { level: 0 }))
    expect(d).toEqual({ format, encrypted: false, inputFormat: format })
  })

  it.each([
    ['a template', 'application/vnd.oasis.opendocument.text-template'],
    ['a trailing newline', `${ODT}\n`],
    ['another case', ODT.toUpperCase()],
  ])('does not take a mimetype with %s for ODF', async (_, mimetype) => {
    expect(await detectFormat(zip({ mimetype }, { level: 0 }))).toBe('zip')
  })

  it('does not read a mimetype entry longer than every ODF type', async () => {
    const long = zip({ mimetype: ODT.padEnd(10_000, ' ') }, { level: 0 })
    expect(await detectBytes(long, true, { limits: { maxEntryBytes: 5000 } })).toEqual({
      format: 'zip',
      encrypted: false,
    })
  })

  it('reads the ODF mimetype only when no OOXML main part is found', async () => {
    const d = await detectBytes(zip({ mimetype: ODT, 'word/document.xml': '<w/>' }))
    expect(d.format).toBe('docx')
  })

  it('reads the ODF manifest only to check encryption', async () => {
    const encrypted = zip({ mimetype: ODT, 'META-INF/manifest.xml': MANIFEST_ENCRYPTED }, { level: 0 })
    expect(await detectBytes(encrypted, false)).toEqual({ format: 'odt', encrypted: false })
    expect(await detectFormat(encrypted)).toBe('odt')
    const deep = zip({ mimetype: ODT, 'META-INF/manifest.xml': deepXml('m') })
    await expect(detectBytes(deep)).rejects.toMatchObject({
      code: 'LIMIT_EXCEEDED',
      limit: 'maxXmlDepth',
      part: 'META-INF/manifest.xml',
      format: 'odt', // named by the mimetype
    })
    expect(await detectBytes(deep, false)).toEqual({ format: 'odt', encrypted: false })
    expect(await detectFormat(deep)).toBe('odt')
  })

  it('counts a missing or unreadable manifest as not encrypted', async () => {
    const plain = MANIFEST_ENCRYPTED.replace(/<manifest:encryption-data[\s\S]*<\/manifest:encryption-data>/, '')
    for (const files of [
      { mimetype: ODT },
      { mimetype: ODT, 'META-INF/manifest.xml': plain },
      { mimetype: ODT, 'META-INF/manifest.xml': '<manifest:manifest' },
      // the element must be in the manifest namespace
      { mimetype: ODT, 'META-INF/manifest.xml': '<manifest><encryption-data/></manifest>' },
    ])
      expect(await detectBytes(zip(files, { level: 0 }))).toEqual({
        format: 'odt',
        encrypted: false,
        inputFormat: 'odt',
      })
  })

  // MANIFEST_ENCRYPTED up to its encryption-data element, and that element's start tag.
  const beforeEncryptionData = MANIFEST_ENCRYPTED.slice(0, MANIFEST_ENCRYPTED.indexOf('<manifest:encryption-data'))
  const encryptionDataTag = MANIFEST_ENCRYPTED.slice(
    beforeEncryptionData.length,
    MANIFEST_ENCRYPTED.indexOf('>', beforeEncryptionData.length) + 1,
  )

  it('counts the file as encrypted once the manifest has shown encryption-data, whatever follows', async () => {
    // The parse is stopped from inside the handler, and detect still resolves normally.
    for (const [manifest, level] of [
      // malformed after the element: an encrypted file never goes to the converter (spec §8.5)
      [`${beforeEncryptionData}${encryptionDataTag}<undeclared:x/>`, 0],
      [`${beforeEncryptionData}${encryptionDataTag}<oops`, 0],
      [`${beforeEncryptionData}${encryptionDataTag}<oops`, 6],
      // too deep after the element: the parse stops at the element, so the depth is never reached
      [`${beforeEncryptionData}${encryptionDataTag}${'<x>'.repeat(600)}`, 0],
    ] as const)
      await expect(detectBytes(zip({ mimetype: ODT, 'META-INF/manifest.xml': manifest }, { level }))).resolves.toEqual({
        format: 'odt',
        encrypted: true,
        inputFormat: 'odt',
      })
  })

  it('counts a manifest that breaks before any encryption-data as not encrypted', async () => {
    const manifest = `${beforeEncryptionData}<undeclared:x/>${MANIFEST_ENCRYPTED.slice(beforeEncryptionData.length)}`
    expect(await detectBytes(zip({ mimetype: ODT, 'META-INF/manifest.xml': manifest }, { level: 0 }))).toEqual({
      format: 'odt',
      encrypted: false,
      inputFormat: 'odt',
    })
  })

  it('reports compound files with their encryption only when asked', async () => {
    expect(await detectBytes(cfb({ WordDocument: fib(true) }), false)).toEqual({ format: 'doc', encrypted: false })
    expect(await detectBytes(cfb({ EncryptedPackage: new Uint8Array(8) }), false)).toEqual({
      format: 'encrypted-ooxml',
      encrypted: true,
    })
    expect(await detectBytes(cfb({ Other: new Uint8Array(8) }))).toEqual({ format: 'cfb', encrypted: false })
  })

  it('rejects with the DocError of a broken container', async () => {
    const b = buildPptx({ slides: [{ shapes: '' }] })
    await expect(detectBytes(b.subarray(0, b.length - 30))).rejects.toMatchObject({ code: 'CORRUPT', format: 'zip' })
    await expect(detectBytes(cfb({ WordDocument: fib(false) }).subarray(0, 600))).rejects.toMatchObject({
      code: 'CORRUPT',
      format: 'cfb',
    })
    await expect(
      detectBytes(cfb({ WordDocument: fib(false) }), true, { limits: { maxTotalBytes: 100 } }),
    ).rejects.toMatchObject({ code: 'LIMIT_EXCEEDED', format: 'cfb' })
  })

  it('returns pdf, rtf and unknown after reading only the first bytes', async () => {
    for (const [text, format] of [
      ['%PDF-1.7 PK\x03\x04', 'pdf'],
      ['{\\rtf1 x}', 'rtf'],
      ['hello', 'unknown'],
    ] as const) {
      const bytes = enc(text)
      const reads: [number, number][] = []
      const source: ByteSource = {
        size: bytes.length,
        read: async (offset, length) => {
          reads.push([offset, length])
          return bytes.subarray(offset, offset + length)
        },
      }
      expect(await detect(source, ctx(), true)).toEqual({
        format,
        encrypted: false,
        ...(format === 'rtf' ? { inputFormat: 'rtf' } : {}),
      })
      expect(reads).toEqual([[0, Math.min(8, bytes.length)]])
    }
  })

  it('passes errors that are not document problems through unchanged', async () => {
    const failure = new Error('disk')
    const source: ByteSource = { size: 100, read: () => Promise.reject(failure) }
    await expect(detect(source, ctx(), true)).rejects.toBe(failure)
  })
})
