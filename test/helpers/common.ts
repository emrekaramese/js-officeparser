import { DEFAULT_TABLE_TEXT, resolveOptions } from '../../src/api/options.ts'
import type { ExtractFailure, ExtractOptions, ExtractResult, ExtractSuccess } from '../../src/api/types.ts'
import { type Ctx, createCtx } from '../../src/core/context.ts'
import { tableLine } from '../../src/text/normalize.ts'
import { zip } from './zip.ts'

/** UTF-8 bytes of `s`. */
export function enc(s: string): Uint8Array {
  return new TextEncoder().encode(s)
}

/** UTF-16LE bytes of `s`, preceded by the byte order mark FF FE unless `bom` is false. */
export function utf16le(s: string, bom = true): Uint8Array {
  const start = bom ? 2 : 0
  const out = new Uint8Array(start + s.length * 2)
  if (bom) out.set([0xff, 0xfe])
  const view = new DataView(out.buffer)
  for (let i = 0; i < s.length; i++) view.setUint16(start + i * 2, s.charCodeAt(i), true)
  return out
}

/** The parts joined into one new buffer. */
export function concat(...parts: Uint8Array[]): Uint8Array {
  const out = new Uint8Array(parts.reduce((n, p) => n + p.length, 0))
  let at = 0
  for (const p of parts) {
    out.set(p, at)
    at += p.length
  }
  return out
}

/**
 * `text`, written with ' | ' between the cells of each table row, as the default table text format writes it. For
 * expectations whose cells hold none of '|', ',' and '"'.
 */
export function tt(text: string): string {
  return text
    .split('\n')
    .map((line) => tableLine(line.split(' | '), DEFAULT_TABLE_TEXT))
    .join('\n')
}

/** A fresh extraction context for `opts` (defaults when omitted). */
export function ctx(opts?: ExtractOptions): Ctx {
  return createCtx(resolveOptions(opts ?? {}))
}

/** A `[Content_Types].xml` with the usual defaults and a single override giving `part` the type `contentType`. */
export function ctFor(part: string, contentType: string): string {
  const name = part.startsWith('/') ? part : `/${part}`
  return (
    '<?xml version="1.0" encoding="UTF-8" standalone="yes"?>' +
    '<Types xmlns="http://schemas.openxmlformats.org/package/2006/content-types">' +
    '<Default Extension="rels" ContentType="application/vnd.openxmlformats-package.relationships+xml"/>' +
    '<Default Extension="xml" ContentType="application/xml"/>' +
    `<Override PartName="${name}" ContentType="${contentType}"/>` +
    '</Types>'
  )
}

/** The content type of the main part of a Word document (.docx). */
export const DOCX_MAIN = 'application/vnd.openxmlformats-officedocument.wordprocessingml.document.main+xml'

/** The content type of the main part of an Excel workbook (.xlsx). */
const XLSX_MAIN = 'application/vnd.openxmlformats-officedocument.spreadsheetml.sheet.main+xml'

/** An ODF `META-INF/manifest.xml` as LibreOffice writes it for a password-protected text document. */
export const MANIFEST_ENCRYPTED: string =
  '<?xml version="1.0" encoding="UTF-8"?>' +
  '<manifest:manifest xmlns:manifest="urn:oasis:names:tc:opendocument:xmlns:manifest:1.0" manifest:version="1.3">' +
  '<manifest:file-entry manifest:full-path="/" manifest:version="1.3" manifest:media-type="application/vnd.oasis.opendocument.text"/>' +
  '<manifest:file-entry manifest:full-path="content.xml" manifest:media-type="text/xml" manifest:size="3172">' +
  '<manifest:encryption-data manifest:checksum-type="urn:oasis:names:tc:opendocument:xmlns:manifest:1.0#sha256-1k" manifest:checksum="Zm9v">' +
  '<manifest:algorithm manifest:algorithm-name="http://www.w3.org/2001/04/xmlenc#aes256-cbc" manifest:initialisation-vector="YmFy"/>' +
  '<manifest:start-key-generation manifest:start-key-generation-name="http://www.w3.org/2000/09/xmldsig#sha256" manifest:key-size="32"/>' +
  '<manifest:key-derivation manifest:key-derivation-name="PBKDF2" manifest:key-size="32" manifest:iteration-count="100000" manifest:salt="YmF6"/>' +
  '</manifest:encryption-data>' +
  '</manifest:file-entry>' +
  '</manifest:manifest>'

/** An ODF package of type `mimetype` (stored entries, `mimetype` first) whose manifest marks its content encrypted. */
export function encryptedOdf(mimetype: string): Uint8Array {
  const manifest = MANIFEST_ENCRYPTED.replace('application/vnd.oasis.opendocument.text', mimetype)
  return zip({ mimetype, 'META-INF/manifest.xml': manifest }, { level: 0 })
}

/** The smallest .docx: `[Content_Types].xml` declaring the main part, and a main part with one paragraph. */
export function minimalDocx(): Uint8Array {
  return zip({
    '[Content_Types].xml': ctFor('word/document.xml', DOCX_MAIN),
    'word/document.xml':
      '<?xml version="1.0" encoding="UTF-8" standalone="yes"?>' +
      '<w:document xmlns:w="http://schemas.openxmlformats.org/wordprocessingml/2006/main">' +
      '<w:body><w:p><w:r><w:t>Hello</w:t></w:r></w:p></w:body>' +
      '</w:document>',
  })
}

/** The smallest .xlsx: `[Content_Types].xml` declaring the main part, and a workbook without sheets. */
export function minimalXlsx(): Uint8Array {
  return zip({
    '[Content_Types].xml': ctFor('xl/workbook.xml', XLSX_MAIN),
    'xl/workbook.xml':
      '<?xml version="1.0" encoding="UTF-8" standalone="yes"?>' +
      '<workbook xmlns="http://schemas.openxmlformats.org/spreadsheetml/2006/main"><sheets/></workbook>',
  })
}

/** The content type of the main part of an Excel binary workbook (.xlsb). */
export const XLSB_MAIN = 'application/vnd.ms-excel.sheet.binary.macroEnabled.main'

/**
 * The smallest .xlsb: `[Content_Types].xml` declaring the main part, and a workbook of BrtBeginBook, BrtBeginBundleShs,
 * BrtEndBundleShs and BrtEndBook, each with an empty body.
 */
export function minimalXlsb(): Uint8Array {
  return zip({
    '[Content_Types].xml': ctFor('xl/workbook.bin', XLSB_MAIN),
    'xl/workbook.bin': Uint8Array.of(0x83, 1, 0, 0x8f, 1, 0, 0x90, 1, 0, 0x84, 1, 0),
  })
}

/** Narrows `r` to a success; fails the test, showing the result, when it is not one. */
export function asSuccess(r: ExtractResult): ExtractSuccess {
  if (r.status === 'error') return expect.fail(`Expected a successful result, got ${JSON.stringify(r)}`)
  return r
}

/** Narrows `r` to a failure; fails the test, showing the result, when it is not one. */
export function asFailure(r: ExtractResult): ExtractFailure {
  if (r.status !== 'error') return expect.fail(`Expected a failed result, got ${JSON.stringify(r)}`)
  return r
}

/** A ReadableStream that enqueues `chunks` as they are, then closes. */
export function streamOf(chunks: readonly Uint8Array[]): ReadableStream<Uint8Array> {
  return new ReadableStream<Uint8Array>({
    start(c) {
      for (const x of chunks) c.enqueue(x)
      c.close()
    },
  })
}

/** Splits `bytes` at the given lengths, in turn, then keeps the rest as the last chunk. */
export function split(bytes: Uint8Array, lengths: readonly number[]): Uint8Array[] {
  const out: Uint8Array[] = []
  let at = 0
  for (const n of lengths) {
    if (at >= bytes.length) break
    out.push(bytes.slice(at, at + n))
    at += n
  }
  if (at < bytes.length) out.push(bytes.slice(at))
  return out
}
