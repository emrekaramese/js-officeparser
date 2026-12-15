import { DocError } from '../api/errors'
import type { DetectedFormat, InputFormat, Limits } from '../api/types'
import type { Ctx } from '../core/context'
import { isSkippable } from '../core/part-policy'
import type { ByteSource } from '../io/source'
import { type OpcPackage, openPackage } from '../opc/package'
import type { Rels } from '../opc/rels'
import { NS } from '../xml/namespaces'
import { parseXml, type XmlHandler, type XmlName } from '../xml/parse'
import { readZip, type ZipArchive } from '../zip/archive'
import { inflateEntry, readEntryBytes } from '../zip/inflate'
import { classifyCfb, openCfb } from './cfb'
import { readMagic } from './magic'

/** What a file is, as told from its content (spec §8.5). */
export interface Detection {
  readonly format: DetectedFormat
  /**
   * Whether the file is password-protected: always for `encrypted-ooxml`; for a doc, xls, ppt or ODF file only
   * when detect was asked to check encryption.
   */
  readonly encrypted: boolean
  /** The package of an OOXML file (docx, xlsx, pptx, xlsb). */
  readonly pkg?: OpcPackage
  /**
   * The main part of an OOXML file: its stored entry name, or the declared name when the archive lacks it. It is the
   * part the package's officeDocument relationship targets when the archive has it and its content type is a main one;
   * else the main part `[Content_Types].xml` declares, or the one at the standard path.
   */
  readonly mainPart?: string
  /**
   * What kind of file it is (docx, dotm, xlsb, doc, odt, rtf, …). Set only when detect was asked to check encryption,
   * and not for pdf, zip, cfb, unknown and encrypted-ooxml.
   */
  readonly inputFormat?: InputFormat
  /** Set from Plan 6 on: the old version (`'Excel 5.0/95'`, …) of a file without a native reader. */
  readonly oldVersion?: string
}

type OoxmlFormat = 'docx' | 'xlsx' | 'xlsb' | 'pptx'
type OdfFormat = 'odt' | 'ods' | 'odp'

/**
 * The content types of the main parts (spec §8.5), lower-cased as content types are compared ignoring case: each maps to
 * the family (the reader that reads the file) and to the input format it names.
 */
const MAIN_TYPES: ReadonlyMap<string, readonly [family: OoxmlFormat, input: InputFormat]> = new Map([
  ['application/vnd.openxmlformats-officedocument.wordprocessingml.document.main+xml', ['docx', 'docx']],
  ['application/vnd.openxmlformats-officedocument.wordprocessingml.template.main+xml', ['docx', 'dotx']],
  ['application/vnd.ms-word.document.macroenabled.main+xml', ['docx', 'docm']],
  ['application/vnd.ms-word.template.macroenabledtemplate.main+xml', ['docx', 'dotm']],
  ['application/vnd.openxmlformats-officedocument.spreadsheetml.sheet.main+xml', ['xlsx', 'xlsx']],
  ['application/vnd.openxmlformats-officedocument.spreadsheetml.template.main+xml', ['xlsx', 'xltx']],
  ['application/vnd.ms-excel.sheet.macroenabled.main+xml', ['xlsx', 'xlsm']],
  ['application/vnd.ms-excel.template.macroenabled.main+xml', ['xlsx', 'xltm']],
  ['application/vnd.ms-excel.sheet.binary.macroenabled.main', ['xlsb', 'xlsb']],
  ['application/vnd.ms-excel.main', ['xlsb', 'xlsb']],
  ['application/vnd.ms-excel.addin.macroenabled.main+xml', ['xlsx', 'xlam']],
  ['application/vnd.openxmlformats-officedocument.presentationml.presentation.main+xml', ['pptx', 'pptx']],
  ['application/vnd.openxmlformats-officedocument.presentationml.slideshow.main+xml', ['pptx', 'ppsx']],
  ['application/vnd.openxmlformats-officedocument.presentationml.template.main+xml', ['pptx', 'potx']],
  ['application/vnd.ms-powerpoint.presentation.macroenabled.main+xml', ['pptx', 'pptm']],
  ['application/vnd.ms-powerpoint.slideshow.macroenabled.main+xml', ['pptx', 'ppsm']],
  ['application/vnd.ms-powerpoint.template.macroenabled.main+xml', ['pptx', 'potm']],
  ['application/vnd.ms-powerpoint.addin.macroenabled.main+xml', ['pptx', 'ppam']],
])

/**
 * Where the main part is looked for when neither the officeDocument relationship nor `[Content_Types].xml` names one,
 * in this order.
 */
const STANDARD_PATHS: readonly (readonly [string, OoxmlFormat])[] = [
  ['word/document.xml', 'docx'],
  ['xl/workbook.xml', 'xlsx'],
  ['xl/workbook.bin', 'xlsb'],
  ['ppt/presentation.xml', 'pptx'],
]

/** The ODF `mimetype` entry: its whole content is the media type, compared exactly. */
const MIMETYPE = 'mimetype'
const ODF_TYPES: ReadonlyMap<string, OdfFormat> = new Map([
  ['application/vnd.oasis.opendocument.text', 'odt'],
  ['application/vnd.oasis.opendocument.spreadsheet', 'ods'],
  ['application/vnd.oasis.opendocument.presentation', 'odp'],
])
/** A longer `mimetype` entry cannot name an ODF type, so it is not read. The types are ASCII: one byte a character. */
const MAX_MIMETYPE_LENGTH = Math.max(...Array.from(ODF_TYPES.keys(), (type) => type.length))
const MANIFEST = 'META-INF/manifest.xml'

const mimetypeDecoder = new TextDecoder()

/**
 * Tells what `source` is from its content (spec §8.5): the first bytes pick the container, then
 * - a ZIP archive is an OOXML file when the package's officeDocument relationship (`_rels/.rels`) targets a part the
 *   archive has whose content type is a main one (its Override, else the Default of its extension), the first such
 *   relationship deciding the format and the main part; failing that, when `[Content_Types].xml` declares a main part
 *   (an Override with a main content type) or a main part is at its standard path; else an ODF file when its
 *   `mimetype` entry names one; else 'zip'. The relationships are read only when `[Content_Types].xml` or a standard
 *   path names a main part, or a Default gives a main content type: else no relationship could name one;
 * - a compound file is classified by the names under its root storage (see classifyCfb).
 *
 * `checkEncryption` is true for extract and false for detectFormat. With it, the password checks of doc, xls, ppt and
 * ODF files are made (the ODF manifest is read). Without it, only what detectFormat reads is read: the central
 * directory, `[Content_Types].xml`, the package relationships and, when needed, `mimetype`. Package relationships
 * that cannot be read count as missing: for extract when the reason is skippable (see isSkippable), for detectFormat
 * for any DocError but UNSUPPORTED_RUNTIME. A `mimetype` entry or a manifest that cannot be read for a skippable reason
 * counts as missing; the manifest is read only up to its first `manifest:encryption-data`, which makes the file
 * encrypted whatever follows.
 *
 * Rejects with the DocError of a structural problem (a broken ZIP archive or compound file, `[Content_Types].xml`
 * over a security limit, …); errors that are not document problems (input read errors, aborts) pass through. A
 * DocError found once the container is known names the most specific format known by then (spec §5.3): 'zip' or
 * 'cfb' for the container, else the format `[Content_Types].xml` or the standard path has named ('zip' for an error
 * of the package relationships when neither has named one), else the one `mimetype` has named. One that already names
 * a format keeps it, so a structural ZIP problem stays 'zip'.
 */
export async function detect(source: ByteSource, ctx: Ctx, checkEncryption: boolean): Promise<Detection> {
  const kind = await readMagic(source)
  switch (kind) {
    case 'zip':
      return knownAs('zip', async () => detectZip(await readZip(source, ctx), ctx, checkEncryption))
    case 'cfb': {
      const { format, encrypted } = await classifyCfb(await openCfb(source, ctx), checkEncryption)
      return checkEncryption && isCfbInput(format) ? { format, encrypted, inputFormat: format } : { format, encrypted }
    }
    default:
      return checkEncryption && kind === 'rtf'
        ? { format: kind, encrypted: false, inputFormat: 'rtf' }
        : { format: kind, encrypted: false }
  }
}

async function detectZip(zip: ZipArchive, ctx: Ctx, checkEncryption: boolean): Promise<Detection> {
  const pkg = await openPackage(zip, ctx)
  // What [Content_Types].xml or the standard paths name: the format of an error of the relationships, and the answer
  // when no officeDocument relationship names a main part.
  const fallback = declaredMain(pkg) ?? standardMain(zip)
  // A relationship names a main part only through a main content type. When nothing names an OOXML format and no
  // Default gives a main type either, the file is not OOXML (an ODF file, say) and its relationships are not read.
  const start =
    fallback !== undefined || mainDefault(pkg)
      ? await knownAs(fallback?.format ?? 'zip', () => startPart(pkg, checkEncryption))
      : undefined
  const main = start ?? fallback
  if (main !== undefined)
    return withInput(checkEncryption, pkg, { format: main.format, encrypted: false, pkg, mainPart: main.part })
  const odf = await odfFormat(zip, ctx)
  if (odf !== undefined) {
    if (!checkEncryption) return { format: odf, encrypted: false }
    return { format: odf, encrypted: await knownAs(odf, () => isOdfEncrypted(zip, ctx)), inputFormat: odf }
  }
  return { format: 'zip', encrypted: false }
}

/**
 * Runs a step of detection taken once the file is known to be `format`. A DocError it rejects with that names no
 * format (an XML or byte-budget limit, say) is rethrown naming `format`, with its code, message, part, limit and
 * cause, so the failure is reported with the most specific format known (spec §5.3). Other errors, and a DocError
 * that names a format, pass through unchanged.
 */
async function knownAs<T>(format: DetectedFormat, step: () => Promise<T>): Promise<T> {
  try {
    return await step()
  } catch (err) {
    if (!(err instanceof DocError) || err.format !== undefined) throw err
    const details: { part?: string; limit?: keyof Limits; format: DetectedFormat; cause?: unknown } = { format }
    if (err.part !== undefined) details.part = err.part
    if (err.limit !== undefined) details.limit = err.limit
    if ('cause' in err) details.cause = err.cause
    throw new DocError(err.code, err.message, details)
  }
}

function mainEntry(contentType: string | undefined): readonly [OoxmlFormat, InputFormat] | undefined {
  return contentType === undefined ? undefined : MAIN_TYPES.get(contentType.toLowerCase())
}

function mainFormat(contentType: string | undefined): OoxmlFormat | undefined {
  return mainEntry(contentType)?.[0]
}

/**
 * `detection` of an OOXML file with its input format when `checkEncryption`: the one its main part's content type names,
 * or the family's base format when that type is missing or belongs to another family.
 */
function withInput(checkEncryption: boolean, pkg: OpcPackage, detection: Detection): Detection {
  if (!checkEncryption) return detection
  const { format, mainPart } = detection
  const entry = mainPart === undefined ? undefined : mainEntry(pkg.contentType(mainPart))
  const inputFormat = entry !== undefined && entry[0] === format ? entry[1] : (format as InputFormat)
  return { ...detection, inputFormat }
}

const isCfbInput = (format: DetectedFormat): format is 'doc' | 'xls' | 'ppt' =>
  format === 'doc' || format === 'xls' || format === 'ppt'

/**
 * The first Override of `[Content_Types].xml` with a main content type, preferring one whose part the archive has:
 * `pkg.overrides` holds an escaped PartName both decoded and as written, and only one spelling may be stored. When
 * no declared main part is stored, the first declared one is returned all the same: the declaration decides the
 * format, and reading the missing part fails later (spec §5.3). The part is named as stored when it is.
 */
function declaredMain(pkg: OpcPackage): { readonly format: OoxmlFormat; readonly part: string } | undefined {
  let missing: { readonly format: OoxmlFormat; readonly part: string } | undefined
  for (const [part, contentType] of pkg.overrides) {
    const format = mainFormat(contentType)
    if (format === undefined) continue
    const entry = pkg.zip.get(part)
    if (entry !== undefined) return { format, part: entry.name }
    missing ??= { format, part }
  }
  return missing
}

/** Whether a Default element of `[Content_Types].xml` gives its extension a main content type. */
function mainDefault(pkg: OpcPackage): boolean {
  for (const contentType of pkg.defaults.values()) if (mainFormat(contentType) !== undefined) return true
  return false
}

/** The first main part at a standard path, named as stored. */
function standardMain(zip: ZipArchive): { readonly format: OoxmlFormat; readonly part: string } | undefined {
  for (const [path, format] of STANDARD_PATHS) {
    const entry = zip.get(path)
    if (entry !== undefined) return { format, part: entry.name }
  }
  return undefined
}

/**
 * The format and the stored name of the main part the package's officeDocument relationships name: the first of them,
 * in document order, whose target the archive has and whose content type (its Override, else the Default of its
 * extension) is a main one. Undefined when none does. Package relationships that cannot be read count as missing:
 * when `strict` (extract) for a skippable reason, other errors being thrown; otherwise (detectFormat) for any DocError
 * but UNSUPPORTED_RUNTIME, which says that no format can be named in this runtime. Errors that are not DocErrors
 * (input read errors, aborts) are thrown either way.
 */
async function startPart(
  pkg: OpcPackage,
  strict: boolean,
): Promise<{ readonly format: OoxmlFormat; readonly part: string } | undefined> {
  let rels: Rels
  try {
    rels = await pkg.rels('')
  } catch (err) {
    if (strict ? isSkippable(err) : err instanceof DocError && err.code !== 'UNSUPPORTED_RUNTIME') return undefined
    throw err
  }
  for (const r of rels.of('officeDocument')) {
    const entry = pkg.zip.get(r.target)
    const format = entry === undefined ? undefined : mainFormat(pkg.contentType(r.target))
    if (entry !== undefined && format !== undefined) return { format, part: entry.name }
  }
  return undefined
}

/** The ODF format the `mimetype` entry names; an entry that cannot be read for a skippable reason names none. */
async function odfFormat(zip: ZipArchive, ctx: Ctx): Promise<OdfFormat | undefined> {
  const entry = zip.get(MIMETYPE)
  if (entry === undefined || entry.uncompressedSize > MAX_MIMETYPE_LENGTH) return undefined
  let bytes: Uint8Array
  try {
    bytes = await readEntryBytes(zip, entry, ctx)
  } catch (err) {
    if (isSkippable(err)) return undefined
    throw err
  }
  return ODF_TYPES.get(mimetypeDecoder.decode(bytes))
}

/**
 * Whether `META-INF/manifest.xml` has a `manifest:encryption-data` element. The manifest is read only up to the first
 * one, which makes the file encrypted whatever follows (spec §8.5: an encrypted file never goes to the converter). A
 * missing manifest, or one that cannot be read for a skippable reason before such an element, says the file is not
 * encrypted; other errors are thrown.
 */
async function isOdfEncrypted(zip: ZipArchive, ctx: Ctx): Promise<boolean> {
  const entry = zip.get(MANIFEST)
  if (entry === undefined) return false
  try {
    await parseXml(inflateEntry(zip, entry, ctx), new EncryptionDataFinder(), ctx, entry.name)
  } catch (err) {
    if (err === ENCRYPTION_DATA_FOUND) return true
    if (isSkippable(err)) return false
    throw err
  }
  return false
}

/** Thrown by EncryptionDataFinder to stop the parse of the manifest; isOdfEncrypted catches exactly this object. */
const ENCRYPTION_DATA_FOUND = new Error('manifest:encryption-data found')

class EncryptionDataFinder implements XmlHandler {
  start(name: XmlName): void {
    if (name.ns === NS.manifest && name.local === 'encryption-data') throw ENCRYPTION_DATA_FOUND
  }

  end(): void {}

  text(): void {}
}
