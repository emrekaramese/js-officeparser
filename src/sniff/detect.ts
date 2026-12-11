import { DocError } from '../api/errors'
import type { DetectedFormat, Limits } from '../api/types'
import type { Ctx } from '../core/context'
import { isSkippable } from '../core/part-policy'
import type { ByteSource } from '../io/source'
import { type OpcPackage, openPackage } from '../opc/package'
import type { Relationship } from '../opc/rels'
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
   * The main part of an OOXML file: its stored entry name, or the declared name when the archive lacks it. Only a
   * detection with `checkEncryption` (extract's) consults the package's officeDocument relationship; otherwise it is
   * the main part `[Content_Types].xml` declares, or the one at the standard path.
   */
  readonly mainPart?: string
}

type OoxmlFormat = 'docx' | 'xlsx' | 'xlsb' | 'pptx'
type OdfFormat = 'odt' | 'ods' | 'odp'

/** The content types of the main parts (spec §8.5), lower-cased: content types are compared ignoring case. */
const MAIN_TYPES: ReadonlyMap<string, OoxmlFormat> = new Map(
  (
    [
      [
        'docx',
        [
          'application/vnd.openxmlformats-officedocument.wordprocessingml.document.main+xml',
          'application/vnd.openxmlformats-officedocument.wordprocessingml.template.main+xml',
          'application/vnd.ms-word.document.macroEnabled.main+xml',
          'application/vnd.ms-word.template.macroEnabledTemplate.main+xml',
        ],
      ],
      [
        'xlsx',
        [
          'application/vnd.openxmlformats-officedocument.spreadsheetml.sheet.main+xml',
          'application/vnd.openxmlformats-officedocument.spreadsheetml.template.main+xml',
          'application/vnd.ms-excel.sheet.macroEnabled.main+xml',
          'application/vnd.ms-excel.template.macroEnabled.main+xml',
        ],
      ],
      ['xlsb', ['application/vnd.ms-excel.sheet.binary.macroEnabled.main']],
      [
        'pptx',
        [
          'application/vnd.openxmlformats-officedocument.presentationml.presentation.main+xml',
          'application/vnd.openxmlformats-officedocument.presentationml.slideshow.main+xml',
          'application/vnd.openxmlformats-officedocument.presentationml.template.main+xml',
          'application/vnd.ms-powerpoint.presentation.macroEnabled.main+xml',
          'application/vnd.ms-powerpoint.slideshow.macroEnabled.main+xml',
          'application/vnd.ms-powerpoint.template.macroEnabled.main+xml',
        ],
      ],
    ] as const
  ).flatMap(([format, types]) => types.map((type) => [type.toLowerCase(), format] as const)),
)

/** Where the main part is looked for when `[Content_Types].xml` declares none, in this order. */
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
 * - a ZIP archive is an OOXML file when `[Content_Types].xml` declares a main part (an Override with a main content
 *   type) or, failing that, when a main part is at its standard path; else an ODF file when its `mimetype` entry
 *   names one; else 'zip';
 * - a compound file is classified by the names under its root storage (see classifyCfb).
 *
 * `checkEncryption` is true for extract and false for detectFormat. With it, the password checks of doc, xls, ppt and
 * ODF files are made (the ODF manifest is read), and the main part of an OOXML file is taken from the package's
 * officeDocument relationship when that names a declared main part. Without it, only what spec §6 lists for
 * detectFormat is read: the central directory, `[Content_Types].xml` and, when needed, `mimetype`; the main part is
 * then the declared one. A secondary part (package relationships, `mimetype`, the manifest) that cannot be read for a
 * skippable reason (see isSkippable) counts as missing; the manifest is read only up to its first
 * `manifest:encryption-data`, which makes the file encrypted whatever follows.
 *
 * Rejects with the DocError of a structural problem (a broken ZIP archive or compound file, `[Content_Types].xml`
 * over a security limit, …); errors that are not document problems (input read errors, aborts) pass through. A
 * DocError found once the container is known names the most specific format known by then (spec §5.3): 'zip' or
 * 'cfb' for the container, else the format `[Content_Types].xml` or `mimetype` has named. One that already names a
 * format keeps it, so a structural ZIP problem stays 'zip'.
 */
export async function detect(source: ByteSource, ctx: Ctx, checkEncryption: boolean): Promise<Detection> {
  const kind = await readMagic(source)
  switch (kind) {
    case 'zip':
      return knownAs('zip', async () => detectZip(await readZip(source, ctx), ctx, checkEncryption))
    case 'cfb': {
      const { format, encrypted } = await classifyCfb(await openCfb(source, ctx), checkEncryption)
      return { format, encrypted }
    }
    default:
      return { format: kind, encrypted: false }
  }
}

async function detectZip(zip: ZipArchive, ctx: Ctx, checkEncryption: boolean): Promise<Detection> {
  const pkg = await openPackage(zip, ctx)
  const declared = declaredMain(pkg)
  if (declared !== undefined) {
    const { format, part } = declared
    // detectFormat reads only what spec §6 lists, and has no use for the main part: the relationships are for extract.
    const mainPart = checkEncryption ? ((await knownAs(format, () => startPart(pkg, format))) ?? part) : part
    return { format, encrypted: false, pkg, mainPart }
  }
  for (const [path, format] of STANDARD_PATHS) {
    const entry = zip.get(path)
    if (entry !== undefined) return { format, encrypted: false, pkg, mainPart: entry.name }
  }
  const odf = await odfFormat(zip, ctx)
  if (odf !== undefined)
    return { format: odf, encrypted: checkEncryption && (await knownAs(odf, () => isOdfEncrypted(zip, ctx))) }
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

function mainFormat(contentType: string | undefined): OoxmlFormat | undefined {
  return contentType === undefined ? undefined : MAIN_TYPES.get(contentType.toLowerCase())
}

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

/**
 * The stored name of the part the package's officeDocument relationship targets, when the archive has that part and
 * `[Content_Types].xml` declares it a main part of `format`. Package relationships that cannot be read for a
 * skippable reason count as missing; other errors are thrown.
 */
async function startPart(pkg: OpcPackage, format: OoxmlFormat): Promise<string | undefined> {
  let rels: readonly Relationship[]
  try {
    rels = await pkg.rels('')
  } catch (err) {
    if (isSkippable(err)) return undefined
    throw err
  }
  for (const r of rels) {
    if (r.external || r.kind !== 'officeDocument') continue
    const entry = pkg.zip.get(r.target)
    if (entry !== undefined && mainFormat(pkg.contentType(r.target)) === format) return entry.name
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
