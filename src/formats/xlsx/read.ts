import { DocError } from '../../api/errors'
import { ByteBudget } from '../../core/budget'
import type { Ctx } from '../../core/context'
import { claim, readRelsOrSkip, readSecondary } from '../../core/part-policy'
import { type ResultBuilder, StopReading } from '../../core/result'
import type { FormatReader } from '../../core/run'
import type { OpcPackage } from '../../opc/package'
import { relsPartFor } from '../../opc/part-name'
import type { RelKind, Rels } from '../../opc/rels'
import { parseXml } from '../../xml/parse'
import { clip } from '../../xml/tokenizer'
import type { ZipEntry } from '../../zip/archive'
import { inflateEntry } from '../../zip/inflate'
import { SheetBuilder } from '../sheet/builder'
import type { NumFmt } from '../sheet/numfmt'
import { readDrawing } from './drawing'
import { type CellCtx, WorksheetReader } from './sheet'
import { SharedStringsReader } from './strings'
import { StylesReader } from './styles'
import { WorkbookReader, type WorkbookSheet } from './workbook'

/**
 * Reads a workbook (spec §8.4): its sheets in tab order (`x:sheets`), each numbered by its 1-based position in that
 * list, chart, dialog, macro and hidden sheets counted (XLSX-01, -26). The workbook part `mainPart`, its rels part and
 * the shared strings part are the main part: their errors fail the document, as they come (CORRUPT when one is
 * missing or broken, when the rels part is missing while sheets are listed, or when the workbook's root element is not
 * `x:workbook`; ENCRYPTED or LIMIT_EXCEEDED as the archive gives them). The styles part and a worksheet that cannot be
 * read are skipped with PART_SKIPPED (XLSX-35): without styles every cell is General.
 *
 * A sheet is followed only through an internal relationship of a sheet kind; any other, and a sheet without an `r:id`,
 * is skipped with a PART_SKIPPED warning on the workbook's rels part (one per part: ResultBuilder.skipPart). A chart
 * sheet is not opened: it gives an UNSUPPORTED_CONTENT warning, unless it is an excluded hidden sheet; dialog and macro
 * sheets are passed over. A worksheet is read into a SheetBuilder (its heading and its one table), then its drawing
 * (its drawing blocks, after the table: see SheetLoop.#readDrawing). A chart sheet, worksheet or drawing part named
 * again is not read again (spec §9, see claim): a read of an excluded hidden sheet, whose text is not output, only
 * keeps later such reads from reading the part. Either way every sheet keeps its number.
 *
 * The sheets are held as the workbook part is parsed while they are few and short (see WorkbookReader); past that the
 * part is parsed again once the shared strings and styles are read, and each sheet is read as it comes (see
 * readSheetsAgain), so a long list holds no more than a short one (spec §5.2). The parts are read in the same order
 * either way (the workbook, its relationships, the shared strings, the styles, then the sheets), so that a byte limit
 * or a broken part fails alike, and the output is the same.
 */
export const readXlsx: FormatReader = async (pkg, mainPart, out) => {
  const relsPart = relsPartFor(mainPart)
  const spent = pkg.ctx.bytes.totalBytes
  const reader = new WorkbookReader(mainPart)
  await pkg.parse(mainPart, reader)
  const { sheets, count, date1904 } = reader.workbook
  if (count > 0 && !pkg.has(relsPart))
    throw new DocError('CORRUPT', 'The workbook has no relationships part', { part: relsPart })
  const rels = await pkg.rels(mainPart)
  const maxChars = out.limits.maxOutputChars
  const strings = await readSharedStrings(pkg, rels, maxChars)
  const formats = await readStyles(pkg, rels, out)
  const loop = new SheetLoop(pkg, out, rels, relsPart, { strings, formats, date1904, maxChars })
  if (sheets === undefined) await readSheetsAgain(pkg, mainPart, spent, loop)
  else for (const sheet of sheets) if (!(await loop.read(sheet))) break
}

/**
 * The shared strings (XLSX-02) of the first internal `sharedStrings` relationship in `rels`, the workbook's; none
 * without one. The part is the main part: its errors pass (CORRUPT 'Part not found' when it is missing).
 */
async function readSharedStrings(pkg: OpcPackage, rels: Rels, maxChars: number): Promise<readonly string[]> {
  const rel = rels.first('sharedStrings')
  if (rel === undefined) return []
  const reader = new SharedStringsReader(rel.target, maxChars)
  await pkg.parse(rel.target, reader)
  return reader.strings
}

/**
 * The number format of each cell style (XLSX-04…06), of the first internal `styles` relationship in `rels`, the
 * workbook's; none without one, or when the part cannot be read (PART_SKIPPED, see readSecondary).
 */
async function readStyles(pkg: OpcPackage, rels: Rels, out: ResultBuilder): Promise<readonly NumFmt[]> {
  const rel = rels.first('styles')
  if (rel === undefined) return []
  let formats: readonly NumFmt[] = []
  await readSecondary(out, rel.target, async () => {
    const reader = new StylesReader(rel.target)
    await pkg.parse(rel.target, reader)
    formats = reader.formats()
  })
  return formats
}

/**
 * Parses the workbook part `part` of `pkg` again, giving each sheet to `loop` as it comes: the sheets the parser finds
 * in a chunk of the part are read before the next chunk is parsed, so only those are held. Once the output has
 * stopped, StopReading ends the parse: no sheet is read after that.
 *
 * The signal is checked as usual, but the bytes are charged to a budget of their own that starts where the
 * extraction's stood before the part was first parsed (`spent`), as readPptx does when it parses its slide list again:
 * the byte limits (spec §5.2) count the part once, and see it again as they first did, so the same bytes cannot cross
 * them, and an `inflateRaw` option is called with the same arguments. The sheets' own parts are charged to the
 * extraction's budget, as they are when the sheets were held.
 */
async function readSheetsAgain(pkg: OpcPackage, part: string, spent: number, loop: SheetLoop): Promise<void> {
  let found: WorkbookSheet[] = []
  const readFound = async (): Promise<void> => {
    const batch = found
    found = []
    for (const sheet of batch) if (!(await loop.read(sheet))) throw new StopReading()
  }
  const entry = pkg.zip.get(part) as ZipEntry
  const ctx: Ctx = { ...pkg.ctx, bytes: new ByteBudget(pkg.ctx.limits, spent) }
  const reader = new WorkbookReader(part, (sheet) => found.push(sheet))
  await parseXml(between(inflateEntry(pkg.zip, entry, ctx), readFound), reader, ctx, entry.name)
  // A guard: the tokenizer reports a tag once its '>' is read, so the last chunk's sheets were read above.
  await readFound()
}

/**
 * Yields the chunks of `chunks`; when the next one is asked for, awaits `fn` before it asks `chunks` for it. XLSB's
 * reader walks its sheet list again with it too.
 */
export async function* between(chunks: AsyncIterable<Uint8Array>, fn: () => Promise<void>): AsyncGenerator<Uint8Array> {
  for await (const chunk of chunks) {
    yield chunk
    await fn()
  }
}

/** The relationship kinds that name a sheet. */
export type SheetKind = Extract<
  RelKind,
  'worksheet' | 'chartsheet' | 'dialogsheet' | 'xlMacrosheet' | 'xlIntlMacrosheet'
>

/** Whether `kind` names a sheet: a workbook's relationship of any other kind, or none, leads to no sheet. */
export function isSheetKind(kind: RelKind | undefined): kind is SheetKind {
  return (
    kind === 'worksheet' ||
    kind === 'chartsheet' ||
    kind === 'dialogsheet' ||
    kind === 'xlMacrosheet' ||
    kind === 'xlIntlMacrosheet'
  )
}

/** Reads the sheets of a workbook one by one, in tab order (see readXlsx). */
class SheetLoop {
  readonly #pkg: OpcPackage
  readonly #out: ResultBuilder
  readonly #rels: Rels
  readonly #relsPart: string
  readonly #ctx: CellCtx
  /** The parts read into the output, and those read only to count an excluded hidden sheet (see claim). */
  readonly #seen = new Set<string>()
  readonly #probed = new Set<string>()
  /** The number of the sheet read last. */
  #number = 0

  constructor(pkg: OpcPackage, out: ResultBuilder, rels: Rels, relsPart: string, ctx: CellCtx) {
    this.#pkg = pkg
    this.#out = out
    this.#rels = rels
    this.#relsPart = relsPart
    this.#ctx = ctx
  }

  /** Reads `sheet`, the next sheet of the workbook; resolves to false, reading nothing, once the output has stopped. */
  async read(sheet: WorkbookSheet): Promise<boolean> {
    const out = this.#out
    if (out.stopped) return false
    const number = ++this.#number
    // A sheet that leads nowhere, or to a part read already, reads no part, so nothing else would yield or check the
    // signal.
    await this.#pkg.ctx.scheduler.tick()
    const { relId, hidden } = sheet
    if (relId === '') {
      out.skipPart(this.#relsPart, 'A sheet has no relationship id')
      return true
    }
    const rels = this.#rels
    const index = rels.indexOf(relId)
    const kind = rels.kindAt(index)
    if (!isSheetKind(kind)) {
      out.skipPart(this.#relsPart, `Relationship ${clip(relId)} not found or not a sheet`)
      return true
    }
    // Dialog and macro sheets are not read (XLSX-01).
    if (kind !== 'worksheet' && kind !== 'chartsheet') return true
    const part = rels.targetAt(index)
    const excluded = hidden && !out.includeHidden
    if (!claim(this.#pkg, part, this.#seen, excluded ? this.#probed : undefined)) return true
    if (kind === 'chartsheet') {
      // A chart sheet is not opened (XLSX-13); an excluded one is not seen at all.
      if (!excluded) out.warnUnsupported(part, 'chart')
      return true
    }
    await this.#readWorksheet(part, sheet, number, excluded)
    return true
  }

  /**
   * Reads the worksheet part `part` of `sheet`, numbered `number`, into a SheetBuilder: skipped with PART_SKIPPED when
   * it cannot be read, its blocks and counts with it (see readSecondary, whose rollback keeps the warnings given). So
   * the sheet's warnings are given once the part is parsed: the rich-value warning (warnRichValues), then end(), which
   * gives the formula warning and the hidden counts. Both follow the parse even when the reading stopped early
   * (StopReading: the output stopped, or an excluded hidden sheet was counted).
   * Then the sheet's drawing is read, unless the worksheet was skipped or the excluded hidden sheet was counted by a
   * cell (`probeFound`). Rejects with StopReading when the output stops while the drawing is read.
   */
  async #readWorksheet(part: string, sheet: WorkbookSheet, number: number, excluded: boolean): Promise<void> {
    const pkg = this.#pkg
    const out = this.#out
    const sb = new SheetBuilder(out, { name: sheet.name, number, hidden: sheet.hidden })
    const reader = new WorksheetReader(part, sb, out, this.#ctx, excluded)
    const read = await readSecondary(out, part, async () => {
      try {
        await pkg.parse(part, reader)
      } catch (err) {
        if (!(err instanceof StopReading)) throw err
      }
      reader.warnRichValues()
      // end() is synchronous and bounded by what is held (see SheetBuilder.end): the reading yields just before it.
      await pkg.ctx.scheduler.tick()
      sb.end()
    })
    if (read && !reader.probeFound) await this.#readDrawing(part, reader.drawingRelId, sb, sheet.hidden, excluded)
  }

  /**
   * Reads the drawing of the worksheet part `sheetPart` (XLSX-12), whose `x:drawing@r:id` is `relId`, after the
   * sheet's end(): its blocks follow the table (see readDrawing). Nothing is read without a `relId`. The relationship
   * is looked up in the sheet's rels part (readRelsOrSkip: one that cannot be read is PART_SKIPPED, the table stays;
   * none is found once the output has stopped) and followed only when it is internal and of kind `drawing`; otherwise
   * the sheet has no drawing, without a warning. A drawing part read before is not read again (claim): an excluded
   * hidden sheet's read is a probe (`probed`), which keeps later probes, not a later read into the output, from reading
   * it.
   */
  async #readDrawing(
    sheetPart: string,
    relId: string | undefined,
    sb: SheetBuilder,
    hidden: boolean,
    excluded: boolean,
  ): Promise<void> {
    const pkg = this.#pkg
    const out = this.#out
    if (relId === undefined) return
    const rel = (await readRelsOrSkip(pkg, out, sheetPart)).get(relId)
    if (rel?.kind !== 'drawing') return
    const seen = this.#seen
    const probed = this.#probed
    if (!claim(pkg, rel.target, seen, excluded ? probed : undefined)) return
    await readDrawing(rel.target, { pkg, out, sb, sheetHidden: hidden, seen, probed })
  }
}
