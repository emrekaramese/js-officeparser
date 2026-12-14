import { DocError } from '../../api/errors'
import { ByteBudget } from '../../core/budget'
import type { Ctx } from '../../core/context'
import { claim, readRelsOrSkip, readSecondary } from '../../core/part-policy'
import { type ResultBuilder, StopReading } from '../../core/result'
import { type DocumentReader, type FormatReader, opcReader } from '../../core/run'
import type { OpcPackage } from '../../opc/package'
import { relsPartFor } from '../../opc/part-name'
import type { Rels } from '../../opc/rels'
import { clip } from '../../xml/tokenizer'
import type { ZipEntry } from '../../zip/archive'
import { inflateEntry } from '../../zip/inflate'
import { SheetBuilder } from '../sheet/builder'
import { readDrawing } from '../xlsx/drawing'
import { between, isSheetKind } from '../xlsx/read'
import { readRecords } from './records'
import { readSheet, type SheetContext, type SheetExtras } from './sheet'
import { readSst } from './strings'
import { GENERAL_STYLES, readStyles, type XlsbStyles } from './styles'
import { readWorkbook, WorkbookRecords, type XlsbSheetEntry } from './workbook'

/**
 * Reads an XLSB workbook (spec §8.4) as Plan 3's readXlsx reads an XLSX one, step for step, so that the same workbook
 * gives the same result in both formats, but for the names of its binary parts (`.bin` where XLSX has `.xml`) and the
 * message of a part that cannot be read, which names a fault of its own format: its sheets in tab order (BrtBundleSh),
 * each numbered by its 1-based position in that list, chart, dialog, macro and hidden sheets counted. The workbook part
 * `mainPart`, its rels part and the shared strings part are the main part: their errors fail the document, as they
 * come (CORRUPT when one is missing or broken, or when the rels part is missing while sheets are listed; ENCRYPTED or
 * LIMIT_EXCEEDED as the archive gives them). The styles part and a worksheet that cannot be read are skipped with
 * PART_SKIPPED: without styles every cell is General. Only the first internal `sharedStrings` and `styles`
 * relationships are read; external ones never are.
 *
 * A sheet is followed only through an internal relationship of a sheet kind (isSheetKind); any other, and a sheet
 * without a relationship id (the null string or ''), is skipped with a PART_SKIPPED warning on the workbook's rels part
 * (one per part: ResultBuilder.skipPart). A chart sheet is not opened: it gives an UNSUPPORTED_CONTENT warning of kind
 * 'chart' on its part, unless it is an excluded hidden sheet; dialog and macro sheets are passed over. A worksheet is
 * read into a SheetBuilder (its heading and its one table, see readSheet), then its drawing (its drawing blocks, after
 * the table: see SheetLoop.#readDrawing), whose part is XML, read by Plan 3's readDrawing as it is. A chart sheet,
 * worksheet or drawing part named again is not read again (spec §9, see claim): a read of an excluded hidden sheet,
 * whose text is not output, only keeps later such reads from reading the part. Either way every sheet keeps its
 * number.
 *
 * The sheets are held as the workbook part is walked while they are few and short (see WorkbookRecords); past that the
 * part is walked again once the shared strings and styles are read, and each sheet is read as it comes (see
 * readSheetsAgain), so a long list holds no more than a short one (spec §5.2). The parts are read in the same order
 * either way (the workbook, its relationships, the shared strings, the styles, then the sheets), so that a byte limit
 * or a broken part fails alike, and the output is the same. XLSB formulas always carry their value: no formula is
 * counted as missing its result.
 */
export const readXlsb: FormatReader = async (pkg, mainPart, out) => {
  const relsPart = relsPartFor(mainPart)
  const spent = pkg.ctx.bytes.totalBytes
  const { sheets, count, date1904 } = await readWorkbook(pkg, mainPart)
  if (count > 0 && !pkg.has(relsPart))
    throw new DocError('CORRUPT', 'The workbook has no relationships part', { part: relsPart })
  const rels = await pkg.rels(mainPart)
  const sst = await readSharedStrings(pkg, rels)
  const styles = await readCellStyles(pkg, rels, out)
  const loop = new SheetLoop(pkg, out, rels, relsPart, { out, sst, styles, date1904 })
  if (sheets === undefined) await readSheetsAgain(pkg, mainPart, spent, loop)
  else for (const sheet of sheets) if (!(await loop.read(sheet))) break
}

/** Reads the XLSB workbook of an OPC package (readXlsb); the core properties are the metadata. */
export const xlsbReader: DocumentReader = opcReader(readXlsb)

/**
 * The shared strings of the first internal `sharedStrings` relationship in `rels`, the workbook's; none without one.
 * The part is the main part: its errors pass (CORRUPT 'Part not found' when it is missing).
 */
async function readSharedStrings(pkg: OpcPackage, rels: Rels): Promise<readonly string[]> {
  const rel = rels.first('sharedStrings')
  return rel === undefined ? [] : readSst(pkg, rel.target)
}

/**
 * The number format of each cell style, of the first internal `styles` relationship in `rels`, the workbook's; every
 * cell General without one, or when the part cannot be read (PART_SKIPPED, see readSecondary).
 */
async function readCellStyles(pkg: OpcPackage, rels: Rels, out: ResultBuilder): Promise<XlsbStyles> {
  const rel = rels.first('styles')
  if (rel === undefined) return GENERAL_STYLES
  let styles = GENERAL_STYLES
  await readSecondary(out, rel.target, async () => {
    styles = await readStyles(pkg, rel.target)
  })
  return styles
}

/**
 * Walks the workbook part `part` of `pkg` again, giving each sheet to `loop` as it comes: the sheets the walk finds in a
 * chunk of the part are read before the next chunk is walked, so only those are held. Once the output has stopped,
 * StopReading ends the walk: no sheet is read after that, and the part's end is not checked.
 *
 * The signal is checked as usual, but the bytes are charged to a budget of their own that starts where the
 * extraction's stood before the part was first walked (`spent`), as readXlsx does when it parses its sheet list again:
 * the byte limits (spec §5.2) count the part once, and see it again as they first did, so the same bytes cannot cross
 * them, and an `inflateRaw` option is called with the same arguments. The sheets' own parts are charged to the
 * extraction's budget, as they are when the sheets were held.
 */
async function readSheetsAgain(pkg: OpcPackage, part: string, spent: number, loop: SheetLoop): Promise<void> {
  let found: XlsbSheetEntry[] = []
  const readFound = async (): Promise<void> => {
    const batch = found
    found = []
    for (const sheet of batch) if (!(await loop.read(sheet))) throw new StopReading()
  }
  const entry = pkg.zip.get(part) as ZipEntry
  const ctx: Ctx = { ...pkg.ctx, bytes: new ByteBudget(pkg.ctx.limits, spent) }
  const records = new WorkbookRecords(part, (sheet) => found.push(sheet))
  await readRecords(between(inflateEntry(pkg.zip, entry, ctx), readFound), entry.name, ctx, records.onRecord)
  // A guard: a record is given once its last byte is read, so the last chunk's sheets were read above.
  await readFound()
  records.finish()
}

/** Reads the sheets of a workbook one by one, in tab order (see readXlsb), as Plan 3's SheetLoop does. */
class SheetLoop {
  readonly #pkg: OpcPackage
  readonly #out: ResultBuilder
  readonly #rels: Rels
  readonly #relsPart: string
  readonly #ctx: SheetContext
  /** The parts read into the output, and those read only to count an excluded hidden sheet (see claim). */
  readonly #seen = new Set<string>()
  readonly #probed = new Set<string>()
  /** The number of the sheet read last. */
  #number = 0

  constructor(pkg: OpcPackage, out: ResultBuilder, rels: Rels, relsPart: string, ctx: SheetContext) {
    this.#pkg = pkg
    this.#out = out
    this.#rels = rels
    this.#relsPart = relsPart
    this.#ctx = ctx
  }

  /** Reads `sheet`, the next sheet of the workbook; resolves to false, reading nothing, once the output has stopped. */
  async read(sheet: XlsbSheetEntry): Promise<boolean> {
    const out = this.#out
    if (out.stopped) return false
    const number = ++this.#number
    // A sheet that leads nowhere, or to a part read already, reads no part, so nothing else would yield or check the
    // signal.
    await this.#pkg.ctx.scheduler.tick()
    const { relId, hidden } = sheet
    if (relId === undefined || relId === '') {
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
    // Dialog and macro sheets are not read.
    if (kind !== 'worksheet' && kind !== 'chartsheet') return true
    const part = rels.targetAt(index)
    const excluded = hidden && !out.includeHidden
    if (!claim(this.#pkg, part, this.#seen, excluded ? this.#probed : undefined)) return true
    if (kind === 'chartsheet') {
      // A chart sheet is not opened; an excluded one is not seen at all.
      if (!excluded) out.warnUnsupported(part, 'chart')
      return true
    }
    await this.#readWorksheet(part, sheet, number, excluded)
    return true
  }

  /**
   * Reads the worksheet part `part` of `sheet`, numbered `number`, into a SheetBuilder: skipped with PART_SKIPPED when
   * it cannot be read, its blocks and counts with it (see readSecondary, whose rollback keeps the warnings given). So
   * the sheet's warnings are given once the part is walked: the rich-value warning (one per worksheet, with the count
   * of SheetExtras.richValues), then end(), which gives the hidden counts. Both follow the walk even when it stopped
   * early (the output stopped, or an excluded hidden sheet was counted).
   * Then the sheet's drawing is read, unless the worksheet was skipped or the excluded hidden sheet was counted by a
   * cell (`probeFound`). Rejects with StopReading when the output stops while the drawing is read.
   */
  async #readWorksheet(part: string, sheet: XlsbSheetEntry, number: number, excluded: boolean): Promise<void> {
    const pkg = this.#pkg
    const out = this.#out
    const sb = new SheetBuilder(out, { name: sheet.name, number, hidden: sheet.hidden })
    let extras: SheetExtras | undefined
    const read = await readSecondary(out, part, async () => {
      extras = await readSheet(pkg, part, sb, this.#ctx, excluded)
      if (extras.richValues > 0) out.warnUnsupported(part, 'richvalue', extras.richValues)
      // end() is synchronous and bounded by what is held (see SheetBuilder.end): the reading yields just before it.
      await pkg.ctx.scheduler.tick()
      sb.end()
    })
    // No extras: the output had stopped before the part was read, so there is no drawing to read either.
    if (read && extras !== undefined && !extras.probeFound)
      await this.#readDrawing(part, extras.drawingRelId, sb, sheet.hidden, excluded)
  }

  /**
   * Reads the drawing of the worksheet part `sheetPart`, whose BrtDrawing names `relId`, after the sheet's end(), as
   * Plan 3's SheetLoop does: its blocks follow the table (see readDrawing). Nothing is read without a `relId`. The
   * relationship is looked up in the sheet's rels part (readRelsOrSkip: one that cannot be read is PART_SKIPPED, the
   * table stays; none is found once the output has stopped) and followed only when it is internal and of kind
   * `drawing`; otherwise the sheet has no drawing, without a warning. A drawing part read before is not read again
   * (claim): an excluded hidden sheet's read is a probe (`probed`), which keeps later probes, not a later read into the
   * output, from reading it.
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
