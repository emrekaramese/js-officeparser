import type { Cell } from '../../api/types'
import type { ResultBuilder } from '../../core/result'
import type { OpcPackage } from '../../opc/package'
import { MAX_COLUMNS, MAX_ROWS, MIN_HELD_TEXT, type SheetBuilder } from '../sheet/builder'
import { errorText } from '../sheet/errors'
import { numberCell } from '../sheet/numfmt'
import { decodeRk } from '../sheet/rk'
import { BRT, type OnRecord, RecordBlock, type RecordData, readBinPart } from './records'
import { lf } from './strings'
import type { XlsbStyles } from './styles'

/** What every worksheet of a workbook reads its cells with. */
export interface SheetContext {
  readonly out: ResultBuilder
  /** The shared strings (stored as readSst stores them). */
  readonly sst: readonly string[]
  /** The number format of each cell style. */
  readonly styles: XlsbStyles
  readonly date1904: boolean
}

/** What a worksheet's walk found besides its cells, for the reader that reads the sheet's other parts. */
export interface SheetExtras {
  /** The relationship id of the first BrtDrawing with an id after SheetData; undefined when there is none. */
  readonly drawingRelId: string | undefined
  /** True once an excluded hidden sheet showed its first filled cell; the walk stopped there (spec §8.6). */
  readonly probeFound: boolean
  /**
   * The rich-value cells of the rows committed (see SheetRecords), for the sheet's one UNSUPPORTED_CONTENT warning of
   * kind 'richvalue', which readXlsb gives once the walk ended.
   */
  readonly richValues: number
}

/**
 * Reads the worksheet part `part` of `pkg` (`sheet<n>.bin`) into `sb`, as Plan 3's WorksheetReader reads an XLSX one
 * (see SheetRecords), and resolves to what it found besides the cells. Rejects with the errors of readBinPart (CORRUPT
 * 'Part not found' when the part is missing) and with the CORRUPT of the SheetData block (RecordBlock), unless the walk
 * stopped first.
 */
export async function readSheet(
  pkg: OpcPackage,
  part: string,
  sb: SheetBuilder,
  c: SheetContext,
  excludedHidden: boolean,
): Promise<SheetExtras> {
  const records = new SheetRecords(part, sb, c, excludedHidden)
  // An excluded hidden sheet is only probed for its first cell: the head of a large one is read.
  await readBinPart(pkg, part, records.onRecord, !excludedHidden)
  return records.finish()
}

/**
 * The records of a worksheet part, read as readRecords gives them to `onRecord` (spec §8.4): the cells inside the
 * SheetData block (BrtBeginSheetData … BrtEndSheetData), in record order, each given to the sheet builder with its
 * value. A cell record outside the block, and every record inside it that is neither a cell, a BrtRowHdr nor a
 * BrtValueMeta (shared and array formulas, cell metadata, unknown ones), gives nothing; AC and FRT blocks never reach
 * it (readRecords). Nothing is read ahead or allocated by a declared size: the records are streamed, and an empty cell
 * is never given. Formulas are never evaluated: a formula record carries its cached value, which is read as any cell's.
 *
 * A BrtRowHdr sets the row: its 0-based `rw` plus one, or none (0) past row 1,048,576, whose cells are dropped; and it
 * starts the row's columns again. A long cell record (1–11, 62) names its 0-based column (`col`) and style (the low 24
 * bits of `iStyleRef`), its value at offset 8; a short one (12–18, not in [MS-XLSB]: see BRT) is in the column after
 * the cell record before it in the row (column A after a BrtRowHdr), with its style first and its value at offset 4.
 * Every cell record moves the column, one that gives no cell too. A cell before any BrtRowHdr, or past column XFD,
 * is outside the sheet and is dropped, as the XLSX reader drops one past row 1,048,576 or column XFD. Cells and rows go
 * to the builder in the order they come, out of order ones included: the builder drops those (decision 11), as it does
 * for the XLSX reader.
 *
 * The value of a cell, by its record:
 * - RK (2, 13): decodeRk of the RkNumber; a double (5, 16) and a formula's number (9): the double. Written by the
 *   format of the cell's style (numberCell), unless it is not finite (an RK too: decodeRk may give Infinity or NaN),
 *   which gives no cell: a double has no text to keep, as XLSX keeps the text `INF`;
 * - shared string (7, 18): the entry at the index; no cell when there is none, counted for the sheet's CONTENT_SKIPPED
 *   warning of kind 'shared-string' as XLSX counts it (CEK-15, XLSB-7);
 * - string (6, 17) and a formula's string (8): the XLWideString, with lf (an empty one is no cell, as XLSX's `<v></v>`);
 *   rich string (62): the XLWideString of its RichStr after the flag byte, with lf: its runs and phonetic text are not
 *   read. `_xHHHH_` is kept as written (decision 13); nothing is trimmed. A text longer than max(maxOutputChars,
 *   MIN_HELD_TEXT) + 1 (once lf made it) goes to sb.tooLong, as XLSX gives one (see #string);
 * - Boolean (4, 15, 10): true when the byte is not 0, written `TRUE` and `FALSE`;
 * - error (3, 14, 11): its text (errorText), as value and as text form;
 * - blank (1, 12): no cell.
 *
 * Hidden content and merged cells are only given to the builder, which counts and applies them (spec §8.6): a
 * BrtColInfo (60) before BrtBeginSheetData with fHidden hides its columns (later ones are ignored, as XLSX ignores an
 * `x:col` after the first cell; the builder swaps, clips or drops the range, as for XLSX); a BrtRowHdr with fDyZero
 * hides its row, before the row's cells; a BrtMergeCell (176) after BrtEndSheetData is merged (one with an index past
 * the sheet is ignored, a reversed one swapped by the builder), also once the sheet was cut. BrtWsFmtInfo (zeroHeight)
 * is not read, as XLSX does not read it.
 *
 * Rich values (XLSX-13), counted as Plan 3's WorksheetReader counts the cells with a `@vm`: a BrtValueMeta (50)
 * inside SheetData marks the next cell record as a rich-value cell (a picture in the cell, IMAGE(), a linked data type),
 * whose cached value (`#VALUE!`) is read as any cell's. The mark is spent by that record, whatever it gives, and dropped
 * by a BrtRowHdr. A marked cell inside the sheet is counted when the builder took it (or it gives no cell) and
 * sb.excludes does not leave it out. The count is held per row and committed when the row ends (at the next BrtRowHdr
 * or at BrtEndSheetData), so that a row cut in its middle (its cell refused, the row dropped whole) gives none, nor do
 * the cells after the cut, nor the row a stopped walk was in. readXlsb gives the committed count (richValues) as one
 * warning once the walk ended: a part that fails gives none.
 *
 * The relationship id of the first BrtDrawing after SheetData that has one (its XLNullableWideString is not the null
 * string) is kept: the sheet's drawing, which readXlsb reads once the part is read (drawingRelId).
 *
 * When `sb.cells` refuses a cell: once the output has stopped, the walk stops; in an excluded hidden sheet
 * (`excludedHidden`) that was its first filled cell, which counts the sheet, so the walk stops too and probeFound is
 * set; otherwise the sheet was cut at a row (see SheetBuilder), and the later cells are ignored while the rest of the
 * part is still walked. The SheetData block follows the rules of RecordBlock (a second one is CORRUPT, decision 15);
 * its end is checked once a walk that did not stop ends (finish).
 */
class SheetRecords {
  readonly #part: string
  readonly #sb: SheetBuilder
  readonly #c: SheetContext
  readonly #excludedHidden: boolean
  /** The most code units of a string cell's text held as written: max(maxOutputChars, MIN_HELD_TEXT) + 1 (#string). */
  readonly #maxHeld: number
  readonly #sheetData: RecordBlock
  /** The 1-based row of the last BrtRowHdr, 0 before the first and past row 1,048,576. */
  #row = 0
  /** The 0-based column of the last cell record in the row, -1 before its first. */
  #col = -1
  /** The sheet was cut: the later cells are ignored. */
  #cut = false
  /** The walk was stopped: the end of the part is not checked. */
  #stopped = false
  #probeFound = false
  /** BrtBeginSheetData was read: a BrtColInfo no longer counts, a BrtMergeCell and a BrtDrawing now do. */
  #dataOpened = false
  #drawingRelId: string | undefined = undefined
  /** A BrtValueMeta was read since the last cell record or BrtRowHdr: the next cell record is a rich-value cell. */
  #richValue = false
  /**
   * The rich-value cells of the row being read, not left out by sb.excludes: committed when the row ends (#endRow),
   * dropped when the sheet is cut in it.
   */
  #rowRichValues = 0
  /** The cells of the row being read that name no shared string, not left out by sb.excludes (see #rowRichValues). */
  #rowNoStrings = 0
  /** The cell record just read is a shared string whose index is past the table (see #resolve). */
  #noString = false
  /** The rich-value cells of the rows committed so far. */
  #richValues = 0
  /** The value of the cell just read and its text form (see #resolve). */
  #value: Cell = null
  #display = ''
  /** The value just read is the text of a string cell that no output can show (see #string): it goes to sb.tooLong. */
  #long = false

  constructor(part: string, sb: SheetBuilder, c: SheetContext, excludedHidden: boolean) {
    this.#part = part
    this.#sb = sb
    this.#c = c
    this.#excludedHidden = excludedHidden
    this.#maxHeld = Math.max(c.out.limits.maxOutputChars, MIN_HELD_TEXT) + 1
    this.#sheetData = new RecordBlock(BRT.BEGIN_SHEET_DATA, BRT.END_SHEET_DATA, part)
  }

  readonly onRecord: OnRecord = (type, data) => {
    const sheetData = this.#sheetData
    if (sheetData.step(type)) {
      if (type === BRT.BEGIN_SHEET_DATA) this.#dataOpened = true
      else this.#endRow()
      return true
    }
    if (!sheetData.open) {
      if (type === BRT.COL_INFO && !this.#dataOpened) this.#colInfo(data)
      else if (type === BRT.MERGE_CELL && this.#dataOpened) this.#mergeCell(data)
      else if (type === BRT.DRAWING && this.#dataOpened && this.#drawingRelId === undefined)
        this.#drawingRelId = data.nullableWideString(0).text
      return true
    }
    if (type === BRT.ROW_HDR) {
      this.#endRow()
      this.#richValue = false
      const rw = data.u32(0)
      this.#row = rw < MAX_ROWS ? rw + 1 : 0
      this.#col = -1
      // Before the row's first cell: sb.excludes then sees it hidden. fDyZero is bit 4 of the byte at offset 11.
      if (this.#row > 0 && (data.u8(11) & 0x10) !== 0) this.#sb.hideRow(this.#row)
      return true
    }
    if (type === BRT.VALUE_META) {
      this.#richValue = true
      return true
    }
    const short = type >= BRT.SHORT_BLANK && type <= BRT.SHORT_ISST
    if (!short && !(type >= BRT.CELL_BLANK && type <= BRT.FMLA_ERROR) && type !== BRT.CELL_RSTRING) return true
    const col = short ? this.#col + 1 : data.u32(0)
    this.#col = col
    const richValue = this.#richValue
    this.#richValue = false
    const row = this.#row
    if (this.#cut || row === 0 || col >= MAX_COLUMNS) return true
    const sb = this.#sb
    this.#noString = false
    this.#long = false
    if (this.#resolve(type, data, short ? 4 : 8) && !this.#give(row, col + 1)) return this.#refused()
    if ((richValue || this.#noString) && !sb.excludes(row, col + 1)) {
      if (richValue) this.#rowRichValues++
      if (this.#noString) this.#rowNoStrings++
    }
    return true
  }

  /**
   * What the walk found; call it once the walk ended. Throws DocError CORRUPT 'The part ends inside a BIFF12 block'
   * when it was not stopped and the SheetData block is still open.
   */
  finish(): SheetExtras {
    if (!this.#stopped) this.#sheetData.finish()
    return { drawingRelId: this.#drawingRelId, probeFound: this.#probeFound, richValues: this.#richValues }
  }

  /** A cell `sb.cells` refused: stops the walk, or cuts the sheet (see the class); false when the walk stops. */
  #refused(): boolean {
    if (this.#c.out.stopped) return this.#stop()
    if (this.#excludedHidden) {
      this.#probeFound = true
      return this.#stop()
    }
    this.#cut = true
    // The row is dropped whole: so are its rich-value cells and its cells that name no shared string.
    this.#rowRichValues = this.#rowNoStrings = 0
    return true
  }

  /**
   * Gives the cell just resolved to the sheet builder: to sb.tooLong when it is a string cell no output can show (see
   * #string), whose text is not kept past the cell; to sb.cells otherwise. False when the builder refuses it.
   */
  #give(row: number, column: number): boolean {
    if (!this.#long) return this.#sb.cells(row, column, 1, this.#value, this.#display)
    const taken = this.#sb.tooLong(row, column, this.#display)
    this.#value = null
    this.#display = ''
    return taken
  }

  /**
   * Commits the rich-value cells and the cells that name no shared string counted in the row just read, whose cells
   * the builder took (see #rowRichValues).
   */
  #endRow(): void {
    this.#richValues += this.#rowRichValues
    this.#rowRichValues = 0
    for (; this.#rowNoStrings > 0; this.#rowNoStrings--) this.#sb.sharedStringMissing(this.#part)
  }

  /**
   * A BrtColInfo before SheetData: hides its columns when fHidden (bit 0 of the byte at offset 16) is set. Each bound
   * reads as at most one past XFD, as XLSX's unsignedInt reads `@min` and `@max`; the builder swaps a reversed range,
   * clips the high end and ignores a range wholly past XFD.
   */
  #colInfo(data: RecordData): void {
    if ((data.u8(16) & 1) === 0) return
    this.#sb.hideColumns(Math.min(data.u32(0), MAX_COLUMNS) + 1, Math.min(data.u32(4), MAX_COLUMNS) + 1)
  }

  /**
   * A BrtMergeCell after SheetData (an RfX: rwFirst, rwLast, colFirst, colLast): ignored when an index is past the
   * sheet, as XLSX's parseRef rejects a ref outside it; otherwise given as is (the builder swaps a reversed range).
   */
  #mergeCell(data: RecordData): void {
    const firstRow = data.u32(0)
    const lastRow = data.u32(4)
    const firstColumn = data.u32(8)
    const lastColumn = data.u32(12)
    if (firstRow >= MAX_ROWS || lastRow >= MAX_ROWS || firstColumn >= MAX_COLUMNS || lastColumn >= MAX_COLUMNS) return
    this.#sb.merge(firstRow + 1, firstColumn + 1, lastRow + 1, lastColumn + 1)
  }

  #stop(): false {
    this.#stopped = true
    return false
  }

  /**
   * Sets #value and #display from the cell record of `type` whose value is at `at` in `data` (its style right before
   * it); false when it gives no cell (see the class).
   */
  #resolve(type: number, data: RecordData, at: number): boolean {
    switch (type) {
      case BRT.CELL_RK:
      case BRT.SHORT_RK:
        return this.#number(decodeRk(data.u32(at)), data, at)
      case BRT.CELL_REAL:
      case BRT.SHORT_REAL:
      case BRT.FMLA_NUM:
        return this.#number(data.f64(at), data, at)
      case BRT.CELL_ISST:
      case BRT.SHORT_ISST: {
        const text = this.#c.sst[data.u32(at)]
        if (text !== undefined) return this.#text(text)
        this.#noString = true
        return false
      }
      case BRT.CELL_ST:
      case BRT.SHORT_ST:
      case BRT.FMLA_STRING:
        return this.#string(data.wideString(at).text)
      case BRT.CELL_RSTRING:
        return this.#string(data.wideString(at + 1).text)
      case BRT.CELL_BOOL:
      case BRT.SHORT_BOOL:
      case BRT.FMLA_BOOL: {
        const b = data.u8(at) !== 0
        this.#value = b
        this.#display = b ? 'TRUE' : 'FALSE'
        return true
      }
      case BRT.CELL_ERROR:
      case BRT.SHORT_ERROR:
      case BRT.FMLA_ERROR:
        return this.#text(errorText(data.u8(at)))
      default:
        return false
    }
  }

  /**
   * Sets #value and #display to the number `n`, written by the format of the cell's style (the 4 bytes before `at`);
   * false when `n` is not finite.
   */
  #number(n: number, data: RecordData, at: number): boolean {
    if (!Number.isFinite(n)) return false
    const c = this.#c
    const cell = numberCell(n, c.styles.fmtOf(data.u32(at - 4) & 0xffffff), c.date1904)
    this.#value = cell.value
    this.#display = cell.display
    return true
  }

  /**
   * Sets #value and #display to the text of a string cell whose XLWideString is `raw`: lf of `raw`, every character
   * kept for `rows`. When that is longer than #maxHeld code units, no output can show it (its value in `rows` alone
   * passes maxOutputChars): #long is set and the cell goes to sb.tooLong, which cuts the sheet at it (decision 19), as
   * the XLSX reader does for a text longer than that once decoded (CellText). The lengths compared are those of the
   * decoded texts, so the same workbook gives the same result in both formats.
   */
  #string(raw: string): boolean {
    // An empty string is no cell, as in XLSX (which never gives an empty raw value).
    if (raw === '') return false
    const text = lf(raw)
    this.#long = text.length > this.#maxHeld
    return this.#text(text)
  }

  /** Sets #value and #display to `text`. */
  #text(text: string): true {
    this.#value = this.#display = text
    return true
  }
}
