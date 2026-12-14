import type { OpcPackage } from '../../opc/package'
import { MAX_HELD_CHARS, MAX_HELD_SHEETS } from '../xlsx/workbook'
import { BRT, type OnRecord, RecordBlock, readBinPart } from './records'

/** A sheet of the workbook, as a BrtBundleSh lists it. */
export interface XlsbSheetEntry {
  /** `strName`. */
  readonly name: string
  /** `strRelID`, the Id of its relationship from the workbook; undefined when it is the null string. */
  readonly relId: string | undefined
  /** `hsState` is not 0 (visible): hidden or very hidden. */
  readonly hidden: boolean
}

/** What was read of the workbook part (as Plan 3's Workbook). */
export interface XlsbWorkbook {
  /**
   * The sheets in tab order, when they were held: at most MAX_HELD_SHEETS of them and MAX_HELD_CHARS characters of
   * names and ids, and no `onSheet` was given. Undefined otherwise: none is held.
   */
  readonly sheets: readonly XlsbSheetEntry[] | undefined
  /** How many sheets the workbook lists, held or not. */
  readonly count: number
  /** Bit 0 of BrtWbProp: serial numbers count from 1904. */
  readonly date1904: boolean
}

/**
 * The records of a workbook part (`workbook.bin`), read as readRecords gives them to `onRecord`:
 * each BrtBundleSh inside the BundleShs block (BrtBeginBundleShs … BrtEndBundleShs) is a sheet, in tab order; one
 * outside it is not. The last BrtWbProp of the part gives `date1904`. Every other record gives nothing.
 *
 * The sheets are given to `onSheet` as they are read, when it is given; else they are held while they are few and
 * short (MAX_HELD_SHEETS, MAX_HELD_CHARS, as Plan 3's WorkbookReader holds them), and past that none is (see
 * XlsbWorkbook), so that what a long list holds does not grow with it (spec §5.2). A reader that walks the part again
 * to read the sheets as they come gives its own chunks and byte budget to readRecords with `onRecord`.
 *
 * The BundleShs block follows the rules of RecordBlock: a second one is CORRUPT (decision 15). Errors name `part`.
 */
export class WorkbookRecords {
  readonly #onSheet: ((sheet: XlsbSheetEntry) => void) | undefined
  readonly #list: RecordBlock
  #held: XlsbSheetEntry[] | undefined
  #heldChars = 0
  #count = 0
  #date1904 = false

  constructor(part: string, onSheet?: (sheet: XlsbSheetEntry) => void) {
    this.#onSheet = onSheet
    this.#list = new RecordBlock(BRT.BEGIN_BUNDLE_SHS, BRT.END_BUNDLE_SHS, part)
    this.#held = onSheet === undefined ? [] : undefined
  }

  readonly onRecord: OnRecord = (type, data) => {
    if (this.#list.step(type)) return true
    if (type === BRT.WB_PROP) this.#date1904 = (data.u32(0) & 1) !== 0
    else if (type === BRT.BUNDLE_SH && this.#list.open) {
      const hidden = data.u32(0) !== 0
      const rel = data.nullableWideString(8)
      // Decoded strings are new and own their memory (see RecordData): nothing larger stays alive through them.
      this.#add({ name: data.wideString(rel.end).text, relId: rel.text, hidden })
    }
    return true
  }

  /**
   * What was read; call it once the walk of the part ended. Throws DocError CORRUPT 'The part ends inside a BIFF12
   * block' when the BundleShs block is still open.
   */
  finish(): XlsbWorkbook {
    this.#list.finish()
    return { sheets: this.#held, count: this.#count, date1904: this.#date1904 }
  }

  #add(sheet: XlsbSheetEntry): void {
    this.#count++
    if (this.#onSheet !== undefined) {
      this.#onSheet(sheet)
      return
    }
    const held = this.#held
    if (held === undefined) return
    this.#heldChars += sheet.name.length + (sheet.relId?.length ?? 0)
    if (held.length === MAX_HELD_SHEETS || this.#heldChars > MAX_HELD_CHARS) this.#held = undefined
    else held.push(sheet)
  }
}

/**
 * Reads the workbook part `part` of `pkg` (see WorkbookRecords): the sheets, given to `onSheet` as they come when it
 * is given, else held while they are few and short; their count; and the 1904 flag. Rejects with the errors of
 * readBinPart (CORRUPT 'Part not found' when the part is missing) and with the CORRUPT of the BundleShs block.
 */
export async function readWorkbook(
  pkg: OpcPackage,
  part: string,
  onSheet?: (sheet: XlsbSheetEntry) => void,
): Promise<XlsbWorkbook> {
  const records = new WorkbookRecords(part, onSheet)
  await readBinPart(pkg, part, records.onRecord)
  return records.finish()
}
