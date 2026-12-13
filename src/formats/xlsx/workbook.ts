import { NS } from '../../xml/namespaces'
import { unexpectedRoot, type XmlAttrs, type XmlHandler, type XmlName } from '../../xml/parse'
import { isTrue } from '../../xml/xsd'

/** A sheet of the workbook, as `x:sheets/x:sheet` lists it. */
export interface WorkbookSheet {
  /** `@name`; '' when it has none. */
  readonly name: string
  /** `@r:id`, the Id of its relationship from the workbook; '' when it has none. */
  readonly relId: string
  /** `@state` is `hidden` or `veryHidden`. */
  readonly hidden: boolean
}

/** What a WorkbookReader read of the workbook part. */
export interface Workbook {
  /**
   * The sheets in tab order, when they were held: at most MAX_HELD_SHEETS of them and MAX_HELD_CHARS characters of
   * names and ids, and no `onSheet` was given. Undefined otherwise: none is held.
   */
  readonly sheets: readonly WorkbookSheet[] | undefined
  /** How many sheets the workbook lists, held or not. */
  readonly count: number
  /** `x:workbookPr@date1904`: serial numbers count from 1904 (XLSX-30). */
  readonly date1904: boolean
}

/** The most sheets, and the most characters of their names and ids in all, a WorkbookReader holds (see Workbook). */
export const MAX_HELD_SHEETS = 1024
export const MAX_HELD_CHARS = 65_536

/**
 * Reads the workbook part (`x:workbook`, XLSX-01): `x:workbookPr@date1904` and the sheets of `x:sheets/x:sheet` in
 * tab order. A root element other than `x:workbook` is CORRUPT; whatever else the part holds (views, defined names,
 * calculation properties, revision data) gives nothing.
 *
 * The sheets are given to `onSheet` as they are read, when it is given; else they are held while they are few and
 * short (MAX_HELD_SHEETS, MAX_HELD_CHARS), as in any real workbook, and past that none is (see Workbook), so that what
 * a long list holds does not grow with it (spec §5.2). A state machine over the element depth, holding no stack.
 */
export class WorkbookReader implements XmlHandler {
  readonly #part: string
  readonly #onSheet: ((sheet: WorkbookSheet) => void) | undefined
  #depth = 0
  /** Whether the open element at depth 2 is an `x:sheets` (set when one of that depth starts). */
  #inSheets = false
  #held: WorkbookSheet[] | undefined
  #heldChars = 0
  #count = 0
  #date1904 = false

  constructor(part: string, onSheet?: (sheet: WorkbookSheet) => void) {
    this.#part = part
    this.#onSheet = onSheet
    this.#held = onSheet === undefined ? [] : undefined
  }

  get workbook(): Workbook {
    return { sheets: this.#held, count: this.#count, date1904: this.#date1904 }
  }

  start(name: XmlName, attrs: XmlAttrs): void {
    const depth = ++this.#depth
    const x = name.ns === NS.x
    if (depth === 1) {
      if (!x || name.local !== 'workbook') throw unexpectedRoot(name, this.#part)
    } else if (depth === 2) {
      this.#inSheets = x && name.local === 'sheets'
      // Of several, the last counts.
      if (x && name.local === 'workbookPr') this.#date1904 = isTrue(attrs.get('date1904'))
    } else if (depth === 3 && this.#inSheets && x && name.local === 'sheet') {
      const state = attrs.get('state')?.trim()
      this.#add({
        name: attrs.get('name') ?? '',
        relId: attrs.get('id', NS.r) ?? '',
        hidden: state === 'hidden' || state === 'veryHidden',
      })
    }
  }

  end(): void {
    this.#depth--
  }

  text(): void {}

  #add(sheet: WorkbookSheet): void {
    this.#count++
    if (this.#onSheet !== undefined) {
      this.#onSheet(sheet)
      return
    }
    const held = this.#held
    if (held === undefined) return
    this.#heldChars += sheet.name.length + sheet.relId.length
    if (held.length === MAX_HELD_SHEETS || this.#heldChars > MAX_HELD_CHARS) this.#held = undefined
    else held.push(sheet)
  }
}
