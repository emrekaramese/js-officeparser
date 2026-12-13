import type { Cell } from '../../api/types'
import { type ResultBuilder, StopReading } from '../../core/result'
import { NS } from '../../xml/namespaces'
import { unexpectedRoot, type XmlAttrs, type XmlHandler, type XmlName } from '../../xml/parse'
import { MAX_COLUMNS, MAX_ROWS, type SheetBuilder } from '../sheet/builder'
import { GENERAL, type NumFmt, numberCell } from '../sheet/numfmt'
import { CellText } from './strings'

/** 1–3 ASCII letters, case-insensitive, A…XFD → 1…16384; anything else → undefined. */
export function columnOf(letters: string): number | undefined {
  if (letters.length === 0 || letters.length > 3) return undefined
  let column = 0
  for (let i = 0; i < letters.length; i++) {
    // ASCII letters only: `| 0x20` maps A…Z onto a…z and leaves a…z as they are.
    const c = letters.charCodeAt(i) | 0x20
    if (c < 0x61 || c > 0x7a) return undefined
    column = column * 26 + (c - 0x60)
  }
  return column <= MAX_COLUMNS ? column : undefined
}

/** The column of a cell ref (`B3`, `b3`): columnOf its leading ASCII letters; undefined when they are not a column. */
function refColumn(ref: string): number | undefined {
  let end = 0
  // A fourth letter already makes it no column: the rest is not scanned.
  while (end < 4 && end < ref.length && isLetter(ref.charCodeAt(end))) end++
  return columnOf(ref.slice(0, end))
}

function isLetter(c: number): boolean {
  const lower = c | 0x20
  return lower >= 0x61 && lower <= 0x7a
}

/**
 * An xsd:unsignedInt-like attribute: decimal digits after an optional '+', surrounding white space ignored; undefined
 * when absent or not one. A value above `max` reads as `max + 1`.
 */
function unsignedInt(value: string | undefined, max: number): number | undefined {
  if (value === undefined) return undefined
  const s = value.trim()
  let i = s.startsWith('+') ? 1 : 0
  if (i === s.length) return undefined
  let n = 0
  for (; i < s.length; i++) {
    const c = s.charCodeAt(i)
    if (c < 0x30 || c > 0x39) return undefined
    n = n * 10 + (c - 0x30)
  }
  return Math.min(n, max + 1)
}

/** The XSD double lexical form of a number (no INF or NaN): what a numeric cell's value must be (XLSX-03). */
const XSD_DOUBLE = /^[+-]?(\d+(\.\d*)?|\.\d+)([eE][+-]?\d+)?$/
/** The longest trimmed value read as a number; longer ones stay text. */
const MAX_NUMBER_CHARS = 64

/** What every worksheet of a workbook reads its cells with. */
export interface CellCtx {
  /** The shared strings (stored normalized, see SharedStringsReader). */
  readonly strings: readonly string[]
  /** The number format of each cell style, by its index (`c@s`). */
  readonly formats: readonly NumFmt[]
  readonly date1904: boolean
  /** limits.maxOutputChars: what a cell's text holds (see CellText). */
  readonly maxChars: number
}

/**
 * Reads a worksheet part (`x:worksheet`) into `sb` (XLSX-03, -07): the cells of `x:sheetData/x:row/x:c`, in document
 * order, each with its value. A root element other than `x:worksheet` is CORRUPT (the sheet is skipped). Nothing is
 * read ahead or allocated by `<dimension>`: rows are streamed and an empty cell is never given.
 *
 * A row's number is its `@r` when that is a positive integer, else the row before plus one (the first row 1). A cell's
 * column is that of the leading letters of its `@r` (columnOf), else the cell before in the row plus one (the first
 * cell 1); the digits of `@r` are ignored, the row comes from the row. `[Plan kararı]`
 *
 * A cell's value is the text of its `x:v` (CellText):
 * - no `t`, or `t="n"`: a number when the trimmed text is an XSD double of at most 64 characters that is finite,
 *   written by the format of the cell's style (numberCell); else the text as it is (`INF`, `NaN`) `[Plan kararı]`;
 * - `t="s"`: the shared string at the trimmed index, when it is an integer and there is one; else no cell;
 * - any other type: the text as it is (Görev 9 reads them).
 * A cell's style is `@s` (default 0, as in the schema); a style that is not an index, or that names no style, is
 * General.
 *
 * When `sb.cells` refuses a cell: once the output has stopped, reading stops (StopReading); in an excluded hidden
 * sheet (`excludedHidden`) that was its first filled cell, which counts the sheet, so reading stops too and probeFound
 * is set; otherwise the sheet was cut at a row (see SheetBuilder), and the later cells are skipped, while the rest of
 * the part is still parsed.
 */
export class WorksheetReader implements XmlHandler {
  readonly #part: string
  readonly #sb: SheetBuilder
  readonly #out: ResultBuilder
  readonly #ctx: CellCtx
  readonly #excludedHidden: boolean
  readonly #text: CellText
  #depth = 0
  /**
   * Whether the open element at depth 2 is an `x:sheetData`, the one at depth 3 an `x:row` in it, the one at depth 4 an
   * `x:c` in that, and the one at depth 5 an `x:v` in that. Each is set when an element of its depth starts: whatever
   * opens at a depth is inside the one open at the depth above, which started after the last one there ended.
   */
  #inData = false
  #inRow = false
  #inCell = false
  #inValue = false
  /** The number of the row read last, and the column of the cell read last in it; 0 before the first. */
  #row = 0
  #column = 0
  /** The open cell's `@t` (trimmed) and `@s`. */
  #type: string | undefined = undefined
  #style: string | undefined = undefined
  /** The sheet was cut: the later cells are skipped. */
  #cut = false
  #probeFound = false

  constructor(part: string, sb: SheetBuilder, out: ResultBuilder, ctx: CellCtx, excludedHidden: boolean) {
    this.#part = part
    this.#sb = sb
    this.#out = out
    this.#ctx = ctx
    this.#excludedHidden = excludedHidden
    this.#text = new CellText(ctx.maxChars)
  }

  /** True once an excluded hidden sheet showed its first filled cell (it then throws StopReading). */
  get probeFound(): boolean {
    return this.#probeFound
  }

  start(name: XmlName, attrs: XmlAttrs): void {
    const depth = ++this.#depth
    const x = name.ns === NS.x
    if (depth === 1) {
      if (!x || name.local !== 'worksheet') throw unexpectedRoot(name, this.#part)
    } else if (depth === 2) {
      this.#inData = x && name.local === 'sheetData'
    } else if (depth === 3) {
      this.#inRow = this.#inData && x && name.local === 'row'
      if (!this.#inRow) return
      const r = unsignedInt(attrs.get('r'), MAX_ROWS)
      this.#row = r !== undefined && r > 0 ? r : this.#row + 1
      this.#column = 0
    } else if (depth === 4) {
      this.#inCell = this.#inRow && x && name.local === 'c'
      if (!this.#inCell) return
      const r = attrs.get('r')
      this.#column = (r === undefined ? undefined : refColumn(r)) ?? this.#column + 1
      this.#type = attrs.get('t')?.trim()
      this.#style = attrs.get('s')
    } else if (depth === 5) {
      this.#inValue = this.#inCell && x && name.local === 'v'
    }
  }

  end(): void {
    if (this.#depth-- === 4 && this.#inCell) {
      this.#inCell = false
      this.#endCell()
    }
  }

  text(text: string): void {
    if (this.#inValue && this.#depth === 5 && !this.#cut) this.#text.append(text)
  }

  /** Gives the cell just read to the sheet builder, unless it has no value or the sheet was cut. */
  #endCell(): void {
    const text = this.#text
    if (this.#cut || text.empty) return
    const raw = text.take()
    let value: Cell
    let display: string
    if (this.#type === undefined || this.#type === 'n') {
      const trimmed = raw.trim()
      const n = trimmed.length <= MAX_NUMBER_CHARS && XSD_DOUBLE.test(trimmed) ? Number(trimmed) : Number.NaN
      if (Number.isFinite(n)) ({ value, display } = numberCell(n, this.#format(), this.#ctx.date1904))
      else value = display = raw
    } else if (this.#type === 's') {
      const strings = this.#ctx.strings
      const index = unsignedInt(raw, strings.length)
      if (index === undefined || index >= strings.length) return
      value = display = strings[index] as string
    } else {
      value = display = raw
    }
    if (this.#sb.cells(this.#row, this.#column, 1, value, display)) return
    if (this.#out.stopped) throw new StopReading()
    if (this.#excludedHidden) {
      this.#probeFound = true
      throw new StopReading()
    }
    this.#cut = true
  }

  /** The number format of the open cell's style: `@s` (default 0) when it names one, else General. */
  #format(): NumFmt {
    const formats = this.#ctx.formats
    const s = this.#style === undefined ? 0 : unsignedInt(this.#style, formats.length)
    return (s === undefined ? undefined : formats[s]) ?? GENERAL
  }
}
