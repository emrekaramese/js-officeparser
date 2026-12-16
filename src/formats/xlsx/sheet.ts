import type { Cell } from '../../api/types'
import { type ResultBuilder, StopReading } from '../../core/result'
import { detach } from '../../core/strings'
import { NS } from '../../xml/namespaces'
import { unexpectedRoot, type XmlAttrs, type XmlHandler, type XmlName } from '../../xml/parse'
import { isTrue } from '../../xml/xsd'
import { MAX_COLUMNS, MAX_ROWS, MIN_HELD_TEXT, type SheetBuilder } from '../sheet/builder'
import { GENERAL, type NumFmt, numberCell } from '../sheet/numfmt'
import { CellText, TEXTLESS } from './strings'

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

/**
 * Letters then digits (`B3`, `b3`), row 1…1,048,576, column A…XFD; anything else → undefined: no letter or no digit,
 * anything after the digits, a sign, `$` or white space. Leading zeros are digits like any other (`A01` is A1).
 */
export function parseRef(ref: string): { readonly row: number; readonly column: number } | undefined {
  const letters = leadingLetters(ref)
  const column = columnOf(ref.slice(0, letters))
  if (column === undefined) return undefined
  let row = 0
  for (let i = letters; i < ref.length; i++) {
    const c = ref.charCodeAt(i)
    if (c < 0x30 || c > 0x39) return undefined
    row = row * 10 + (c - 0x30)
    if (row > MAX_ROWS) return undefined
  }
  return row === 0 ? undefined : { row, column }
}

/**
 * The column of a cell ref (`B3`, `b3`): columnOf its leading ASCII letters; MAX_COLUMNS + 1 when they name a column
 * past XFD (`XFE1`, `AAAA1`), which puts the cell outside the sheet; undefined when it has none (`1A`, `Ç1`, '').
 */
function refColumn(ref: string): number | undefined {
  const letters = leadingLetters(ref)
  return letters === 0 ? undefined : (columnOf(ref.slice(0, letters)) ?? MAX_COLUMNS + 1)
}

/**
 * How many ASCII letters `ref` starts with, counted up to four: a fourth already makes it a column past XFD, so the
 * rest is not scanned.
 */
function leadingLetters(ref: string): number {
  let end = 0
  while (end < 4 && end < ref.length && isLetter(ref.charCodeAt(end))) end++
  return end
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
/**
 * `[Plan kararı]` The text of a date cell (`t="d"`) that is read as a date: an xsd:date or xsd:dateTime, its seconds
 * and their fraction optional, with or without a time zone.
 */
const ISO_DATE = /^(\d{4})-(\d{2})-(\d{2})(T(\d{2}):(\d{2})(:(\d{2})(\.\d+)?)?)?(Z|[+-]\d{2}:\d{2})?$/
/** The longest trimmed value read as a number or a date; longer ones stay text. CellText holds that much as written. */
const MAX_PARSED_CHARS = MIN_HELD_TEXT
const MIDNIGHT = '00:00:00'

/**
 * The ISO text of a date cell's trimmed text `text` (XLSX-03, `[Plan kararı]`): `YYYY-MM-DD` when it has no time or
 * its time is midnight, else `YYYY-MM-DDTHH:mm:ss`; the fraction of a second and the time zone are dropped. Undefined
 * when it is not an ISO_DATE of at most 64 characters. The digits are not checked against the calendar.
 */
function isoDate(text: string): string | undefined {
  const m = text.length <= MAX_PARSED_CHARS ? ISO_DATE.exec(text) : null
  if (m === null) return undefined
  const date = `${m[1]}-${m[2]}-${m[3]}`
  const time = m[4] === undefined ? MIDNIGHT : `${m[5]}:${m[6]}:${m[8] ?? '00'}`
  return time === MIDNIGHT ? date : `${date}T${time}`
}

/** What every worksheet of a workbook reads its cells with. */
export interface CellCtx {
  /** The shared strings (stored normalized, see SharedStringsReader). */
  readonly strings: readonly string[]
  /** The number format of each cell style, by its index (`c@s`). */
  readonly formats: readonly NumFmt[]
  readonly date1904: boolean
  /** limits.maxOutputChars: what a cell's text holds (see CellText), at least MIN_HELD_TEXT. */
  readonly maxChars: number
}

/**
 * Reads a worksheet part (`x:worksheet`) into `sb` (XLSX-03, -07): the cells of `x:sheetData/x:row/x:c`, in document
 * order, each with its value. A root element other than `x:worksheet` is CORRUPT (the sheet is skipped). Nothing is
 * read ahead or allocated by `<dimension>`: rows are streamed and an empty cell is never given. Formulas are never
 * evaluated or expanded; only the cells, the hidden rows and columns and the merged ranges are read, nothing else of
 * the part (data validations, headers, extLst).
 *
 * Hidden rows and columns (XLSX-25, -36) and merged ranges (XLSX-08) are given to `sb`, which applies them. A row whose
 * `@hidden` is true (isTrue: `1`, or `true` as LibreOffice writes it) is given to sb.hideRow before its first cell, so
 * that sb.excludes sees it for every cell of the row. An `x:cols/x:col` whose `@hidden` is true is given to
 * sb.hideColumns when its `@min` and `@max` are both positive integers (one past XFD reads as the column after it, so
 * that sb.hideColumns clips the range, or ignores it when it lies wholly past XFD), and only before the first `x:c` of
 * `x:sheetData`: a later one, which the schema does not allow, is ignored. `[Plan kararı]` `x:sheetFormatPr@zeroHeight`
 * is not read: Excel still writes `hidden="1"` on each row it hides. An `x:mergeCells/x:mergeCell@ref` of two refs
 * `FIRST:LAST`, each one that parseRef reads, is given to sb.merge; any other (one ref, three, a ref outside the sheet)
 * is ignored. The `r:id` of the first `x:drawing` (a child of the root) that has one is kept: the sheet's drawing,
 * which readXlsx reads once the part is read (drawingRelId).
 *
 * A row's number is its `@r` when that is a positive integer, else the row before plus one (the first row 1). A cell's
 * column is that of the leading letters of its `@r` (columnOf), else, when `@r` is missing or starts with no ASCII
 * letter, the cell before in the row plus one (the first cell 1); the digits of `@r` are ignored, the row comes from
 * the row. `[Plan kararı]` A cell past row 1,048,576 or column XFD (`XFE1`, `AAAA1`) is outside the sheet and is
 * dropped (Global Constraints), warnings included; so are the cells without `@r` after it in its row, as the rows
 * after a row past the last one are.
 *
 * A cell has a cached value when it has an `x:v` or an `x:is`, even an empty one (Excel writes the `""` result of a
 * formula as `<v></v>`). Its text is that of its `x:v` (CellText); for an inline string, that of its `x:is`, read as a
 * shared string's entry is (its `x:t` elements, those of runs and of unknown elements included, none inside TEXTLESS
 * ones: no phonetic run), or that of its `x:v` when it has no `x:is`. An empty text is no cell. Its value, by its `@t`
 * (trimmed):
 * - none, or `n`: a number when the trimmed text is an XSD double of at most 64 characters that is finite, written by
 *   the format of the cell's style (numberCell); else the text as it is (`INF`, `NaN`) `[Plan kararı]`;
 * - `s`: the shared string at the trimmed index, when it is an integer and there is one; else no cell, counted for the
 *   sheet's CONTENT_SKIPPED warning of kind 'shared-string' (CEK-15) unless the value is white space only (no value,
 *   as `<v></v>`); an empty entry is an empty cell, not counted;
 * - `b`: true for `1` or `true`, false for `0` or `false` (trimmed), written `TRUE` and `FALSE` (XLSX-29); else no
 *   cell;
 * - `e`: the trimmed text (`#N/A`);
 * - `d`: the ISO text of the trimmed text when it is an ISO date (isoDate), else the text as it is `[Plan kararı]`;
 * - `str` and `inlineStr`, and a type not known: the text as it is, untrimmed (XLSX-15).
 * A cell's style is `@s` (default 0, as in the schema); a style that is not an index, or that names no style, is
 * General. A cell text longer than max(maxOutputChars, MIN_HELD_TEXT) + 1 once decoded is not held: CellText gives
 * its held form, which is not the text (blanks squeezed, deleted characters gone). No number, shared-string index,
 * Boolean or date is read from it: such a cell of type `s` names no shared string, of type `b` gives no cell, and every
 * other type gives the text, so the cell goes to sb.tooLong, which cuts the sheet at it (decision 19). The held form
 * only tells whether the cell is filled.
 *
 * XLSX-16: a cell with an `x:f` (a shared or array formula without text included) and no cached value is left empty,
 * and counted with sb.formulaResultMissing; one with a cached value gives that value. XLSX-13: a cell with a `@vm`
 * (rich value: a picture in the cell, IMAGE(), a linked data type) gives an UNSUPPORTED_CONTENT warning of kind
 * 'richvalue', and its cached value (`#VALUE!`) as any cell; `@cm` (dynamic-array metadata) is not read. A cell `s`
 * that names no shared string is counted with sb.sharedStringMissing. None is counted for a cell that sb.excludes
 * leaves out. All are counted per row and committed when the row ends, so that a row cut in its middle (its cell
 * refused, the row dropped whole) gives none, nor do the cells after the cut. A row the builder holds whole and leaves
 * out later still gives them: the one row held past maxCells that the table drops once the next row's first filled
 * cell cuts the sheet, and the rows end() drops; the sheet is then partial, with OUTPUT_TRUNCATED. The formulas are given to the builder as their rows end (it warns in end()), and the rich-value
 * cells of the committed rows by warnRichValues, once, after the part is parsed: a part that fails gives neither, as
 * the rollback of its blocks keeps warnings.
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
   * What the open element at depth 2 is: an `x:sheetData`, `x:cols` or `x:mergeCells`, or none of them (''). Whether
   * the one at depth 3 is an `x:row` in an `x:sheetData`, and the one at depth 4 an `x:c` in that; whether the one at
   * depth 5 is an `x:v` of that cell whose text is read, or an `x:is` of an inline string. Each is set when an element
   * of its depth starts: whatever opens at a depth is inside the one open at the depth above, which started after the
   * last one there ended.
   */
  #section: 'sheetData' | 'cols' | 'mergeCells' | '' = ''
  #inRow = false
  #inCell = false
  #inValue = false
  #inInline = false
  /**
   * In an inline string's `x:is`: the depth of the open `x:t` whose text is read, and that of the outermost open element
   * whose subtree gives no text (TEXTLESS); 0 when there is none.
   */
  #tDepth = 0
  #skipDepth = 0
  /** The number of the row read last, and the column of the cell read last in it; 0 before the first. */
  #row = 0
  #column = 0
  /** An `x:c` of `x:sheetData` has started: an `x:col` no longer hides columns. */
  #cellSeen = false
  /** The open cell is not read: the sheet was cut, or the cell is outside the sheet. Its text is not even joined. */
  #skip = false
  /** The open cell's `@t` (trimmed) and `@s`, and whether it has a `@vm`. */
  #type: string | undefined = undefined
  #style: string | undefined = undefined
  #richValue = false
  /** Whether the open cell is of type `s` and names a shared string the workbook does not have (see #resolve). */
  #noString = false
  /** Whether the open cell has an `x:f`, and whether it has a cached value (an `x:v` or `x:is`). */
  #formula = false
  #cached = false
  /** An inline string's `x:is` started: the cell's text is that of its `x:is`, no longer that of its `x:v`. */
  #inlineText = false
  /** The value of the cell just read and its text form (see #resolve). */
  #value: Cell = null
  #display = ''
  /** That value is the held form of a cell text no output can show (see #textOf): it goes to sb.tooLong. */
  #long = false
  /**
   * The formulas without a cached result and the rich-value cells of the row being read, not left out by sb.excludes:
   * given when the row ends (see #endRow), dropped when the sheet is cut in it.
   */
  #rowFormulas = 0
  #rowRichValues = 0
  /** The cells of the row being read that name no shared string, not left out by sb.excludes (see #rowFormulas). */
  #rowNoStrings = 0
  /** The rich-value cells of the rows committed so far: warnRichValues gives them. */
  #richValues = 0
  /** The sheet was cut: the later cells are skipped. */
  #cut = false
  #probeFound = false
  #drawingRelId: string | undefined = undefined

  constructor(part: string, sb: SheetBuilder, out: ResultBuilder, ctx: CellCtx, excludedHidden: boolean) {
    this.#part = part
    this.#sb = sb
    this.#out = out
    this.#ctx = ctx
    this.#excludedHidden = excludedHidden
    this.#text = new CellText(Math.max(ctx.maxChars, MIN_HELD_TEXT))
  }

  /** True once an excluded hidden sheet showed its first filled cell (it then throws StopReading). */
  get probeFound(): boolean {
    return this.#probeFound
  }

  /** `x:drawing@r:id` of the worksheet; undefined when it has none (or the reading stopped before it). */
  get drawingRelId(): string | undefined {
    return this.#drawingRelId
  }

  start(name: XmlName, attrs: XmlAttrs): void {
    const depth = ++this.#depth
    const x = name.ns === NS.x
    if (depth > 5) {
      if (!this.#inInline || this.#tDepth !== 0 || this.#skipDepth !== 0 || !x) return
      if (name.local === 't') this.#tDepth = depth
      else if (TEXTLESS.has(name.local)) this.#skipDepth = depth
    } else if (depth === 5) {
      this.#inValue = this.#inInline = false
      if (!this.#inCell || this.#skip || !x) return
      const local = name.local
      if (local === 'v') {
        this.#cached = true
        this.#inValue = !this.#inlineText
      } else if (local === 'is') {
        this.#cached = true
        if (this.#type !== 'inlineStr') return
        this.#inInline = true
        if (this.#inlineText) return
        this.#inlineText = true
        // The text of an x:v before it is not the cell's.
        if (!this.#text.empty) this.#text.take()
      } else if (local === 'f') {
        this.#formula = true
      }
    } else if (depth === 4) {
      this.#inCell = this.#inRow && x && name.local === 'c'
      if (!this.#inCell) return
      this.#cellSeen = true
      const r = attrs.get('r')
      const column = (r === undefined ? undefined : refColumn(r)) ?? this.#column + 1
      this.#column = column
      this.#skip = this.#cut || this.#row > MAX_ROWS || column > MAX_COLUMNS
      if (this.#skip) return
      this.#type = attrs.get('t')?.trim()
      this.#style = attrs.get('s')
      this.#richValue = attrs.get('vm') !== undefined
      this.#formula = this.#cached = this.#inlineText = this.#noString = false
    } else if (depth === 3) {
      const section = x ? this.#section : ''
      this.#inRow = section === 'sheetData' && name.local === 'row'
      if (this.#inRow) {
        const r = unsignedInt(attrs.get('r'), MAX_ROWS)
        this.#row = r !== undefined && r > 0 ? r : this.#row + 1
        this.#column = 0
        // Before the row's first cell: sb.excludes then sees it hidden (see the class).
        if (isTrue(attrs.get('hidden'))) this.#sb.hideRow(this.#row)
      } else if (section === 'cols' && name.local === 'col' && !this.#cellSeen) {
        this.#col(attrs)
      } else if (section === 'mergeCells' && name.local === 'mergeCell') {
        this.#mergeCell(attrs.get('ref'))
      }
    } else if (depth === 2) {
      const local = x ? name.local : ''
      this.#section = local === 'sheetData' || local === 'cols' || local === 'mergeCells' ? local : ''
      if (local === 'drawing' && this.#drawingRelId === undefined) {
        const id = attrs.get('id', NS.r)
        if (id !== undefined) this.#drawingRelId = detach(id)
      }
    } else if (!x || name.local !== 'worksheet') {
      throw unexpectedRoot(name, this.#part)
    }
  }

  end(): void {
    const depth = this.#depth--
    if (depth === this.#tDepth) this.#tDepth = 0
    else if (depth === this.#skipDepth) this.#skipDepth = 0
    else if (depth === 4 && this.#inCell) {
      this.#inCell = false
      this.#endCell()
    } else if (depth === 3 && this.#inRow) {
      this.#endRow()
    }
  }

  text(text: string): void {
    const depth = this.#depth
    // #tDepth is 0 while no x:t is open, and text comes only inside the root (depth 1 and deeper).
    if (depth === 5 ? this.#inValue : depth === this.#tDepth) this.#text.append(text)
  }

  /** An `x:col` (before the first cell): hides its columns when it is hidden and its bounds are valid (see the class). */
  #col(attrs: XmlAttrs): void {
    if (!isTrue(attrs.get('hidden'))) return
    const min = unsignedInt(attrs.get('min'), MAX_COLUMNS)
    const max = unsignedInt(attrs.get('max'), MAX_COLUMNS)
    if (min !== undefined && max !== undefined && min > 0 && max > 0) this.#sb.hideColumns(min, max)
  }

  /** An `x:mergeCell@ref`: merges its range when it is `FIRST:LAST`, two refs parseRef reads (see the class). */
  #mergeCell(ref: string | undefined): void {
    const colon = ref?.indexOf(':') ?? -1
    if (ref === undefined || colon < 0) return
    const first = parseRef(ref.slice(0, colon))
    if (first === undefined) return
    // A third ref leaves a colon in the second part, which parseRef does not read.
    const last = parseRef(ref.slice(colon + 1))
    if (last !== undefined) this.#sb.merge(first.row, first.column, last.row, last.column)
  }

  /** Gives the cell just read to the sheet builder and warns on what it does not extract, unless it is not read. */
  #endCell(): void {
    if (this.#skip) return
    const text = this.#text
    const raw = text.empty ? '' : text.take()
    const sb = this.#sb
    const row = this.#row
    const column = this.#column
    if (raw !== '' && this.#resolve(raw) && !this.#give(row, column)) {
      if (this.#out.stopped) throw new StopReading()
      if (this.#excludedHidden) {
        this.#probeFound = true
        throw new StopReading()
      }
      // The row is dropped whole: so are its warnings.
      this.#cut = true
      this.#rowFormulas = this.#rowRichValues = this.#rowNoStrings = 0
      return
    }
    const missing = this.#formula && !this.#cached
    if ((missing || this.#richValue || this.#noString) && !sb.excludes(row, column)) {
      if (missing) this.#rowFormulas++
      if (this.#richValue) this.#rowRichValues++
      if (this.#noString) this.#rowNoStrings++
    }
  }

  /**
   * XLSX-13: the UNSUPPORTED_CONTENT warning of kind 'richvalue' for the rich-value cells of the rows committed (see
   * the class), one per worksheet, with their count; none when there is none. Call once, after the part is parsed
   * (StopReading included), before the builder's end(), so that the warnings keep the order in which the rows gave
   * them.
   */
  warnRichValues(): void {
    if (this.#richValues > 0) this.#out.warnUnsupported(this.#part, 'richvalue', this.#richValues)
    this.#richValues = 0
  }

  /** Commits the warnings counted in the row just read, whose cells the builder took (see #rowFormulas). */
  #endRow(): void {
    const part = this.#part
    for (; this.#rowFormulas > 0; this.#rowFormulas--) this.#sb.formulaResultMissing(part)
    for (; this.#rowNoStrings > 0; this.#rowNoStrings--) this.#sb.sharedStringMissing(part)
    this.#richValues += this.#rowRichValues
    this.#rowRichValues = 0
  }

  /**
   * Gives the cell just resolved to the sheet builder: to sb.tooLong when its value is the held form of a text no output
   * can show (see the class), which is not kept past the cell; to sb.cells otherwise. False when the builder refuses it.
   */
  #give(row: number, column: number): boolean {
    if (!this.#long) return this.#sb.cells(row, column, 1, this.#value, this.#display)
    const taken = this.#sb.tooLong(row, column, this.#display)
    this.#value = null
    this.#display = ''
    return taken
  }

  /** Sets #value and #display from the open cell's text `raw` (not empty) by its type; false when it gives no cell. */
  #resolve(raw: string): boolean {
    this.#long = false
    switch (this.#type) {
      case undefined:
      case 'n': {
        const trimmed = raw.trim()
        // The held form of a long text is not its text: no number is read from it (see the class).
        const n =
          !this.#text.long && trimmed.length <= MAX_PARSED_CHARS && XSD_DOUBLE.test(trimmed)
            ? Number(trimmed)
            : Number.NaN
        if (!Number.isFinite(n)) return this.#textOf(raw)
        const cell = numberCell(n, this.#format(), this.#ctx.date1904)
        this.#value = cell.value
        this.#display = cell.display
        return true
      }
      case 's': {
        const strings = this.#ctx.strings
        const index = this.#text.long ? undefined : unsignedInt(raw, strings.length)
        if (index !== undefined && index < strings.length) return this.#textValue(strings[index] as string)
        // A value of white space only names nothing, as one that is empty: the cell has no value.
        if (raw.trim() !== '') this.#noString = true
        return false
      }
      case 'b': {
        const s = this.#text.long ? '' : raw.trim()
        const b = s === '1' || s === 'true' ? true : s === '0' || s === 'false' ? false : undefined
        if (b === undefined) return false
        this.#value = b
        this.#display = b ? 'TRUE' : 'FALSE'
        return true
      }
      case 'e':
        return this.#textOf(raw.trim())
      case 'd': {
        const date = this.#text.long ? undefined : isoDate(raw.trim())
        return date === undefined ? this.#textOf(raw) : this.#textValue(date)
      }
      default:
        return this.#textOf(raw)
    }
  }

  /** Sets #value and #display to `text`. */
  #textValue(text: string): true {
    this.#value = this.#display = text
    return true
  }

  /** #textValue of `text`, the cell's text: #long when that is the held form of a text no output can show (CellText). */
  #textOf(text: string): true {
    this.#long = this.#text.long
    return this.#textValue(text)
  }

  /** The number format of the open cell's style: `@s` (default 0) when it names one, else General. */
  #format(): NumFmt {
    const formats = this.#ctx.formats
    const s = this.#style === undefined ? 0 : unsignedInt(this.#style, formats.length)
    return (s === undefined ? undefined : formats[s]) ?? GENERAL
  }
}
