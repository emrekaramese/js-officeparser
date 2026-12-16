import { DEFAULT_LIMITS } from '../../api/limits'
import type { Cell } from '../../api/types'
import { Int32List } from '../../core/int32-list'
import {
  type AddResult,
  capElement,
  cellHasText,
  type OutputLimit,
  type ResultBuilder,
  rowLine,
  StopReading,
  type TableInput,
  type TextBlock,
} from '../../core/result'
import { detach } from '../../core/strings'
import { normalizeText } from '../../text/normalize'
import type { ParaKind } from '../wordproc/builder'
import { ColumnSet } from './columns'
import { type Run, RunStore } from './store'

// The shared output rules of one sheet (roadmap §3.3; spec §7, §7.1, §7.2, §8.4, §8.6, §9). The spreadsheet readers
// (XLSX; XLSB, XLS and ODS later) give the cells of a sheet in reading order: this module holds them run-length coded,
// within a bound set by the output limits, and builds the sheet's heading and its one table at the end. It knows
// rows, columns and blocks, never a file format.

/** The largest row number of a sheet (XLSX: row 1,048,576). */
export const MAX_ROWS = 1_048_576

/** The largest column number of a sheet (XLSX: column XFD). */
export const MAX_COLUMNS = 16_384

/**
 * The fewest characters of a cell's own text that a reader holds as written, whatever maxOutputChars is: it holds
 * max(maxOutputChars, MIN_HELD_TEXT) + 1 code units, so that a value a cell type reads from its text (XLSX reads a
 * number or a date from at most 64 characters) is read whole even at a small limit. A longer text fits no output and
 * goes to SheetBuilder.tooLong.
 */
export const MIN_HELD_TEXT = 64

/** The merge bound of the default limits: DEFAULT_LIMITS.maxCells + MAX_COLUMNS (see SheetBuilder.#visitBound). */
const DEFAULT_VISITS = DEFAULT_LIMITS.maxCells + MAX_COLUMNS

/**
 * The table cells SheetBuilder.prepare builds between two scheduler ticks (at least: a slice ends with a whole row).
 * About the work of a slice of parsed XML (PARSE_SLICE): where performance.now() stands still during CPU work, as in
 * Cloudflare Workers, the scheduler yields only every FROZEN_CLOCK_TICKS ticks (Plan 16 decision 21).
 */
export const PREPARE_SLICE = 512

export interface SheetInfo {
  readonly name: string
  /** 1-based tab order, chart sheets and hidden sheets counted (XLSX-26). */
  readonly number: number
  readonly hidden: boolean
  /** The sheet's part: the part its CONTENT_SKIPPED warning of kind 'cell-order' names (see SheetBuilder.end). */
  readonly part?: string
}

/** Drawing text given before end(): normalized and detached. */
interface Drawing {
  readonly kind: ParaKind
  readonly text: string
}

/** The table of a sheet while it is prepared: set by step 1, filled by step 2. */
interface Preparation {
  readonly store: RunStore // taken from the builder
  readonly count: number // the rows of `store` that stay: the half row left out
  readonly columns: readonly number[] // the columns of the table: those of usedColumns(store, count)
  readonly set: ColumnSet // the same columns: the position of column c in `columns` is set.rank(c)
  readonly cells: Cell[][]
  readonly lines: string[]
  readonly rowNumbers: number[]
  readonly hiddenRows: number[]
  next: number // the next row of `store` that step 2 builds
}

/**
 * The cells of one sheet and its blocks. Only filled cells are held (cellHasText), as runs in a RunStore: flat chunked
 * lists of integers and values, about 21 bytes a run and 12 a row, with no object per row or run. An empty cell or row
 * is never held, repeated cells are never materialized, and repeated rows share their runs (XLSX-07).
 *
 * Hidden content (spec §8.6, XLSX-25, -36). With include.hidden off, the cells of the hidden row (hideRow) and of
 * hidden columns (hideColumns) are not held, and an excluded hidden sheet holds nothing: its first filled cell or
 * drawing text counts it and ends it. With include.hidden on they are held, and the table lists the hidden rows and
 * columns it has. Either way a hidden row or column is counted once, at its first filled cell (end() reports the
 * counts), and a hidden sheet once, counting nothing inside it. What hidden columns cost does not grow with the columns
 * they cover: their ranges are a fixed array of MAX_COLUMNS entries, never a set of cells.
 *
 * The table holds the rows and the columns that have a filled cell (XP-1, CEK-5): a column without one is left out,
 * as a row without one is, so a single cell far to the right adds one column, not the columns before it. A column is
 * used once a held cell or run covers it; the table is built from the columns the rows that stay cover once the merges
 * are applied, so a column whose only filled cell a merge covers is left out too.
 *
 * What is held is bounded by the output limits (spec §5.2, §9), so that memory stays proportional to the output:
 * - when the first filled cell of a new row comes, the rows held so far must fit maxCells with the columns used so far
 *   (rows × columns), their text (the display length of each held cell) must not pass maxOutputChars, and they must be
 *   fewer than maxRows;
 * - a cell or run that uses a column no held cell used (a row's first cell included) must keep the rows held before its
 *   row within maxCells with the columns used then (XLSX-20);
 * - the text of the row being read must not pass maxOutputChars;
 * - a cell no output can show, whose text the reader did not hold (tooLong), is never held.
 * The first cell that breaks one of these cuts the sheet: that row is never output (a half row never is), and cells and
 * repeatRow return false from then on. So at most one row past what maxCells allows is held: the table end() builds is
 * never larger than maxCells + MAX_COLUMNS cells, and addTable usually sees the cut itself and reports it. When it does
 * not, end() stops the output at the limit that cut the sheet, so that no row is lost without a warning.
 *
 * Merged ranges (merge) are recorded as four integers each, and end() applies them to the held rows, never
 * materializing a range, within a bound on the visits (see #applyMerges): maxCells + MAX_COLUMNS, but past the default
 * limits' (DEFAULT_LIMITS.maxCells + MAX_COLUMNS) no more than the held rows and runs + MAX_COLUMNS, and that alone when
 * maxCells is Infinity (see #visitBound). No more merges are recorded than that bound, except with maxCells Infinity,
 * where every merge is.
 *
 * A filled cell that comes out of order (a row before the last one read, a column at or before the last one read in its
 * row) is dropped and counted: end() gives one CONTENT_SKIPPED warning of kind 'cell-order' for the sheet, on
 * SheetInfo.part.
 */
export class SheetBuilder {
  readonly #out: ResultBuilder
  readonly #sheet: SheetInfo
  /** limits.maxCells, limits.maxOutputChars and limits.maxRows: the bounds on what is held (see the class). */
  readonly #maxCells: number
  readonly #maxChars: number
  readonly #maxRows: number
  /** source.sheet of every block: the name as written, capped like a path element (it repeats in every block). */
  readonly #sheetName: string
  /** The path of the sheet's blocks other than its heading: the normalized name, or none when it is blank. */
  readonly #path: readonly string[]
  /** include.hidden is off: the hidden rows and columns are left out. */
  readonly #exclude: boolean
  /** The sheet is hidden and include.hidden is off: nothing of it enters the output; it is only counted. */
  readonly #excludedSheet: boolean
  /** The held rows, ascending, and their runs. */
  #store = new RunStore()
  /** The runs of the held rows, those a repeated row shares counted for each row. */
  #runs = 0
  /** The columns a held cell or run covers (see #use; with include.hidden off, never a hidden one). */
  readonly #used = new ColumnSet(MAX_COLUMNS)
  /** The row and the last column of the last filled cell read, held or left out: a later cell must come after it. */
  #seenRow = 0
  #seenEnd = 0
  /** That row is hidden: taken at its first filled cell, so that it holds for all of the row's cells. */
  #seenHidden = false
  /** The last row given to hideRow; 0 before any. */
  #hiddenRow = 0
  /** The hidden rows and columns counted so far: end() reports them. */
  #rowsHidden = 0
  #columnsHidden = 0
  /** hideColumns' difference array: +1 at the first column of each range, −1 after its last (see hideColumns). */
  #diff: Int32Array | undefined = undefined
  /** The hidden columns are fixed: hideColumns no longer applies. */
  #fixed = false
  /** Once fixed, when a column is hidden: at index c, how many of columns 1…c are not hidden (0 at index 0). */
  #columns: Int32Array | undefined = undefined
  /** The hidden columns not counted yet, as next pointers (see find); made at the first filled cell in one. */
  #uncounted: Int32Array | undefined = undefined
  /** A filled cell or drawing text of the sheet has been read: a hidden sheet is counted then. */
  #found = false
  /** A block of the sheet stays in the output: the sheet is counted in stats.sheets. */
  #counted = false
  /** The formulas without a cached result, and the part of the first. */
  #formulas = 0
  #formulaPart = ''
  /** The filled cells dropped for their order (see cells). */
  #dropped = 0
  /** The cells that name a shared string the workbook does not have, and the part of the first. */
  #noStrings = 0
  #noStringPart = ''
  /** The drawing text given before end(), its length, and the limit that stopped holding it. */
  #drawings: Drawing[] = []
  #drawingChars = 0
  #drawingCut: OutputLimit | undefined = undefined
  /** The text of the last held row, and of all held rows (display length of each cell). */
  #rowChars = 0
  #heldChars = 0
  /** The merged ranges, corrected and clipped: first row, first column, last row, last column of each; none yet. */
  #merges: Int32List | undefined = undefined
  /** The limit that cut the sheet, once cut. */
  #cut: OutputLimit | undefined = undefined
  /** The sheet was cut within its last held row, which is then not output. */
  #half = false
  /** The table being prepared (prepare), from its first step until end() takes it. */
  #preparation: Preparation | undefined = undefined
  /**
   * A merge changed a row between rows that share their runs (repeatRow), so rows after it still read runs that rows
   * before it read: the preparation then forgets no display text (see #applyMerges and #prepareRows).
   */
  #keepDisplays = false
  #ended = false

  constructor(out: ResultBuilder, sheet: SheetInfo) {
    this.#out = out
    this.#sheet = sheet
    this.#maxCells = out.limits.maxCells
    this.#maxChars = out.limits.maxOutputChars
    this.#maxRows = out.limits.maxRows
    this.#sheetName = detach(capElement(sheet.name))
    const title = normalizeText(sheet.name)
    this.#path = title === '' ? [] : [capElement(title)]
    this.#exclude = !out.includeHidden
    this.#excludedSheet = sheet.hidden && this.#exclude
  }

  /** Call before the cells of the row.
   *
   *  The row last given is the hidden row (no set of rows is kept): a row is hidden when it is that row at its first
   *  filled cell, and stays so for all its cells and for the rows repeatRow makes of it. A row not after the last one
   *  given, or not an integer in 1…MAX_ROWS, is ignored. */
  hideRow(row: number): void {
    if (Number.isInteger(row) && row > this.#hiddenRow && row <= MAX_ROWS) this.#hiddenRow = row
  }

  /** Inclusive, 1-based; call before any cell.
   *
   *  Clipped to 1…MAX_COLUMNS, a reversed range swapped; a range wholly outside, or with a bound that is not an
   *  integer, is ignored. Constant time, whatever the range covers: it is added to a difference array of MAX_COLUMNS
   *  entries, made at the first call. The first call of cells, repeatRow or excludes fixes the hidden columns (the
   *  array becomes prefix counts, once, so that a lookup is constant time too); a later call is ignored. */
  hideColumns(first: number, last: number): void {
    if (this.#fixed || !Number.isInteger(first) || !Number.isInteger(last)) return
    const from = Math.max(Math.min(first, last), 1)
    const to = Math.min(Math.max(first, last), MAX_COLUMNS)
    if (from > to) return
    this.#diff ??= new Int32Array(MAX_COLUMNS + 2)
    const diff = this.#diff
    diff[from] = (diff[from] as number) + 1
    diff[to + 1] = (diff[to + 1] as number) - 1
  }

  /** `count` (≥ 1) equal cells from (row, column) to the right. Rows ascending; columns ascending within a row;
   *  a cell out of that order is dropped. `display` is the cell's text form (§8.1, XLSX-28…34).
   *  Returns false once nothing more of this sheet can enter the output: output full, or an excluded hidden
   *  sheet whose first filled cell is found (spec §8.6). The reader then stops reading this sheet's cells.
   *
   *  A cell that is not filled (cellHasText), a cell outside rows 1…MAX_ROWS or columns 1…MAX_COLUMNS, a count below
   *  1 and a row, column or count that is not an integer are dropped; a run is clipped at MAX_COLUMNS. A filled cell
   *  out of order is dropped and counted (see the class), a run by its cells up to MAX_COLUMNS. "Output full" includes
   *  the cut of the held rows (see the class) and a call after end().
   *
   *  The order is that of the filled cells read, the cells left out as hidden included, so that it does not depend on
   *  include.hidden. With include.hidden off, a cell of the hidden row is left out, and of a run only its parts between
   *  hidden columns are held. */
  cells(row: number, column: number, count: number, value: Cell, display: string): boolean {
    return this.#cells(row, column, count, value, display, false)
  }

  /** A filled cell no output can show: its text is longer than maxOutputChars + 1, so its value in `rows` alone passes
   *  maxOutputChars, and the reader did not hold it (decision 19). `text` is what the reader held of it, read only to
   *  tell whether the cell is filled (cellHasText).
   *
   *  The cell is taken as cells takes one (its order, the hidden rows and columns, an excluded hidden sheet), but where
   *  cells would hold it the sheet is cut at maxOutputChars instead (see the class): the table stops before its row,
   *  with OUTPUT_TRUNCATED, as at any other cut, and nothing of the cell enters `rows`. Returns false when cells would,
   *  and when it cuts the sheet. */
  tooLong(row: number, column: number, text: string): boolean {
    return this.#cells(row, column, 1, text, text, true)
  }

  /** cells, or tooLong when `long`. */
  #cells(row: number, column: number, count: number, value: Cell, display: string, long: boolean): boolean {
    if (this.#closed()) return false
    this.#fix()
    if (!Number.isInteger(row) || !Number.isInteger(column) || !Number.isInteger(count)) return true
    if (row < 1 || row > MAX_ROWS || column < 1 || column > MAX_COLUMNS || count < 1) return true
    if (!cellHasText(value)) return true
    if (row < this.#seenRow || (row === this.#seenRow && column <= this.#seenEnd)) {
      this.#dropped += Math.min(count, MAX_COLUMNS - column + 1)
      return true
    }
    this.#see()
    if (this.#excludedSheet) return false
    const end = Math.min(column + count - 1, MAX_COLUMNS)
    // Hidden rows and columns are counted once each, at the first filled cell; a hidden sheet is counted itself, not
    // what it holds (spec §8.6).
    if (row > this.#seenRow) {
      this.#seenHidden = row === this.#hiddenRow
      if (this.#seenHidden && !this.#sheet.hidden) this.#rowsHidden++
    }
    this.#seenRow = row
    this.#seenEnd = end
    const n = end - column + 1
    const shown = this.#shown(column, end)
    const hidden = this.#seenHidden
    if (shown < n && !this.#sheet.hidden) this.#countColumns(column, end)
    if (this.#exclude && (hidden || shown === 0)) return true
    // A cell no output can show is never held: where it would be, the sheet is cut (its one column is shown here).
    if (long) return this.#hold(row, column, 1, null, '', hidden, true)
    const v = typeof value === 'string' ? detach(value) : value
    const text = typeof v === 'string' && display === value ? v : detach(display)
    if (!this.#exclude || shown === n) return this.#hold(row, column, n, v, text, hidden)
    // The parts of the run between hidden columns, each found by binary search on the prefix counts.
    const p = this.#columns as Int32Array
    for (let c = column; c <= end; ) {
      const before = p[c - 1] as number
      const from = c + search(end - c + 1, (i) => p[c + i] === before)
      if (from > end) break
      const to = from - 1 + search(end - from + 1, (i) => (p[from + i] as number) - before === i + 1)
      if (!this.#hold(row, from, to - from + 1, v, text, false)) return false
      c = to + 1
    }
    return true
  }

  /** Repeats the cells of row `row` on the next `count` rows (ODS number-rows-repeated with content).
   *
   *  Only the last row read with a filled cell is repeated, as far as it is held; the rows stop at MAX_ROWS and pass
   *  the bound on what is held one by one (see the class). The repeats of the hidden row are hidden (left out, or held
   *  with its hidden flag) and counted each. Another row, and a count below 1 or not an integer, are ignored (true).
   *  Returns false when cells would. */
  repeatRow(row: number, count: number): boolean {
    if (this.#closed()) return false
    this.#fix()
    if (row < 1 || row !== this.#seenRow || !Number.isInteger(count) || count < 1) return true
    const n = Math.min(count, MAX_ROWS - row)
    this.#seenRow = row + n
    if (this.#seenHidden && !this.#sheet.hidden) this.#rowsHidden += n
    const store = this.#store
    const repeated = store.rows - 1
    if (repeated < 0 || store.rowNumber(repeated) !== row) return true
    const runs = store.runTo(repeated) - store.runFrom(repeated)
    for (let k = 1; k <= n; k++) {
      const limit = this.#rowLimit()
      if (limit !== undefined) return this.#cutAt(limit, false)
      store.repeatRow(row + k)
      this.#runs += runs
      this.#heldChars += this.#rowChars
    }
    return true
  }

  /** XLSX-08: value top-left, the other filled cells of the range become null; never materializes the range.
   *
   *  Only records the range: end() applies it, to the rows held then. The corners of a reversed range are swapped. A
   *  range that starts before row 1 or column 1 is dropped (as cells outside the sheet are); the part past MAX_ROWS
   *  and MAX_COLUMNS is clipped. A range of one cell after that is not recorded and costs no visit. A coordinate that
   *  is not an integer drops the merge, as do a call after prepare() or end(), a stopped output and an excluded hidden
   *  sheet. At
   *  most as many merges are recorded as #visitBound gives for the rows and runs held so far: end() could apply no
   *  more (see #applyMerges); with maxCells Infinity there is no such bound. */
  merge(firstRow: number, firstColumn: number, lastRow: number, lastColumn: number): void {
    if (this.#ended || this.#preparation !== undefined || this.#out.stopped || this.#excludedSheet) return
    const integers =
      Number.isInteger(firstRow) &&
      Number.isInteger(firstColumn) &&
      Number.isInteger(lastRow) &&
      Number.isInteger(lastColumn)
    if (!integers) return
    const top = Math.min(firstRow, lastRow)
    const left = Math.min(firstColumn, lastColumn)
    if (top < 1 || left < 1) return
    const bottom = Math.min(Math.max(firstRow, lastRow), MAX_ROWS)
    const right = Math.min(Math.max(firstColumn, lastColumn), MAX_COLUMNS)
    if (top > bottom || left > right || (top === bottom && left === right)) return
    this.#merges ??= new Int32List()
    const merges = this.#merges
    if (this.#maxCells !== Number.POSITIVE_INFINITY) {
      const bound = this.#visitBound(this.#store.rows + this.#runs + MAX_COLUMNS)
      if (merges.length >= 4 * bound) return
    }
    merges.push(top)
    merges.push(left)
    merges.push(bottom)
    merges.push(right)
  }

  /** XLSX-16: one FORMULA_RESULT_MISSING warning per sheet, with count, on `part`.
   *
   *  Counts one formula; end() gives the warning, on the first part given. Nothing in an excluded hidden sheet. The
   *  reader calls it only for a cell that excludes() does not leave out. */
  formulaResultMissing(part: string): void {
    if (this.#excludedSheet) return
    if (this.#formulas++ === 0) this.#formulaPart = detach(part)
  }

  /** CEK-15: one CONTENT_SKIPPED warning of kind 'shared-string' per sheet, with count, on `part`.
   *
   *  Counts one cell that names a shared string the workbook does not have; end() gives the warning, on the first part
   *  given. Nothing in an excluded hidden sheet. The reader calls it only for a cell that excludes() does not leave
   *  out. */
  sharedStringMissing(part: string): void {
    if (this.#excludedSheet) return
    if (this.#noStrings++ === 0) this.#noStringPart = detach(part)
  }

  /** A drawing text block after the table (XLSX-12), source part 'drawing'.
   *
   *  A paragraph, or a list item; `kind` heading is written as a paragraph. Blank text adds nothing. The first text of
   *  a hidden sheet counts the sheet (spec §8.6); an excluded hidden sheet adds nothing more. The blocks have the path
   *  of the table.
   *
   *  After end(), as the XLSX reader calls it (the drawing part is read after the worksheet), the block is added at
   *  once: after the sheet-name heading when the sheet has no block yet, which then does not stay without it (XLSX-37),
   *  and the sheet is counted with the first block that stays. Throws StopReading once the output stops.
   *
   *  Before end(), for the XLSB, XLS and ODS readers to come, which may meet drawing text before a sheet ends: the text
   *  is held in order, while its total stays within maxOutputChars and there are at most maxBlocks texts, and end()
   *  adds it after the table. Past that bound nothing more is held, and end() stops the output there (no text is lost
   *  without a warning). Nothing is held once the sheet's cells were cut or the output stopped. */
  drawing(kind: ParaKind, text: string): void {
    const out = this.#out
    const normalized = normalizeText(text)
    if (normalized === '') return
    if (out.stopped || this.#cut !== undefined) {
      // Nothing more of this sheet enters the output (the end() of a cut sheet stops it).
      if (this.#ended) throw new StopReading()
      return
    }
    this.#see()
    if (this.#excludedSheet) return
    if (!this.#ended) {
      if (this.#drawingCut !== undefined) return
      const chars = this.#drawingChars + normalized.length
      if (this.#drawings.length >= out.limits.maxBlocks) this.#drawingCut = 'maxBlocks'
      else if (chars > this.#maxChars) this.#drawingCut = 'maxOutputChars'
      else {
        this.#drawings.push({ kind, text: detach(normalized) })
        this.#drawingChars = chars
      }
      return
    }
    const block = this.#drawingBlock(kind, normalized)
    if (this.#counted) {
      if (out.add(block) === 'stopped') throw new StopReading()
      return
    }
    const m = out.mark()
    this.#addHeading()
    if (out.add(block) === 'stopped') {
      out.rollback(m)
      throw new StopReading()
    }
    this.#counted = true
    out.countUnit()
  }

  /** Builds the sheet's table in slices of at least PREPARE_SLICE cells and awaits `tick` after each, so that the event
   *  loop gets a turn while a large sheet becomes rows; end() then adds what it built. From the first call on, cells,
   *  repeatRow and merge take nothing more. A second call, or a call after end(), does nothing. Optional: end() builds
   *  what is not built yet. */
  async prepare(tick: () => Promise<void>): Promise<void> {
    if (this.#preparation !== undefined || this.#ended) return
    const p = this.#prepareStart()
    this.#preparation = p
    while (p.next < p.count) {
      this.#prepareRows(p, PREPARE_SLICE)
      await tick()
    }
  }

  /** Adds the sheet-name heading and the table (or nothing, XLSX-10), counts the sheet (stats.sheets) and its
   *  hidden rows and columns. Throws StopReading once the output stops.
   *
   *  The hidden rows and columns are counted, and the formula and skipped-cell warnings given, first: a rollback of
   *  the sheet's blocks (XLSX-37) keeps them, and a sheet whose reading failed (no end()) counts none. The drawing
   *  text held follows the table, unless the sheet was cut.
   *
   *  Synchronous: it builds the rows of the table that prepare() did not (all of them when it was not called), in one
   *  pass bounded by what is held and by the merge visits, which never pass the default limits' bound or the held rows
   *  and runs + MAX_COLUMNS, whichever is larger, so that the pass stays linear in what is held (see #visitBound). The
   *  reader awaits prepare() just before it. A second call does nothing. */
  end(): void {
    if (this.#ended) return
    this.#ended = true
    const out = this.#out
    if (this.#rowsHidden > 0) out.countHidden('rows', this.#rowsHidden)
    if (this.#columnsHidden > 0) out.countHidden('columns', this.#columnsHidden)
    if (this.#formulas > 0) out.warnFormulaResultMissing(this.#formulaPart, this.#formulas)
    if (this.#dropped > 0) out.warnSkipped(this.#sheet.part, 'cell-order', this.#dropped)
    if (this.#noStrings > 0) out.warnSkipped(this.#noStringPart, 'shared-string', this.#noStrings)
    const p = this.#preparation ?? this.#prepareStart()
    // The builder keeps nothing of the table once it is added (it reads the sheet's drawing after this).
    this.#preparation = undefined
    this.#prepareRows(p, Number.POSITIVE_INFINITY)
    const drawings = this.#drawings
    this.#drawings = []
    this.#addBlocks(p, drawings)
    // The cut dropped rows, or holding the drawing text stopped, and the output did not report it (the table fit, or
    // no row was left): stop the output there.
    const lost = this.#cut ?? this.#drawingCut
    if (lost !== undefined && !out.stopped) {
      out.stop(lost)
      throw new StopReading()
    }
  }

  /** Whether a cell at (row, column) would be left out of the output: the sheet is an excluded hidden sheet, or
   *  include.hidden is off and the row (the one last given to hideRow) or the column is hidden.
   *
   *  The row read last is hidden as its first filled cell found it (see hideRow). Constant time. Fixes the hidden
   *  columns (see hideColumns). */
  excludes(row: number, column: number): boolean {
    this.#fix()
    if (!this.#exclude) return false
    if (this.#sheet.hidden) return true
    const hidden = row === this.#seenRow ? this.#seenHidden : row > 0 && row === this.#hiddenRow
    return hidden || this.#hidden(column)
  }

  /**
   * Applies `merges` to the first `count` rows of `store` (at least one) in their order, in place (XLSX-08): a row
   * whose cells a merge empties is pointed at the runs left (setRuns), none when no filled cell is left.
   *
   * A merge empties the filled cells of its range but the top-left one. Its rows are found among the held rows by
   * binary search. A row it empties cells of gets, once, next-filled pointers over the row's own columns (see
   * filledColumns), so a merge skips the cells already empty and each cell is emptied once; no range is materialized.
   * The pointers are over positions, not columns: those of the row's columns among the columns `used` that the held
   * rows use (ColumnSet.rank). A row then has at most as many as the table has columns, and all of them together are
   * within the held area (rows × columns), so a row of a near and a far column costs two, not the columns between.
   * The rows changed get new runs at the end of the store, so the runs that repeatRow shares are never changed.
   *
   * CPU bound: a visit is each held row in a merge's rows and each run (or part of one left by an earlier merge) it
   * changes, and a merge is at least one. Once #visitBound visits are reached, for the held rows and runs (counted
   * here, before the merges), the merges left are not applied, with no warning: a merge is formatting, not data.
   */
  #applyMerges(store: RunStore, count: number, merges: Int32List, used: ColumnSet): void {
    let held = count + MAX_COLUMNS
    for (let i = 0; i < count; i++) held += store.runTo(i) - store.runFrom(i)
    const maxVisits = this.#visitBound(held)
    /** The column at each position (see the method). */
    const columns = used.columns()
    const filled: (Int32Array | undefined)[] = new Array(count)
    let visits = 0
    for (let k = 0; k < merges.length && visits < maxVisits; k += 4) {
      const top = merges.at(k)
      const left = merges.at(k + 1)
      const bottom = merges.at(k + 2)
      const right = merges.at(k + 3)
      let visited = 0
      for (let i = search(count, (j) => store.rowNumber(j) < top); i < count; i++) {
        const row = store.rowNumber(i)
        if (row > bottom) break
        visited++
        // The runs of the row, and the columns the merge empties in it (all of its columns but the top-left cell).
        const runFrom = store.runFrom(i)
        const runTo = store.runTo(i)
        const first = store.column(runFrom)
        const fromColumn = Math.max(row === top ? left + 1 : left, first)
        const toColumn = Math.min(right, store.column(runTo - 1) + store.count(runTo - 1) - 1)
        if (fromColumn > toColumn) continue
        // The same as positions from the row's first column: of the used columns from fromColumn to toColumn.
        const base = used.rank(first)
        const from = used.rank(fromColumn) - base
        const to = used.rank(toColumn + 1) - 1 - base
        if (from > to) continue
        let next = filled[i]
        if (next === undefined) {
          // A row gets its pointers when a merge first empties a cell of it: skip it while no run meets those cells.
          const met =
            runFrom +
            search(runTo - runFrom, (j) => store.column(runFrom + j) + store.count(runFrom + j) - 1 < fromColumn)
          if (met === runTo || store.column(met) > toColumn) continue
          next = filledColumns(store, runFrom, runTo, used)
          filled[i] = next
        }
        for (let c = find(next, from), last = -2; c <= to; last = c, c = find(next, c + 1)) {
          // A run changes: counted at the first of its cells emptied here (two runs can be next to each other as
          // positions while columns lie between them).
          if (c !== last + 1 || startsRun(store, runFrom, runTo, columns[base + c] as number)) visited++
          next[c] = c + 1
        }
      }
      visits += Math.max(visited, 1)
    }
    // Rows that share their runs are consecutive. One of them changed after one that kept the runs and before another
    // that keeps them splits them: the rows after it read the runs that the rows before it read (see #keepDisplays).
    let shared = -1
    let kept = false
    let split = false
    for (let i = 0; i < count; i++) {
      const runFrom = store.runFrom(i)
      if (runFrom !== shared) {
        shared = runFrom
        kept = false
        split = false
      }
      const next = filled[i]
      if (next === undefined) {
        if (split) this.#keepDisplays = true
        kept = true
      } else {
        if (kept) split = true
        store.setRuns(i, filledRuns(store, runFrom, store.runTo(i), next, used, columns))
      }
    }
  }

  /**
   * The heading, the table that `p` prepared and the drawing text held, after it unless the sheet was cut (it would
   * follow rows that were lost); nothing when there is neither. The sheet is counted if a block stays.
   */
  #addBlocks(p: Preparation, drawings: readonly Drawing[]): void {
    const hasRows = p.cells.length > 0
    if (!hasRows && drawings.length === 0) return
    const out = this.#out
    const m = out.mark()
    this.#addHeading()
    const afterHeading = out.mark()
    let added: AddResult = hasRows ? out.addTable(this.#table(p)) : 'empty'
    if (this.#cut === undefined)
      for (const { kind, text } of drawings) {
        if (added === 'stopped') break
        added = out.add(this.#drawingBlock(kind, text))
      }
    // XLSX-37: a heading does not stay without a block after it. XLSX-10: a sheet counts once a block of it stays.
    if (!out.hasBlocksSince(afterHeading)) out.rollback(m)
    else {
      this.#counted = true
      out.countUnit()
    }
    if (added === 'stopped') throw new StopReading()
  }

  /**
   * Step 1 of the preparation of the table: takes the held rows from the builder, leaves the half row out, applies the
   * merges and finds the columns the runs of the rows that stay cover (usedColumns): a column whose filled cells the
   * merges emptied is left out. Bounded by what is held, the merge visits (see end) and MAX_COLUMNS.
   */
  #prepareStart(): Preparation {
    const store = this.#store
    this.#store = new RunStore()
    const count = store.rows - (this.#half ? 1 : 0)
    const merges = this.#merges
    this.#merges = undefined
    let set = usedColumns(store, count)
    if (merges !== undefined && count > 0) {
      this.#applyMerges(store, count, merges, set)
      // A merge can empty the only filled cell of a column.
      set = usedColumns(store, count)
    }
    return { store, count, columns: set.columns(), set, cells: [], lines: [], rowNumbers: [], hiddenRows: [], next: 0 }
  }

  /**
   * Step 2 of the preparation: builds the rows of the table from row `p.next` of its store on, until at least `cells`
   * table cells are built or no row is left. A row the merges left without a run is skipped. Each row becomes its cells
   * over the columns `p.columns` (every column of a run is one of them, so the columns of a run are consecutive in the
   * table), and its line (rowLine) of its display texts, which are not kept: once the line is built they are forgotten
   * in the store, unless a row still to be built reads them (it shares the row's runs, see #keepDisplays).
   */
  #prepareRows(p: Preparation, cells: number): void {
    const { store, count, set } = p
    const width = p.columns.length
    for (let built = 0; built < cells && p.next < count; ) {
      const i = p.next++
      const runFrom = store.runFrom(i)
      const runTo = store.runTo(i)
      if (runFrom === runTo) continue
      const row = store.rowNumber(i)
      const line = new Array<Cell>(width).fill(null)
      const texts = new Array<string>(width).fill('')
      for (let k = runFrom; k < runTo; k++) {
        const value = store.value(k)
        const text = store.display(k)
        for (let j = set.rank(store.column(k)), end = j + store.count(k); j < end; j++) {
          line[j] = value
          texts[j] = text
        }
      }
      p.cells.push(line)
      p.lines.push(rowLine(line, texts, this.#out.tableText))
      p.rowNumbers.push(row)
      if (store.rowHidden(i)) p.hiddenRows.push(row)
      if (!this.#keepDisplays && (i + 1 === count || store.runFrom(i + 1) !== runFrom))
        for (let k = runFrom; k < runTo; k++) store.clearDisplay(k)
      built += width
    }
  }

  /**
   * The table that `p` prepared (at least one row), with the lines of its rows. With include.hidden on it lists the
   * hidden rows and columns it has, the lists empty when there is none (XLSX-25).
   */
  #table(p: Preparation): TableInput {
    const { columns, rowNumbers } = p
    const columnNumbers = columns.slice()
    const { number, hidden } = this.#sheet
    return {
      rows: p.cells,
      lines: p.lines,
      path: this.#path.slice(),
      source: {
        format: 'xlsx',
        sheet: this.#sheetName,
        sheetNumber: number,
        hidden,
        part: 'table',
        firstRow: rowNumbers[0] as number,
        lastRow: rowNumbers[rowNumbers.length - 1] as number,
        firstColumn: columns[0] as number,
        lastColumn: columns[columns.length - 1] as number,
      },
      rowNumbers,
      columnNumbers,
      ...(this.#exclude
        ? {}
        : { hiddenRows: p.hiddenRows, hiddenColumns: columnNumbers.filter((c) => this.#hidden(c)) }),
      rawStrings: true,
    }
  }

  /** Adds the sheet-name heading, none for a blank name; throws StopReading when it does not fit. */
  #addHeading(): void {
    if (this.#path.length === 0) return
    const { name, number, hidden } = this.#sheet
    const source = { format: 'xlsx', sheet: this.#sheetName, sheetNumber: number, hidden, part: 'sheet-name' } as const
    if (this.#out.add({ kind: 'heading', level: 1, text: name, path: [], source }) === 'stopped')
      throw new StopReading()
  }

  /** A drawing block of the sheet (see drawing), with its own path and source. */
  #drawingBlock(kind: ParaKind, text: string): TextBlock {
    const { number, hidden } = this.#sheet
    const source = { format: 'xlsx', sheet: this.#sheetName, sheetNumber: number, hidden, part: 'drawing' } as const
    const path = this.#path.slice()
    return kind.kind === 'list-item'
      ? { kind: 'list-item', level: kind.level, ordered: kind.ordered, text, path, source }
      : { kind: 'paragraph', text, path, source }
  }

  /**
   * Holds `n` cells from (row, column), `value` and `display` detached, unless they break the bound on what is held
   * (see the class): then the sheet is cut and false is returned. `hidden`: the row is hidden (include.hidden on).
   * `long`: the cell is one no output can show (tooLong), which is never held: the sheet is cut at maxOutputChars where
   * it would be, unless a bound checked before that cuts it first.
   */
  #hold(row: number, column: number, n: number, value: Cell, display: string, hidden: boolean, long = false): boolean {
    const store = this.#store
    const fresh = store.rows === 0 || row > store.rowNumber(store.rows - 1)
    if (fresh) {
      const limit = this.#rowLimit()
      if (limit !== undefined) return this.#cutAt(limit, false)
    }
    // The rows held before this one, with the columns used once it is held (XLSX-20). The columns it marks stay
    // marked when it is not held: the sheet is cut then, and the table is built from what is held (usedColumns).
    const before = fresh ? store.rows : store.rows - 1
    if (this.#use(column, column + n - 1) > 0 && before * this.#used.size > this.#maxCells)
      return this.#cutAt('maxCells', !fresh)
    const chars = display.length * n
    const rowChars = (fresh ? 0 : this.#rowChars) + chars
    if (long || rowChars > this.#maxChars) return this.#cutAt('maxOutputChars', !fresh)

    this.#runs++
    // A row that shares the runs of the row it repeats gets its own copy of them first (see RunStore.addRun).
    if (fresh) store.addRow(row, hidden)
    store.addRun(column, n, value, display)
    this.#rowChars = rowChars
    this.#heldChars += chars
    return true
  }

  /**
   * The bound on the merge visits (see #applyMerges) and on the merges recorded (see merge), where `held` is the held
   * rows and runs + MAX_COLUMNS (spec §5.2, §9). With maxCells Infinity it is `held`. Otherwise it is maxCells +
   * MAX_COLUMNS, but no more than the default limits' bound or `held`, whichever is larger: at or below the default
   * limits that is maxCells + MAX_COLUMNS, and a larger finite maxCells never lets end() take more visits than either
   * the default limits or what is held allow (with maxCells 1e12, merges × rows would otherwise be unbounded).
   */
  #visitBound(held: number): number {
    const maxCells = this.#maxCells
    if (maxCells === Number.POSITIVE_INFINITY) return held
    return Math.min(maxCells + MAX_COLUMNS, Math.max(DEFAULT_VISITS, held))
  }

  /** Whether no more cells of the sheet are taken (see cells): cut, prepared or ended, output stopped, or an excluded
   *  hidden sheet already counted. */
  #closed(): boolean {
    return (
      this.#cut !== undefined ||
      this.#preparation !== undefined ||
      this.#ended ||
      this.#out.stopped ||
      (this.#excludedSheet && this.#found)
    )
  }

  /** A filled cell or drawing text was read: a hidden sheet is counted, once (spec §8.6). */
  #see(): void {
    if (this.#found) return
    this.#found = true
    if (this.#sheet.hidden) this.#out.countHidden('sheets')
  }

  /** Fixes the hidden columns, once (see hideColumns): the difference array becomes the prefix counts of #columns. */
  #fix(): void {
    if (this.#fixed) return
    this.#fixed = true
    const p = this.#diff
    if (p === undefined) return
    this.#diff = undefined
    for (let c = 1, depth = 0, shown = 0; c <= MAX_COLUMNS; c++) {
      depth += p[c] as number
      if (depth === 0) shown++
      p[c] = shown
    }
    this.#columns = p
  }

  /** How many of columns `first`…`last` (within 1…MAX_COLUMNS, first ≥ 1) are not hidden. */
  #shown(first: number, last: number): number {
    const p = this.#columns
    return p === undefined ? last - first + 1 : (p[last] as number) - (p[first - 1] as number)
  }

  /** Whether `column` is a hidden column of the sheet (false for anything that is not a column of it). */
  #hidden(column: number): boolean {
    const p = this.#columns
    return (
      p !== undefined && Number.isInteger(column) && column >= 1 && column <= MAX_COLUMNS && p[column] === p[column - 1]
    )
  }

  /**
   * Counts the hidden columns of `first`…`last` not counted yet (spec §8.6), each once. Their next pointers skip the
   * columns counted or not hidden, and find halves the paths it follows, so a run costs amortized logarithmic time at
   * worst, not time in proportion to the columns it covers.
   */
  #countColumns(first: number, last: number): void {
    let next = this.#uncounted
    if (next === undefined) {
      const p = this.#columns as Int32Array
      next = new Int32Array(MAX_COLUMNS + 2)
      for (let c = 0; c <= MAX_COLUMNS; c++) next[c] = c > 0 && p[c] === p[c - 1] ? c : c + 1
      next[MAX_COLUMNS + 1] = MAX_COLUMNS + 1
      this.#uncounted = next
    }
    for (let c = find(next, first); c <= last; c = find(next, c + 1)) {
      next[c] = c + 1
      this.#columnsHidden++
    }
  }

  /** The limit at which a new row would cut the sheet (see the class), checked before its first filled cell. */
  #rowLimit(): OutputLimit | undefined {
    const held = this.#store.rows
    if (held * this.#used.size > this.#maxCells) return 'maxCells'
    if (this.#heldChars > this.#maxChars) return 'maxOutputChars'
    // No row past maxRows is taken: the table could output none of it.
    if (held >= this.#maxRows) return 'maxRows'
    return undefined
  }

  /**
   * Marks columns `first`…`last` used (see #used) and returns how many of them were not used before: a step per 32
   * columns, so what the held runs cost is within the held cells / 32 + the runs.
   */
  #use(first: number, last: number): number {
    return this.#used.add(first, last)
  }

  /** Cuts the sheet at `limit`; `half`: within its last held row. */
  #cutAt(limit: OutputLimit, half: boolean): false {
    this.#cut = limit
    this.#half = half
    return false
  }
}

/** The first index below `n` for which `before` is false; `before` holds for a prefix of the indexes. */
function search(n: number, before: (i: number) => boolean): number {
  let low = 0
  let high = n
  while (low < high) {
    const middle = (low + high) >>> 1
    if (before(middle)) low = middle + 1
    else high = middle
  }
  return low
}

/**
 * The next-filled pointers of a row whose runs are `from`…`to` (exclusive) of `store` (see #applyMerges), over the
 * positions of its columns among the columns `used` (all those of its runs among them), its first column at index 0: a
 * filled position points to itself, an empty one to the position after it, and the index past the row's last column to
 * itself. One entry per used column from the row's first to its last: within the held area.
 */
function filledColumns(store: RunStore, from: number, to: number, used: ColumnSet): Int32Array {
  const base = used.rank(store.column(from))
  const width = used.rank(store.column(to - 1) + store.count(to - 1)) - base
  const next = new Int32Array(width + 1)
  for (let c = 0; c < width; c++) next[c] = c + 1
  // The columns of a run are used, so its cells are at consecutive positions.
  for (let k = from; k < to; k++)
    for (let c = used.rank(store.column(k)) - base, end = c + store.count(k); c < end; c++) next[c] = c
  next[width] = width
  return next
}

/**
 * The first index at or after `c` that points to itself in `next`; halves the paths it follows. In the next-filled
 * pointers of a row (filledColumns) that is the first filled column or the index past the row; in the hidden columns
 * not counted (SheetBuilder.#countColumns), the first of them or MAX_COLUMNS + 1.
 */
function find(next: Int32Array, c: number): number {
  while (next[c] !== c) {
    const after = next[next[c] as number] as number
    next[c] = after
    c = after
  }
  return c
}

/**
 * The columns that a run of rows 0…count-1 of `store` covers; rows without runs add none. A row whose range of runs is
 * that of the row before it (repeatRow) adds nothing more, so the work is a step per run and per 32 columns it covers
 * (ColumnSet.add): within the held cells / 32 + the runs. Ranges are compared by both ends: a row the merges left
 * without a run has an empty range where the store ended, and the next row they change gets its runs from there
 * (RunStore.setRuns).
 */
function usedColumns(store: RunStore, count: number): ColumnSet {
  const set = new ColumnSet(MAX_COLUMNS)
  let sharedFrom = -1
  let sharedTo = -1
  for (let i = 0; i < count; i++) {
    const from = store.runFrom(i)
    const to = store.runTo(i)
    if (from === sharedFrom && to === sharedTo) continue
    sharedFrom = from
    sharedTo = to
    for (let k = from; k < to; k++) set.add(store.column(k), store.column(k) + store.count(k) - 1)
  }
  return set
}

/** Whether a run of `from`…`to` (exclusive) of `store` starts at `column`. */
function startsRun(store: RunStore, from: number, to: number, column: number): boolean {
  const k = from + search(to - from, (j) => store.column(from + j) < column)
  return k < to && store.column(k) === column
}

/**
 * The runs of a row, `from`…`to` (exclusive) of `store`, left with the cells `next` marks filled (filledColumns, over
 * the positions of the columns `used`, the column at each position in `columns`): the parts of each run (the whole run
 * when the merges emptied none of its cells), as new objects.
 */
function filledRuns(
  store: RunStore,
  from: number,
  to: number,
  next: Int32Array,
  used: ColumnSet,
  columns: readonly number[],
): Run[] {
  const base = used.rank(store.column(from))
  const parts: Run[] = []
  for (let k = from; k < to; k++) {
    const start = used.rank(store.column(k)) - base
    const end = start + store.count(k)
    for (let c = find(next, start); c < end; ) {
      let d = c + 1
      while (d < end && next[d] === d) d++
      // Within a run, consecutive positions are consecutive columns.
      parts.push({
        column: columns[base + c] as number,
        count: d - c,
        value: store.value(k),
        display: store.display(k),
      })
      c = find(next, d)
    }
  }
  return parts
}
