import type { Cell } from '../../api/types'
import { Int32List } from '../../core/int32-list'
import { capElement, cellHasText, type OutputLimit, type ResultBuilder, StopReading } from '../../core/result'
import { detach } from '../../core/strings'
import { normalizeText } from '../../text/normalize'
import type { ParaKind } from '../wordproc/builder'

// The shared output rules of one sheet (roadmap §3.3; spec §7, §7.1, §7.2, §8.4, §8.6, §9). The spreadsheet readers
// (XLSX; XLSB, XLS and ODS later) give the cells of a sheet in reading order: this module holds them run-length coded,
// within a bound set by the output limits, and builds the sheet's heading and its one table at the end. It knows
// rows, columns and blocks, never a file format.

/** The largest row number of a sheet (XLSX: row 1,048,576). */
export const MAX_ROWS = 1_048_576

/** The largest column number of a sheet (XLSX: column XFD). */
export const MAX_COLUMNS = 16_384

export interface SheetInfo {
  readonly name: string
  /** 1-based tab order, chart sheets and hidden sheets counted (XLSX-26). */
  readonly number: number
  readonly hidden: boolean
}

/** `count` equal filled cells from `column` to the right. Its strings are detached. */
interface Run {
  readonly column: number
  readonly count: number
  readonly value: Cell
  /** The text form of the cell (spec §8.1). */
  readonly display: string
}

/** A row with at least one filled cell. */
interface Row {
  readonly row: number
  readonly hidden: boolean
  /**
   * Ascending and disjoint. The rows repeatRow makes share the array of the row they repeat, so it is copied before
   * it changes.
   */
  runs: Run[]
}

/**
 * The cells of one sheet and its blocks. Only filled cells are held (cellHasText), as runs: an empty cell or row is
 * never held, repeated cells are never materialized, and repeated rows share their runs (XLSX-07).
 *
 * What is held is bounded by the output limits (spec §5.2, §9), so that memory stays proportional to the output:
 * - when the first filled cell of a new row comes, the rows held so far must fit maxCells at the width held so far, and
 *   their text (the display length of each held cell) must not pass maxOutputChars;
 * - a cell or run that widens the column range (either way, a row's first cell included) must keep the rows held
 *   before its row within maxCells at the new width (XLSX-20);
 * - the text of the row being read must not pass maxOutputChars.
 * The first cell that breaks one of these cuts the sheet: that row is never output (a half row never is), and cells and
 * repeatRow return false from then on. So at most one row past what maxCells allows is held: the table end() builds is
 * never larger than maxCells + MAX_COLUMNS cells, and addTable usually sees the cut itself and reports it. When it does
 * not, end() stops the output at the limit that cut the sheet, so that no row is lost without a warning.
 *
 * Merged ranges (merge) are recorded as four integers each, at most maxCells + MAX_COLUMNS of them, and end() applies
 * them to the held rows within as many visits, or within the held rows and runs + MAX_COLUMNS visits when maxCells is
 * Infinity (see #applyMerges), never materializing a range.
 */
export class SheetBuilder {
  readonly #out: ResultBuilder
  readonly #sheet: SheetInfo
  /** limits.maxCells and limits.maxOutputChars: the bounds on what is held (see the class). */
  readonly #maxCells: number
  readonly #maxChars: number
  /** maxCells + MAX_COLUMNS: the bound on the merges held and on the visits that apply them (see #applyMerges);
   *  Infinity when maxCells is. */
  readonly #maxVisits: number
  /** source.sheet of every block: the name as written, capped like a path element (it repeats in every block). */
  readonly #sheetName: string
  /** The path of the sheet's blocks other than its heading: the normalized name, or none when it is blank. */
  readonly #path: readonly string[]
  /** The held rows, ascending. */
  #rows: Row[] = []
  /** The first and last column held; MAX_COLUMNS + 1 and 0 while nothing is. */
  #first = MAX_COLUMNS + 1
  #last = 0
  /** The last column of the last held row: a later cell of that row must start after it. */
  #rowEnd = 0
  /** The text of the last held row, and of all held rows (display length of each cell). */
  #rowChars = 0
  #heldChars = 0
  /** The last held row shares its runs with the row it repeats (repeatRow). */
  #shared = false
  /** The merged ranges, corrected and clipped: first row, first column, last row, last column of each; none yet. */
  #merges: Int32List | undefined = undefined
  /** The limit that cut the sheet, once cut. */
  #cut: OutputLimit | undefined = undefined
  /** The sheet was cut within its last held row, which is then not output. */
  #half = false
  #ended = false

  constructor(out: ResultBuilder, sheet: SheetInfo) {
    this.#out = out
    this.#sheet = sheet
    this.#maxCells = out.limits.maxCells
    this.#maxChars = out.limits.maxOutputChars
    this.#maxVisits = this.#maxCells + MAX_COLUMNS
    this.#sheetName = detach(capElement(sheet.name))
    const title = normalizeText(sheet.name)
    this.#path = title === '' ? [] : [capElement(title)]
  }

  /** Call before the cells of the row. */
  // biome-ignore lint/correctness/noUnusedFunctionParameters: the roadmap §3.3 signature; the body is not written yet
  hideRow(row: number): void {
    // Hidden rows are not applied yet.
  }

  /** Inclusive, 1-based; call before any cell. */
  // biome-ignore lint/correctness/noUnusedFunctionParameters: the roadmap §3.3 signature; the body is not written yet
  hideColumns(first: number, last: number): void {
    // Hidden columns are not applied yet.
  }

  /** `count` (≥ 1) equal cells from (row, column) to the right. Rows ascending; columns ascending within a row;
   *  a cell out of that order is dropped. `display` is the cell's text form (§8.1, XLSX-28…34).
   *  Returns false once nothing more of this sheet can enter the output: output full, or an excluded hidden
   *  sheet whose first filled cell is found (spec §8.6). The reader then stops reading this sheet's cells.
   *
   *  A cell that is not filled (cellHasText), a cell outside rows 1…MAX_ROWS or columns 1…MAX_COLUMNS, a count below
   *  1 and a row, column or count that is not an integer are dropped; a run is clipped at MAX_COLUMNS. "Output full"
   *  includes the cut of the held rows (see the class) and a call after end(). */
  cells(row: number, column: number, count: number, value: Cell, display: string): boolean {
    if (this.#cut !== undefined || this.#ended || this.#out.stopped) return false
    if (!Number.isInteger(row) || !Number.isInteger(column) || !Number.isInteger(count)) return true
    if (row < 1 || row > MAX_ROWS || column < 1 || column > MAX_COLUMNS || count < 1) return true
    const rows = this.#rows
    const current = rows.at(-1)
    const lastRow = current === undefined ? 0 : current.row
    if (row < lastRow || (row === lastRow && column <= this.#rowEnd)) return true
    if (!cellHasText(value)) return true
    const fresh = row > lastRow
    if (fresh) {
      const limit = this.#rowLimit()
      if (limit !== undefined) return this.#cutAt(limit, false)
    }
    const end = Math.min(column + count - 1, MAX_COLUMNS)
    const first = Math.min(this.#first, column)
    const last = Math.max(this.#last, end)
    // The rows held before this one, at the new width (XLSX-20).
    const before = fresh ? rows.length : rows.length - 1
    if ((first < this.#first || last > this.#last) && before * this.#width(first, last) > this.#maxCells)
      return this.#cutAt('maxCells', !fresh)
    const n = end - column + 1
    const chars = display.length * n
    const rowChars = (fresh ? 0 : this.#rowChars) + chars
    if (rowChars > this.#maxChars) return this.#cutAt('maxOutputChars', !fresh)

    const v = typeof value === 'string' ? detach(value) : value
    const run: Run = {
      column,
      count: n,
      value: v,
      display: typeof v === 'string' && display === value ? v : detach(display),
    }
    if (fresh || current === undefined) {
      rows.push({ row, hidden: false, runs: [run] })
      this.#shared = false
    } else {
      if (this.#shared) {
        current.runs = current.runs.slice()
        this.#shared = false
      }
      current.runs.push(run)
    }
    this.#first = first
    this.#last = last
    this.#rowEnd = end
    this.#rowChars = rowChars
    this.#heldChars += chars
    return true
  }

  /** Repeats the cells of row `row` on the next `count` rows (ODS number-rows-repeated with content).
   *
   *  Only the last held row is repeated, and its hidden flag goes with it; the rows stop at MAX_ROWS and pass the
   *  bound on what is held one by one (see the class). Another row, and a count below 1 or not an integer, are ignored
   *  (true). Returns false when cells would. */
  repeatRow(row: number, count: number): boolean {
    if (this.#cut !== undefined || this.#ended || this.#out.stopped) return false
    const rows = this.#rows
    const repeated = rows.at(-1)
    if (repeated === undefined || repeated.row !== row || !Number.isInteger(count) || count < 1) return true
    const n = Math.min(count, MAX_ROWS - row)
    for (let k = 1; k <= n; k++) {
      const limit = this.#rowLimit()
      if (limit !== undefined) return this.#cutAt(limit, false)
      rows.push({ row: row + k, hidden: repeated.hidden, runs: repeated.runs })
      this.#heldChars += this.#rowChars
      this.#shared = true
    }
    return true
  }

  /** XLSX-08: value top-left, the other filled cells of the range become null; never materializes the range.
   *
   *  Only records the range: end() applies it, to the rows held then. The corners of a reversed range are swapped. A
   *  range that starts before row 1 or column 1 is dropped (as cells outside the sheet are); the part past MAX_ROWS
   *  and MAX_COLUMNS is clipped. A range of one cell after that is not recorded and costs no visit. A coordinate that
   *  is not an integer drops the merge, as do a call after end() and a stopped output. At most
   *  maxCells + MAX_COLUMNS merges are recorded: end() could apply no more (see #applyMerges). */
  merge(firstRow: number, firstColumn: number, lastRow: number, lastColumn: number): void {
    if (this.#ended || this.#out.stopped) return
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
    if (merges.length >= 4 * this.#maxVisits) return
    merges.push(top)
    merges.push(left)
    merges.push(bottom)
    merges.push(right)
  }

  /** XLSX-16: one FORMULA_RESULT_MISSING warning per sheet, with count, on `part`. */
  // biome-ignore lint/correctness/noUnusedFunctionParameters: the roadmap §3.3 signature; the body is not written yet
  formulaResultMissing(part: string): void {
    // Not reported yet.
  }

  /** A drawing text block after the table (XLSX-12), source part 'drawing'. */
  // biome-ignore lint/correctness/noUnusedFunctionParameters: the roadmap §3.3 signature; the body is not written yet
  drawing(kind: ParaKind, text: string): void {
    // Drawing text is not added yet.
  }

  /** Adds the sheet-name heading and the table (or nothing, XLSX-10), counts the sheet (stats.sheets) and its
   *  hidden rows and columns. Throws StopReading once the output stops.
   *
   *  Synchronous: its one pass is bounded by what is held and by the merge visits: maxCells + MAX_COLUMNS, or when
   *  maxCells is Infinity the held rows and runs + MAX_COLUMNS, so that the pass stays linear in what is held (see
   *  #applyMerges). The reader yields just before it. A second call does nothing. */
  end(): void {
    if (this.#ended) return
    this.#ended = true
    let rows = this.#rows
    this.#rows = []
    if (this.#half) rows.pop()
    const merges = this.#merges
    this.#merges = undefined
    if (merges !== undefined && rows.length > 0) rows = this.#applyMerges(rows, merges)
    // The column range of what is left.
    let first = MAX_COLUMNS + 1
    let last = 0
    for (const { runs } of rows) {
      const head = runs[0] as Run
      const tail = runs[runs.length - 1] as Run
      first = Math.min(first, head.column)
      last = Math.max(last, tail.column + tail.count - 1)
    }
    if (rows.length > 0) this.#addBlocks(rows, first, last)
    // The cut dropped rows that the table did not report (it fit, or no row was left): stop the output there.
    if (this.#cut !== undefined && !this.#out.stopped) {
      this.#out.stop(this.#cut)
      throw new StopReading()
    }
  }

  /** Whether a cell at (row, column) would be left out of the output: the sheet is an excluded hidden sheet, or
   *  include.hidden is off and the row (the one last given to hideRow) or the column is hidden. */
  // biome-ignore lint/correctness/noUnusedFunctionParameters: the roadmap §3.3 signature; the body is not written yet
  excludes(row: number, column: number): boolean {
    return false
  }

  /**
   * Applies `merges` to `rows` (not empty) in their order and returns the rows left with a filled cell (XLSX-08).
   *
   * A merge empties the filled cells of its range but the top-left one. Its rows are found among the held rows by
   * binary search. A row it empties cells of gets, once, next-filled pointers over the row's own columns (see
   * filledColumns), so a merge skips the cells already empty and each cell is emptied once; no range is materialized.
   * The rows changed get new runs at the end, so the runs that repeatRow shares are never changed.
   *
   * CPU bound: a visit is each held row in a merge's rows and each run (or part of one left by an earlier merge) it
   * changes, and a merge is at least one. Once maxCells + MAX_COLUMNS visits are reached, the merges left are not
   * applied, with no warning: a merge is formatting, not data. When maxCells is Infinity the bound is the held rows and
   * runs (counted here, before the merges) + MAX_COLUMNS, so that end() stays linear in what is held (spec §5.2, §9).
   */
  #applyMerges(rows: readonly Row[], merges: Int32List): Row[] {
    let maxVisits = this.#maxVisits
    if (maxVisits === Number.POSITIVE_INFINITY) {
      maxVisits = rows.length + MAX_COLUMNS
      for (const { runs } of rows) maxVisits += runs.length
    }
    const filled: (Int32Array | undefined)[] = new Array(rows.length)
    let visits = 0
    for (let k = 0; k < merges.length && visits < maxVisits; k += 4) {
      const top = merges.at(k)
      const left = merges.at(k + 1)
      const bottom = merges.at(k + 2)
      const right = merges.at(k + 3)
      let visited = 0
      for (let i = search(rows.length, (j) => (rows[j] as Row).row < top); i < rows.length; i++) {
        const { row, runs } = rows[i] as Row
        if (row > bottom) break
        visited++
        // The cells the merge empties in this row (all of its columns but the top-left cell), as indexes from the
        // row's first column.
        const base = (runs[0] as Run).column
        const tail = runs[runs.length - 1] as Run
        const from = Math.max(row === top ? left + 1 : left, base) - base
        const to = Math.min(right, tail.column + tail.count - 1) - base
        if (from > to) continue
        let next = filled[i]
        if (next === undefined) {
          // A row gets its pointers when a merge first empties a cell of it: skip it while no run meets those cells.
          const met = search(runs.length, (j) => {
            const run = runs[j] as Run
            return run.column + run.count - 1 < base + from
          })
          if (met === runs.length || (runs[met] as Run).column > base + to) continue
          next = filledColumns(runs)
          filled[i] = next
        }
        for (let c = find(next, from), last = -2; c <= to; last = c, c = find(next, c + 1)) {
          // A run changes: counted at the first of its cells emptied here.
          if (c !== last + 1 || startsRun(runs, base + c)) visited++
          next[c] = c + 1
        }
      }
      visits += Math.max(visited, 1)
    }
    const kept: Row[] = []
    for (let i = 0; i < rows.length; i++) {
      const held = rows[i] as Row
      const next = filled[i]
      if (next === undefined) kept.push(held)
      else {
        const runs = filledRuns(held.runs, next)
        if (runs.length > 0) kept.push({ row: held.row, hidden: held.hidden, runs })
      }
    }
    return kept
  }

  /** The heading and the table of `rows` (not empty) over columns `first`…`last`; the sheet is counted if one stays. */
  #addBlocks(rows: readonly Row[], first: number, last: number): void {
    const out = this.#out
    const { name, number, hidden } = this.#sheet
    const width = this.#width(first, last)
    const cells: Cell[][] = []
    const display: string[][] = []
    const rowNumbers: number[] = []
    for (const { row, runs } of rows) {
      const line = new Array<Cell>(width).fill(null)
      const texts = new Array<string>(width).fill('')
      for (const run of runs)
        for (let j = run.column - first, end = j + run.count; j < end; j++) {
          line[j] = run.value
          texts[j] = run.display
        }
      cells.push(line)
      display.push(texts)
      rowNumbers.push(row)
    }
    const columnNumbers = Array.from({ length: width }, (_, j) => first + j)

    const sheet = this.#sheetName
    const m = out.mark()
    if (this.#path.length > 0) {
      const source = { format: 'xlsx', sheet, sheetNumber: number, hidden, part: 'sheet-name' } as const
      if (out.add({ kind: 'heading', level: 1, text: name, path: [], source }) === 'stopped') throw new StopReading()
    }
    const afterHeading = out.mark()
    const added = out.addTable({
      rows: cells,
      display,
      path: this.#path.slice(),
      source: {
        format: 'xlsx',
        sheet,
        sheetNumber: number,
        hidden,
        part: 'table',
        firstRow: (rows[0] as Row).row,
        lastRow: (rows[rows.length - 1] as Row).row,
        firstColumn: first,
        lastColumn: last,
      },
      rowNumbers,
      columnNumbers,
      rawStrings: true,
    })
    // XLSX-37: a heading does not stay without its table. XLSX-10: a sheet counts once a block of it stays.
    if (!out.hasBlocksSince(afterHeading)) out.rollback(m)
    else out.countUnit()
    if (added === 'stopped') throw new StopReading()
  }

  /** The limit at which a new row would cut the sheet (see the class), checked before its first filled cell. */
  #rowLimit(): OutputLimit | undefined {
    const held = this.#rows.length
    if (held > 0 && held * this.#width(this.#first, this.#last) > this.#maxCells) return 'maxCells'
    if (this.#heldChars > this.#maxChars) return 'maxOutputChars'
    return undefined
  }

  /** The output width of columns `first`…`last`. */
  #width(first: number, last: number): number {
    return last - first + 1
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
 * The next-filled pointers of a row (see #applyMerges), its first column at index 0: a filled column points to itself,
 * an empty one to the column after it, and the index past the row's last column to itself. One entry per column of
 * the row: within the held area.
 */
function filledColumns(runs: readonly Run[]): Int32Array {
  const base = (runs[0] as Run).column
  const tail = runs[runs.length - 1] as Run
  const width = tail.column + tail.count - base
  const next = new Int32Array(width + 1)
  for (let c = 0; c < width; c++) next[c] = c + 1
  for (const { column, count } of runs) for (let c = column - base, end = c + count; c < end; c++) next[c] = c
  next[width] = width
  return next
}

/** The first filled column at or after `c` (or the index past the row); halves the paths it follows. */
function find(next: Int32Array, c: number): number {
  while (next[c] !== c) {
    const after = next[next[c] as number] as number
    next[c] = after
    c = after
  }
  return c
}

/** Whether a run of `runs` starts at `column`. */
function startsRun(runs: readonly Run[], column: number): boolean {
  return runs[search(runs.length, (j) => (runs[j] as Run).column < column)]?.column === column
}

/** The runs of a row left with the cells `next` marks filled: the parts of each run, or the run itself when it is whole. */
function filledRuns(runs: readonly Run[], next: Int32Array): Run[] {
  const base = (runs[0] as Run).column
  const parts: Run[] = []
  for (const run of runs) {
    const end = run.column - base + run.count
    for (let c = find(next, run.column - base); c < end; ) {
      let d = c + 1
      while (d < end && next[d] === d) d++
      parts.push(d - c === run.count ? run : { column: base + c, count: d - c, value: run.value, display: run.display })
      c = find(next, d)
    }
  }
  return parts
}
