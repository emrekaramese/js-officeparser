import type { Cell } from '../../api/types'
import { ChunkedInt32, ChunkedList } from '../../core/chunked'

// The cells of a sheet while it is read (SheetBuilder): rows and their runs in flat chunked lists instead of an object
// per row and per run, so that a sheet costs about 12 bytes a row and 21 a run while it is held (spec §5.2).

/** `count` equal filled cells from `column` to the right. Its strings are detached. */
export interface Run {
  readonly column: number
  readonly count: number
  readonly value: Cell
  /** The text form of the cell (spec §8.1). */
  readonly display: string
}

/** A row with its runs, ascending and disjoint: a view that RunStore.row builds. */
export interface Row {
  readonly row: number
  readonly hidden: boolean
  readonly runs: Run[]
}

/** The multiplier of a run's count in its packed integer: above the largest column (16,384). */
const COUNT_UNIT = 32_768

/** The column of a packed run: the bits below COUNT_UNIT. */
const COLUMN_MASK = COUNT_UNIT - 1

/**
 * The rows of a sheet, in order, each pointing at a range of runs. A row is its number (negative when it is hidden) and
 * the start and end (exclusive) of its range; a run is its column and count packed into one integer ((count − 1) ×
 * 32,768 + column, for columns and counts of 1…16,384), its value and its display text.
 *
 * Runs are added to the last row only. A row that repeatRow makes shares the range of the row before it, so repeating
 * a row copies none of its runs; the shared runs are copied to the end, once, when the row gets a run of its own, so a
 * range is never changed under another row. setRuns gives a row a new range at the end, leaving the old runs where they
 * are (still shared by the rows that point at them).
 */
export class RunStore {
  /** The number of each row, negative when the row is hidden. */
  readonly #numbers = new ChunkedInt32()
  /** The range of runs of each row: from its start to its end (exclusive). */
  readonly #from = new ChunkedInt32()
  readonly #to = new ChunkedInt32()
  /** The column and count of each run, packed (see the class). */
  readonly #packed = new ChunkedInt32()
  readonly #values = new ChunkedList<Cell>()
  readonly #displays = new ChunkedList<string>()

  /** The rows held. */
  get rows(): number {
    return this.#numbers.length
  }

  /** The runs held: a range that rows share counts once. */
  get runs(): number {
    return this.#packed.length
  }

  /** A new last row (`row` ≥ 1), with no run yet. */
  addRow(row: number, hidden: boolean): void {
    const end = this.#packed.length
    this.#numbers.push(hidden ? -row : row)
    this.#from.push(end)
    this.#to.push(end)
  }

  /**
   * Adds a run to the last row (columns and counts of 1…16,384, after its runs). When that row does not own the range
   * at the end of the store (it shares the range of the row before it, or setRuns gave it one that other runs follow),
   * its runs are first copied to the end and the row points at the copy.
   */
  addRun(column: number, count: number, value: Cell, display: string): void {
    const last = this.#numbers.length - 1
    if (last < 0) throw new Error('A run needs a row to go in: addRow first')
    const from = this.#from.at(last)
    const to = this.#to.at(last)
    if (to !== this.#packed.length || (last > 0 && this.#from.at(last - 1) === from)) {
      const start = this.#packed.length
      for (let k = from; k < to; k++) this.#push(this.#packed.at(k), this.#values.at(k), this.#displays.at(k))
      this.#from.set(last, start)
    }
    this.#push((count - 1) * COUNT_UNIT + column, value, display)
    this.#to.set(last, this.#packed.length)
  }

  /** A new last row `row` with the range and the hidden flag of the last row: no run is copied. */
  repeatRow(row: number): void {
    const last = this.#numbers.length - 1
    if (last < 0) throw new Error('A row needs a row before it to repeat')
    this.#numbers.push(this.#numbers.at(last) < 0 ? -row : row)
    this.#from.push(this.#from.at(last))
    this.#to.push(this.#to.at(last))
  }

  /** Points row `index` at `runs`, added at the end (no run gives an empty range); no other row changes. */
  setRuns(index: number, runs: readonly Run[]): void {
    const start = this.#packed.length
    for (const { column, count, value, display } of runs) this.#push((count - 1) * COUNT_UNIT + column, value, display)
    this.#from.set(index, start)
    this.#to.set(index, this.#packed.length)
  }

  rowNumber(index: number): number {
    return Math.abs(this.#numbers.at(index))
  }

  rowHidden(index: number): boolean {
    return this.#numbers.at(index) < 0
  }

  /** The first run of row `index`. */
  runFrom(index: number): number {
    return this.#from.at(index)
  }

  /** The run after the last of row `index`: runFrom(index) when the row has none. */
  runTo(index: number): number {
    return this.#to.at(index)
  }

  column(run: number): number {
    return this.#packed.at(run) & COLUMN_MASK
  }

  count(run: number): number {
    return Math.floor(this.#packed.at(run) / COUNT_UNIT) + 1
  }

  value(run: number): Cell {
    return this.#values.at(run)
  }

  display(run: number): string {
    return this.#displays.at(run)
  }

  /** Forgets the display text of `run`: it becomes ''. */
  clearDisplay(run: number): void {
    this.#displays.set(run, '')
  }

  /** Row `index` as new objects that share nothing with the store. */
  row(index: number): Row {
    const runs: Run[] = []
    for (let k = this.runFrom(index), to = this.runTo(index); k < to; k++)
      runs.push({ column: this.column(k), count: this.count(k), value: this.value(k), display: this.display(k) })
    return { row: this.rowNumber(index), hidden: this.rowHidden(index), runs }
  }

  #push(packed: number, value: Cell, display: string): void {
    this.#packed.push(packed)
    this.#values.push(value)
    this.#displays.push(display)
  }
}
