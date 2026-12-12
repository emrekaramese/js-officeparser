import type { Cell } from '../../api/types'
import { cellHasText } from '../../core/result'
import { normalizeText } from '../../text/normalize'

/** The widest span of a cell, skip or covered run when the table's column count is not known (Word writes at most 63). */
const MAX_SPAN = 1024

/** The column count of a table as a grid reads it: known when finite and at least 1 (then floored), else unknown. */
export function knownColumns(columns: number | undefined): number | undefined {
  return columns !== undefined && Number.isFinite(columns) && columns >= 1 ? Math.floor(columns) : undefined
}

/**
 * The positions a cell, skip or covered run of `n` takes at position `cursor` of its row: Math.floor(n) when finite
 * and at least 1, else 1; at most max(1, columns - cursor) when `columns` (knownColumns) is known, else at most 1024.
 * TableGrid and the flattened tables of WordprocBuilder share it.
 */
export function spanAt(n: number, columns: number | undefined, cursor: number): number {
  const span = Number.isFinite(n) && n >= 1 ? Math.floor(n) : 1
  if (columns === undefined) return Math.min(span, MAX_SPAN)
  return Math.min(span, Math.max(1, columns - cursor))
}

/**
 * The grid of one word-processing table (spec §7.1), built from the cell events of a reader. Each row has a cursor:
 * `cell(value, n)` writes `value` at the cursor and null over the other positions it spans; `covered(n)` and `skip(n)`
 * make `n` positions null. A span that is not finite or is below 1 is 1 (after Math.floor); it is at most
 * max(1, columns - cursor) when the columns are known, else at most 1024. A cell that starts past the known columns is
 * kept and widens the grid.
 *
 * Memory is bounded by `maxCells`, not by the table. ResultBuilder.addTable outputs at most the first rows whose area
 * is within maxCells, so a stored row holds at most floor(maxCells) + 1 positions, and once the stored positions
 * exceed maxCells no new row is stored. For a row that is not stored, and for the positions a stored row cannot hold,
 * only the normalized text of the first cell with text is remembered. A row with no position is not stored and counts
 * for nothing.
 *
 * rows() returns the rows addTable can output and the first one it cannot (so addTable cuts there). When the text lies
 * only where rows() does not return it, rows() adds one internal row `[text, null, ...]`: addTable never outputs it,
 * but the table is then cut instead of dropped as empty (the contract of the PPTX TableReader.rows()).
 */
export class TableGrid {
  readonly #columns: number | undefined
  readonly #maxCells: number
  /** The most positions a stored row holds. */
  readonly #cap: number
  /** The stored rows, unpadded. */
  readonly #rows: Cell[][] = []
  /** The positions the stored rows count for. */
  #stored = 0
  /** The widest stored row, in positions, at most #cap. */
  #widest = 0
  /** The normalized text of the first cell with text that is not held; undefined until found. */
  #unheld: string | undefined = undefined
  /** Whether a row or a position was not held. */
  #overflow = false
  /** The open row's held cells; undefined when it is not stored or no row is open. */
  #row: Cell[] | undefined = undefined
  #open = false
  #cursor = 0

  constructor(columns: number | undefined, maxCells: number) {
    this.#columns = knownColumns(columns)
    this.#maxCells = maxCells
    this.#cap = Math.floor(maxCells) + 1
  }

  /**
   * Whether the grid left out a row or a position: a row not stored, a position a row cannot hold, a stored row
   * rows() does not return, or known columns past floor(maxCells) + 1 (rows() leaves those out; columns equal to
   * floor(maxCells) + 1 are all kept).
   */
  get cut(): boolean {
    if (this.#overflow) return true
    if (this.#rows.length > this.#keep(this.#width())) return true
    return this.#columns !== undefined && this.#columns > this.#cap && this.#rows.length > 0
  }

  beginRow(): void {
    this.#open = true
    this.#cursor = 0
    this.#row = this.#stored > this.#maxCells ? undefined : []
  }

  /** Writes `value` at the cursor and null over the other `columns` - 1 positions it spans. */
  cell(value: string | null, columns: number): void {
    if (!this.#open) return
    const at = this.#cursor
    this.#cursor += this.#span(columns)
    if (value === null) return
    const row = this.#row
    if (row !== undefined && at < this.#cap) {
      while (row.length < at) row.push(null)
      row[at] = value
    } else if (this.#unheld === undefined && cellHasText(value)) {
      this.#unheld = normalizeText(value)
    }
  }

  /** `columns` positions that a merge from above covers: null. */
  covered(columns: number): void {
    if (this.#open) this.#cursor += this.#span(columns)
  }

  /** `columns` positions before or after the cells (gridBefore, gridAfter): null. */
  skip(columns: number): void {
    if (this.#open) this.#cursor += this.#span(columns)
  }

  endRow(): void {
    if (!this.#open) return
    this.#open = false
    const row = this.#row
    this.#row = undefined
    const width = this.#cursor
    if (width === 0) return
    if (row === undefined) {
      this.#overflow = true
      return
    }
    if (width > this.#cap) this.#overflow = true
    const held = Math.min(width, this.#cap)
    this.#rows.push(row)
    this.#stored += held
    if (held > this.#widest) this.#widest = held
  }

  /** The grid, once the table has ended; see the class comment. */
  rows(): Cell[][] {
    const width = this.#width()
    if (width === 0) return []
    const keep = this.#keep(width)
    let unreturned = this.#unheld
    for (let k = keep; unreturned === undefined && k < this.#rows.length; k++) {
      const found = (this.#rows[k] as Cell[]).find(cellHasText)
      if (found !== undefined) unreturned = normalizeText(found as string)
    }
    const rows = this.#rows.slice(0, keep)
    for (const row of rows) while (row.length < width) row.push(null)
    if (unreturned !== undefined && !rows.some((row) => row.some(cellHasText))) {
      const row: Cell[] = new Array<Cell>(width).fill(null)
      row[0] = unreturned
      rows.push(row)
    }
    return rows
  }

  #width(): number {
    return Math.min(Math.max(this.#columns ?? 0, this.#widest), this.#cap)
  }

  /** The rows kept: those addTable can output and the first it cannot. */
  #keep(width: number): number {
    if (width === 0) return 0
    return Math.min(this.#rows.length, Math.floor(this.#maxCells / width) + 1)
  }

  /** The span `n` of a cell, skip or covered run, clamped as the class comment says (spanAt). */
  #span(n: number): number {
    return spanAt(n, this.#columns, this.#cursor)
  }
}
