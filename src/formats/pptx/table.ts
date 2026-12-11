import { cellHasText } from '../../core/result'
import { normalizeText, TextBuffer } from '../../text/normalize'
import { NS } from '../../xml/namespaces'
import type { XmlAttrs, XmlHandler, XmlName } from '../../xml/parse'
import { isTrue } from '../../xml/xsd'
import { type DmlParagraph, TextBodyReader } from '../drawingml/text-body'

/** A grid cell: its text, or null where a merge covers it. */
type GridCell = string | null

/** The depths, inside `a:tbl`, of `a:tr` and `a:tblGrid`, of `a:tc` and `a:gridCol`, and of a cell's `a:txBody`. */
const ROW = 1
const CELL = 2
const BODY = 3

const INTEGER = /^[+-]?\d+$/

/**
 * The columns whose rowSpan coverage is tracked whatever maxCells is: more than any Office application writes
 * (PowerPoint allows 75), and few enough to cost nothing.
 */
const TRACKED_COLUMNS = 1024

/** A `gridSpan` or `rowSpan`: a decimal integer; 1 when absent, not an integer, or below 1. */
function spanOf(value: string | undefined): number {
  const s = value?.trim()
  if (s === undefined || !INTEGER.test(s)) return 1
  return Math.max(1, Number(s))
}

/** The normalized text of the first cell of `row` that has text (cellHasText); undefined when none has. */
function firstText(row: readonly GridCell[]): string | undefined {
  const cell = row.find(cellHasText)
  return typeof cell === 'string' ? normalizeText(cell) : undefined
}

/**
 * Reads one DrawingML table (spec §7.1). It receives the events inside an `a:tbl`, the element itself excluded: the
 * handler above it tracks the depth and forwards them. Once the table has ended, rows() gives its grid:
 *
 * - Width: the number of `a:gridCol` in the `a:tblGrid` elements before the first row (the schema puts the grid
 *   first); when there is none, the widest row. Cells past the width are dropped; short rows are padded with ''.
 * - Each `a:tc` of a row is one grid column; valid files write the cells a merge covers as `a:tc` too.
 * - A cell's text is its paragraphs joined with '\n'; a cell without text is ''.
 * - Merges are opened: the value stays in the top-left cell and the cells it covers are null. `gridSpan = n` covers
 *   the next n - 1 cells of its row; `rowSpan = n` covers, in each of the next n - 1 rows, the cells at the columns of
 *   the spanning cell (all of its gridSpan). A span that is not a decimal integer, or is below 1, is 1. A cell whose
 *   `hMerge` or `vMerge` is true is null where it stands. A covered cell starts no span.
 *
 * Memory is bounded by `maxCells` (the output limit), not by the table. ResultBuilder.addTable outputs at most the
 * first rows whose area (rows × width) is within maxCells, so a stored row keeps at most floor(maxCells) + 1 cells
 * (a wider row never fits) and no new row is stored once the stored cells exceed maxCells. The rest is still read,
 * for the width and to see whether it has text, but not kept. rows() returns the rows addTable can output and the
 * first one it cannot, so addTable cuts them where it would cut the whole table. When the whole table has text only
 * where rows() does not return it, rows() adds one more row holding that text: addTable never outputs it, but the
 * table is then cut (reported as truncated) rather than dropped as empty, as the whole table would be. The columns a
 * `rowSpan` covers are tracked up to the first max(floor(maxCells) + 1, TRACKED_COLUMNS) columns, whether their cells
 * are stored or not, so that maxCells does not change which cells have text; past them a covered cell's text counts.
 * A cell's text is held in a TextBuffer bounded by `maxChars` (limits.maxOutputChars): a cell whose line no output can
 * show is cut where that is known, which changes no output (its row is never output).
 *
 * A state machine over the element depth; the work per cell is constant.
 */
export class TableReader implements XmlHandler {
  readonly #maxCells: number
  /** limits.maxOutputChars, which bounds the text held for a cell or a paragraph. */
  readonly #maxChars: number
  /** The most cells a stored row keeps: the narrowest width whose first row already exceeds maxCells. */
  readonly #cap: number
  /** The number of columns whose rowSpan coverage is tracked: at least #cap. */
  readonly #trackedColumns: number
  /** The number of open elements inside the table. */
  #depth = 0
  /** The depth of the outermost open element whose subtree is skipped; 0 when there is none. */
  #skipDepth = 0
  /** Whether the open element at depth ROW is an `a:tblGrid` or an `a:tr`. */
  #inGrid = false
  #inRow = false
  /** The number of `a:gridCol` read: the width when non-zero. */
  #gridCols = 0
  /** The number of `a:tr` started. */
  #rowCount = 0
  /** The most `a:tc` in one row. */
  #widest = 0
  /** The stored rows, unpadded, and the cells they count for (a row's width; at least 1, so empty rows count). */
  readonly #rows: GridCell[][] = []
  #stored = 0
  /** Per tracked column: the index of the last row a `rowSpan` covers; undefined when none ever did. */
  readonly #coveredUntil: number[] = []
  /** The normalized text of the first paragraph with text in a cell that is not stored; undefined until found. */
  #unstoredText: string | undefined = undefined
  /** The open row's stored cells; undefined when it is not stored. */
  #row: GridCell[] | undefined = undefined
  /** The number of `a:tc` the open row has had. */
  #col = 0
  /** The cells of the open row that its last spanning cell still covers, and that cell's rowSpan. */
  #spanLeft = 0
  #spanRows = 1
  /** The open cell whose text is read: stored, or only checked for text; undefined when none is. */
  #cell: 'store' | 'check' | undefined = undefined
  /** The stored cell's paragraphs so far, joined with '\n', and whether it has had one. */
  readonly #cellText: TextBuffer
  #cellParagraphs = false
  /** The text body being read. */
  #body: TextBodyReader | undefined = undefined

  constructor(maxCells: number, maxChars: number) {
    this.#maxCells = maxCells
    this.#maxChars = maxChars
    this.#cellText = new TextBuffer(maxChars, 'cell')
    this.#cap = Math.floor(maxCells) + 1
    this.#trackedColumns = Math.max(this.#cap, TRACKED_COLUMNS)
  }

  start(name: XmlName, attrs: XmlAttrs): void {
    const depth = ++this.#depth
    if (this.#skipDepth !== 0) return
    if (this.#body !== undefined) {
      this.#body.start(name, attrs)
      return
    }
    // Every element not read here is skipped, so the parent of each element seen is known from its depth.
    const a = name.ns === NS.a
    if (depth === ROW && a) {
      if (name.local === 'tr') {
        this.#startRow()
        return
      }
      if (name.local === 'tblGrid' && this.#rowCount === 0) {
        this.#inGrid = true
        return
      }
    } else if (depth === CELL && a) {
      if (this.#inRow && name.local === 'tc') {
        if (this.#startCell(attrs)) return
      } else if (this.#inGrid && name.local === 'gridCol') {
        this.#gridCols++
      }
    } else if (depth === BODY && a && name.local === 'txBody') {
      // Inside a cell whose text is read: the others are skipped.
      this.#body = new TextBodyReader((p) => this.#paragraph(p), this.#maxChars, 'cell')
      return
    }
    this.#skipDepth = depth
  }

  end(name: XmlName): void {
    const depth = this.#depth--
    if (this.#skipDepth !== 0) {
      if (depth === this.#skipDepth) this.#skipDepth = 0
      return
    }
    if (this.#body !== undefined) {
      if (depth === BODY) this.#body = undefined
      else this.#body.end(name)
      return
    }
    if (depth === CELL) this.#endCell()
    else if (depth === ROW) {
      if (this.#inRow) this.#endRow()
      this.#inGrid = false
    }
  }

  text(text: string): void {
    if (this.#skipDepth === 0) this.#body?.text(text)
  }

  /**
   * The grid, once the table has ended: the rows addTable can output and the first one it cannot, each `width`
   * cells, and the row of unreturned text described above when needed. Empty when no row has a cell.
   */
  rows(): (string | null)[][] {
    const width = Math.min(this.#gridCols > 0 ? this.#gridCols : this.#widest, this.#cap)
    if (width === 0) return []
    // Row floor(maxCells / width) is the first k with (k + 1) × width > maxCells: addTable outputs no row from there
    // on. It is kept too, so that addTable cuts there.
    const keep = Math.min(this.#rows.length, Math.floor(this.#maxCells / width) + 1)
    let unreturned = this.#unstoredText
    for (let k = keep; unreturned === undefined && k < this.#rows.length; k++)
      unreturned = firstText(this.#rows[k] as GridCell[])
    const rows = this.#rows.slice(0, keep)
    for (const row of rows) while (row.length < width) row.push('')
    if (unreturned !== undefined && rows.every((row) => firstText(row) === undefined)) {
      const row: GridCell[] = new Array<GridCell>(width).fill('')
      row[0] = unreturned
      rows.push(row)
    }
    return rows
  }

  #startRow(): void {
    this.#inRow = true
    this.#rowCount++
    this.#col = 0
    this.#spanLeft = 0
    this.#spanRows = 1
    this.#row = this.#stored > this.#maxCells ? undefined : []
  }

  #endRow(): void {
    this.#inRow = false
    if (this.#col > this.#widest) this.#widest = this.#col
    const row = this.#row
    if (row === undefined) return
    this.#row = undefined
    this.#rows.push(row)
    this.#stored += Math.max(1, this.#gridCols > 0 ? Math.min(this.#gridCols, this.#cap) : row.length)
  }

  /** An `a:tc` starts; returns whether its content is read (else it is skipped). */
  #startCell(attrs: XmlAttrs): boolean {
    const column = this.#col++
    // Past the grid: not part of the table.
    if (this.#gridCols > 0 && column >= this.#gridCols) return false
    const rowIndex = this.#rowCount - 1
    const tracked = column < this.#trackedColumns
    let covered = isTrue(attrs.get('hMerge')) || isTrue(attrs.get('vMerge'))
    if (tracked && (this.#coveredUntil[column] ?? -1) >= rowIndex) covered = true
    if (this.#spanLeft > 0) {
      this.#spanLeft--
      covered = true
      if (tracked && this.#spanRows > 1) this.#cover(column, rowIndex + this.#spanRows - 1)
    }
    if (!covered) {
      this.#spanLeft = spanOf(attrs.get('gridSpan')) - 1
      this.#spanRows = spanOf(attrs.get('rowSpan'))
      if (tracked && this.#spanRows > 1) this.#cover(column, rowIndex + this.#spanRows - 1)
    }

    // The stored row that keeps this cell; undefined when the cell is not stored.
    const keeper = column < this.#cap ? this.#row : undefined
    if (covered) {
      keeper?.push(null)
      return false
    }
    if (keeper !== undefined) this.#cell = 'store'
    else if (this.#unstoredText === undefined) this.#cell = 'check'
    else return false
    return true
  }

  #cover(column: number, lastRow: number): void {
    const until = this.#coveredUntil[column]
    if (until === undefined || until < lastRow) this.#coveredUntil[column] = lastRow
  }

  #paragraph(p: DmlParagraph): void {
    if (this.#cell === 'store') {
      if (this.#cellParagraphs) this.#cellText.append('\n')
      this.#cellParagraphs = true
      this.#cellText.append(p.text)
    } else if (this.#unstoredText === undefined) {
      const text = normalizeText(p.text)
      if (text !== '') this.#unstoredText = text
    }
  }

  #endCell(): void {
    if (this.#cell === 'store') this.#row?.push(this.#cellText.take())
    this.#cell = undefined
    this.#cellParagraphs = false
  }
}
