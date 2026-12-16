import { DocError } from '../api/errors'
import type {
  Block,
  Cell,
  Conversion,
  ExtractSuccess,
  HeadingBlock,
  HiddenKind,
  HiddenSummary,
  InputFormat,
  Limits,
  ListItemBlock,
  Metadata,
  OfficeFormat,
  ParagraphBlock,
  ResolvedOptions,
  SkippedKind,
  Source,
  TableBlock,
  TableTextFormat,
  Warning,
  WarningKind,
} from '../api/types'
import { EXTRACTOR_VERSION } from '../api/version'
import { partKey } from '../opc/part-name'
import { CELL_SEPARATORS, extraChars, hasText, normalizeCellText, normalizeText, tableLine } from '../text/normalize'
import { clip } from '../xml/tokenizer'
import { detach, hash, tidy } from './strings'

// The output of one extraction (spec §7, §8.1, §9). Readers add every block as soon as they produce it, so the
// output budget stops reading at once and memory stays bounded by the output limits. The one sanctioned exception is
// placeholder/fill (SmartArt ordering), whose pending text is bounded by the byte limits of the parts read.

/** A block made of text: everything except a table. */
export type TextBlock = HeadingBlock | ParagraphBlock | ListItemBlock

/** A table as a reader produces it; the builder normalizes its cells (see rawStrings) and derives its text. */
export interface TableInput {
  /**
   * Cells as read; string cells are normalized (line breaks kept, those before the first character too:
   * normalizeCellText) unless rawStrings, null stays null.
   */
  rows: Cell[][]
  /** The text of each cell for the block text; derived from `rows` when absent (null → ''). */
  display?: string[][]
  /** The line of each row (rowLine), when the reader has built them; `display` is then not read. */
  lines?: string[]
  path: string[]
  source: Source
  rowNumbers?: number[]
  /**
   * The sheet column of each column (xlsx). A table that has them is kept at the columns its kept rows use (spec
   * §7.1): see addTable.
   */
  columnNumbers?: number[]
  hiddenRows?: number[]
  hiddenColumns?: number[]
  /**
   * When true, string cells go into the block's `rows` as given, not normalized (XLSX-15: inline text is kept
   * untrimmed). The block text is still normalized, from `display` or the cells, and whether a cell holds text is still
   * cellHasText; all that a value holds beyond its line counts towards maxOutputChars (extraChars; see addTable). The
   * caller gives fresh arrays it never changes afterwards and owns the memory of the strings (detach).
   * PPTX and DOCX never set it.
   */
  rawStrings?: boolean
}

/**
 * - added: the block (or at least one of the blocks) is in the output, and the output has not stopped.
 * - empty: its normalized text is empty (a table: every cell empty or null); nothing was added or charged.
 * - stopped: the output is cut (truncate mode), by this call or before it; the reader throws StopReading. The call
 *   may still have placed something before the cut: a table cut at a row (addTable), or some or all of the blocks of
 *   a fill, which may also have evicted the entries added after its slot to make room (see ResultBuilder.fill).
 */
export type AddResult = 'added' | 'empty' | 'stopped'

/** An opaque position in the output, from ResultBuilder.mark(). */
export interface BuilderMark {
  readonly __mark: never
}

/** An opaque ordered place in the output, from BlockSink.placeholder(). */
export interface BuilderSlot {
  readonly __slot: never
}

/**
 * Thrown by a reader when an add returns 'stopped'; parseXml passes it through unwrapped. An internal signal that the
 * output is complete, never a document error.
 */
export class StopReading extends Error {
  override readonly name: 'StopReading' = 'StopReading'

  constructor() {
    super('The output limit was reached; reading stops')
  }
}

/** Where the slide, notes and SmartArt readers write their blocks. */
export interface BlockSink {
  /** Whether hidden content is added (include.hidden; always true for a probe). */
  readonly includeHidden: boolean
  add(block: TextBlock): AddResult
  addTable(t: TableInput): AddResult
  /** Reserves an ordered place at the current end of the output, filled later (SmartArt). Not charged. */
  placeholder(): BuilderSlot
  /** Places `blocks` in `slot`, in order and by the rules of `add`. Each slot is filled once. */
  fill(slot: BuilderSlot, blocks: readonly TextBlock[]): AddResult
  /**
   * One UNSUPPORTED_CONTENT warning per (part, kind); `count` (default 1) is summed. Those of kind 'image' are given
   * only when the result has no block.
   */
  warnUnsupported(part: string, kind: WarningKind, count?: number): void
  countHidden(kind: HiddenKind, n?: number): void
}

/** The limits that cut the output (spec §9): the output stops at them, or fails in error mode. */
export type OutputLimit = 'maxOutputChars' | 'maxBlocks' | 'maxCells' | 'maxRows'

const UNIT: Readonly<Record<OutputLimit, string>> = {
  maxOutputChars: 'characters',
  maxBlocks: 'blocks',
  maxCells: 'table cells',
  maxRows: 'table rows',
}

const UNSUPPORTED: Readonly<Record<WarningKind, string>> = {
  chart: 'Charts are not extracted',
  ole: 'Embedded OLE objects are not extracted',
  altchunk: 'Embedded content in an unsupported format (altChunk) is not extracted',
  richvalue: 'Rich-value cells are not extracted',
  image: 'Images are not extracted',
}

const SKIPPED: Readonly<Record<SkippedKind, string>> = {
  field:
    'Text of fields is left out: the text after a field that never ends, or the display text of a MACROBUTTON field past the first 255 characters of its instruction',
  'cell-order': 'Cells that are out of row or column order are left out',
  'shared-string': 'Cells that name a shared string the workbook does not have are left empty',
}

/** Length of the '\n\n' that joins two blocks in `text`. */
const SEPARATOR = 2

/** Longest `path` element; a longer one keeps its first 199 characters and gets '…'. */
const MAX_PATH_ELEMENT = 200

/** The most characters of a part name a PART_SKIPPED warning shows (see skipPart). */
const MAX_PART = 1024

/** The most PART_SKIPPED warnings that name a part (see skipPart). */
// The warning past this bound writes the number as "1,000" (keep the two in step).
const MAX_SKIPPED = 1000

/** A placeholder: an ordered place in the output, filled once. */
class Slot {
  /** The builder that reserved it. */
  readonly owner: ResultBuilder
  /** The position of this slot in the builder's entries; a rolled-back or cut slot no longer sits there. */
  readonly index: number
  /** Undefined until filled. */
  blocks: Block[] | undefined = undefined
  /** Past the cut of the truncated output (evicted by a fill, or reserved after the stop): it is filled as 'stopped'. */
  cut = false

  constructor(owner: ResultBuilder, index: number) {
    this.owner = owner
    this.index = index
  }
}

type HiddenCounts = Record<HiddenKind, number>

interface MarkState {
  /** The builder that took the mark. */
  readonly owner: ResultBuilder
  /** The mark's number: marks are numbered 1, 2, … in the order they are taken. */
  readonly id: number
  readonly entries: number
  /** Filled placeholders among those entries. */
  readonly filled: number
  readonly blocks: number
  readonly chars: number
  readonly extra: number
  readonly cells: number
  readonly rows: number
  readonly hidden: Readonly<HiddenCounts>
}

/**
 * What a table entry was charged besides its text and block: its area, its rows and the characters its rows hold beyond
 * its text (see fill's eviction).
 */
interface TableShare {
  readonly cells: number
  readonly rows: number
  readonly extra: number
}

/** Mark ids `from + 1` to `to`, voided by a rollback to mark `from` while `to` was the last id taken. */
interface VoidedMarks {
  readonly from: number
  readonly to: number
}

/** Builds the successful result of one extraction and enforces the output budget (spec §9). */
export class ResultBuilder implements BlockSink {
  readonly includeHidden: boolean
  /** How a table row becomes a line of the text (opts.tableText): see rowLine. */
  readonly tableText: TableTextFormat
  /** The extraction's abort signal (opts.signal). */
  readonly signal: AbortSignal | undefined
  readonly #format: OfficeFormat
  readonly #limits: Limits
  readonly #failOnLimit: boolean
  /** Blocks and placeholders in output order. */
  readonly #entries: (Block | Slot)[] = []
  /** Filled placeholders among the entries. */
  #filled = 0
  /** Marks taken so far, which is the id of the last one. */
  #marks = 0
  /** The marks that rollbacks voided (stale marks): disjoint ranges sorted by `from`. */
  readonly #voided: VoidedMarks[] = []
  #blocks = 0
  /** The characters of the text: the blocks' texts and the separators between them. */
  #chars = 0
  /**
   * The characters the tables in the output hold in `rows` beyond their text (extraChars), all tables together:
   * maxOutputChars counts them with #chars (decision 13; for the raw values of XLSX and XLSB, Plan 16 decision 17), so
   * that a cell's value in `rows` is bounded by it too.
   */
  #extra = 0
  #cells = 0
  /** The table rows in the output, all tables together (maxRows). */
  #rows = 0
  readonly #hidden: HiddenCounts = { slides: 0, sheets: 0, rows: 0, columns: 0, shapes: 0, paragraphs: 0 }
  #units = 0
  #stopped = false
  /** The one OUTPUT_TRUNCATED warning, once the output is cut. */
  #truncated: Warning | undefined = undefined
  /** The cells, rows and extra characters each table entry was charged (TableShare; see fill's eviction). */
  readonly #shares = new WeakMap<Block, TableShare>()
  /** Whether a warning that makes the result partial exists. */
  #lost = false
  readonly #warnings: Warning[] = []
  /** The keys of the parts skipped (see skipPart): a name up to MAX_PART characters, past it its length and hash. */
  readonly #skipped = new Set<string>()
  readonly #skippedLong = new Set<string>()
  /** More than MAX_SKIPPED parts were skipped: the warning that says so has been given. */
  #skippedMore = false
  /** The result was handed over (handOver): its blocks and warnings are the builder's own, so nothing may change. */
  #handedOver = false
  /** The UNSUPPORTED_CONTENT warning of each (kind, part), by the kind and the partKey; those of kind 'image' too. */
  readonly #unsupported = new Map<string, Warning>()
  /**
   * The UNSUPPORTED_CONTENT warnings of kind 'image', held apart: the result gives them, after the other warnings, only
   * when it has no block (a scanned document); beside text a picture is not reported.
   */
  readonly #images: Warning[] = []
  /**
   * The part and the warning warnUnsupported gave last for each kind: a reader reports a part's content one element at
   * a time (every picture), so the part's key is made once per part, not once per element.
   */
  readonly #lastUnsupported = new Map<WarningKind, { readonly part: string; readonly warning: Warning }>()
  /** The FORMULA_RESULT_MISSING warning of each part, by partKey. */
  readonly #formulaMissing = new Map<string, Warning>()
  /** The CONTENT_SKIPPED warning of each (kind, part), by the kind and the partKey. */
  readonly #contentSkipped = new Map<string, Warning>()
  /** The parts that have an UNSUPPORTED_ENCODING warning, by partKey. */
  readonly #encoded = new Set<string>()

  constructor(format: OfficeFormat, opts: ResolvedOptions) {
    this.#format = format
    this.#limits = opts.limits
    this.#failOnLimit = opts.onOutputLimit === 'error'
    this.includeHidden = opts.include.hidden
    this.tableText = opts.tableText
    this.signal = opts.signal
  }

  /**
   * True once the output budget is full: every later add returns 'stopped' (a fill of a place before the cut may still
   * place blocks, see fill). It stays true.
   */
  get stopped(): boolean {
    return this.#stopped
  }

  /**
   * The output limits (opts.limits), for readers that hold text before they add it (WordprocBuilder's joins) or bound
   * what they hold by them (SheetBuilder's held area).
   */
  get limits(): Readonly<Limits> {
    return this.#limits
  }

  add(block: TextBlock): AddResult {
    this.#open()
    if (this.#stopped) return 'stopped'
    const made = this.#admit(block)
    if (typeof made === 'string') return made
    this.#entries.push(made)
    return 'added'
  }

  /**
   * Adds a table. When it does not fit, truncate mode adds its longest row prefix that fits (none when that prefix
   * has no text) and stops; error mode throws LIMIT_EXCEEDED and adds nothing.
   *
   * A table with columnNumbers (xlsx) is kept, and charged, at the columns its kept rows use (spec §7.1: the columns
   * are cut to the first and last filled one): the columns from the first to the last that hold a filled cell
   * (cellHasText) or display text in those rows. A prefix of k rows fits when k × that width fits the cells left, its
   * text at that width, with the characters its rows hold beyond it (extraChars), fits the characters left and k fits
   * the rows left (maxRows counts the rows of all tables), so a row past the cut never widens the rows kept. The
   * characters left are what maxOutputChars leaves after the text and those characters already in the output. The cut
   * names the limit crossed: characters, then cells, then rows. The block keeps those columns of rows and
   * columnNumbers, and its source names them (see cutSource). A table the reader already cut to its filled columns and
   * that fits whole is added as it is. Tables without columnNumbers keep their full width.
   */
  addTable(t: TableInput): AddResult {
    this.#open()
    if (this.#stopped) return 'stopped'
    if (!t.rows.some(rowHasText)) return 'empty'
    const rows = t.rawStrings === true ? t.rows : t.rows.map((row) => row.map(normalizeCell))
    const width = rows.reduce((w, row) => Math.max(w, row.length), 0)
    // Given lines were built from the display texts, so these are read only when the lines are not given.
    const shown = t.lines === undefined ? t.display : undefined
    const lines = t.lines ?? rows.map((row, i) => rowLine(row, shown?.[i], this.tableText))
    /** The length of the separator between two cells of a line. */
    const separator = CELL_SEPARATORS[this.tableText].length

    // The longest row prefix that fits. The text of a prefix runs from its first to its last non-empty line.
    let fit = 0
    /** The characters the first `fit` rows hold beyond their lines (extraChars). */
    let extra = 0
    let limit: OutputLimit | undefined
    // The columns kept, left…right (indexes): all of them, or for a column-numbered table the columns the first `fit`
    // rows use (none while they use none).
    const narrows = t.columnNumbers !== undefined
    let left = narrows ? width : 0
    let right = narrows ? -1 : width - 1
    if (this.#blocks + 1 > this.#limits.maxBlocks) limit = 'maxBlocks'
    else {
      const room = this.#limits.maxOutputChars - this.#chars - this.#extra - this.#separator()
      let first = -1
      let last = -1
      let lineChars = 0
      let textLines = 0
      for (let k = 0; k < lines.length; k++) {
        const length = (lines[k] as string).length
        if (length > 0) {
          if (first < 0) first = k
          last = k
          lineChars += length
          textLines++
        }
        let l = left
        let r = right
        if (narrows) {
          // Each row is scanned only outside the columns already kept, so the scans are linear in the cells.
          const row = rows[k] as Cell[]
          const display = shown?.[k]
          const n = Math.max(row.length, display === undefined ? 0 : display.length)
          for (let j = 0; j < l && j < n; j++)
            if (usesColumn(row, display, j)) {
              l = j
              break
            }
          for (let j = n - 1; j > r; j--)
            if (usesColumn(row, display, j)) {
              r = j
              break
            }
        }
        // The `l` leftmost columns hold no text in these rows: dropping them takes their separator from each line with
        // text (see narrowLines).
        const textLength = first < 0 ? 0 : lineChars - separator * l * textLines + (last - first)
        // The whole row: the columns a narrowed table leaves out hold no cell (SheetBuilder holds filled cells only).
        const kept = extra + rowExtra(rows[k] as Cell[])
        const columns = r < l ? 0 : r - l + 1
        // The maxCells cut (the else-if below; `columns` is the width of a table without columnNumbers):
        // TableReader.rows() (pptx) and TableGrid.rows() (docx, src/formats/wordproc/grid.ts) rely on it. When the rows
        // one returns that this cut can let out hold no text but the table has text past them, rows() appends one
        // internal row carrying that text, so that the table is cut (reported as truncated) instead of dropped as
        // empty. That row must always fall at or after the first row this cut refuses (row floor(maxCells / width) when
        // no cells are charged yet, an earlier one otherwise), so it is never output. Any change to this cut (the width
        // it uses, the area charged per row) must keep that so; the tests 'never outputs the internal row of text past
        // maxCells' (pptx) and 'adds one internal row for text found only past the returned rows' (grid.test.ts) pin
        // it. The maxRows cut after it only ever cuts at the same row or an earlier one, so it keeps that so too.
        if (textLength + kept > room) limit = 'maxOutputChars'
        else if (this.#cells + (k + 1) * columns > this.#limits.maxCells) limit = 'maxCells'
        else if (this.#rows + (k + 1) > this.#limits.maxRows) limit = 'maxRows'
        if (limit !== undefined) break
        fit = k + 1
        extra = kept
        left = l
        right = r
      }
    }
    const columns = right < left ? 0 : right - left + 1
    const narrowed = narrows && (left > 0 || right < width - 1) ? { left, right, drop: separator * left } : undefined
    if (limit === undefined) {
      this.#push(tableBlock(t, rows, lines, rows.length, narrowed), columns * rows.length, rows.length, extra)
      return 'added'
    }
    if (this.#failOnLimit) this.#fail(limit)
    if (rows.slice(0, fit).some(rowHasText))
      this.#push(tableBlock(t, rows, lines, fit, narrowed), columns * fit, fit, extra)
    return this.#truncate(limit)
  }

  /** Reserves a place at the current end of the output. Once the output has stopped, the place is past the cut. */
  placeholder(): BuilderSlot {
    this.#open()
    const slot = new Slot(this, this.#entries.length)
    if (this.#stopped) slot.cut = true
    else this.#entries.push(slot)
    return slot as unknown as BuilderSlot
  }

  /**
   * Places `blocks` in `slot`, in order and by the rules of `add`, so that the truncated output is the longest prefix,
   * in output order, that fits the limits (spec §9). Every slot still in the output precedes the cut: the entries
   * after it were added (and charged) before its blocks, even when they stopped the output. So when a block does not
   * fit, the entries after the slot are evicted, last first (blocks and tables, the placed blocks of filled slots one
   * by one, emptied and unfilled slots), each refunding exactly its share of the counters (its characters and the
   * separator it adds, its block, its cells, its rows and the characters its rows hold beyond its text), until it
   * fits; the output is then cut there. Only when it does not fit with nothing after the slot is the fill itself
   * truncated, and every entry after the slot is gone by then. Either way there is one OUTPUT_TRUNCATED warning, which
   * names the limit of the final (earliest) cut. In error mode a block that does not fit throws LIMIT_EXCEEDED and
   * nothing is evicted.
   *
   * Returns 'stopped' when the output is stopped once the fill is done, even when all of `blocks` were placed (the cut
   * is after them); a slot past the cut (evicted, or reserved after the stop) is filled as 'stopped' with nothing.
   *
   * Marks: a slot reserved before a mark is never filled before that mark's rollback (see rollback), so every mark
   * that is still to be rolled back precedes the slot and eviction never removes an entry it holds. hasBlocksSince,
   * setPathSince and rollback see the output as it is after the eviction.
   *
   * Misuse throws a plain Error: the slot was rolled back, belongs to another sink, or was filled before.
   */
  fill(slot: BuilderSlot, blocks: readonly TextBlock[]): AddResult {
    this.#open()
    const s = slot as unknown as Slot
    if (s.owner !== this || (!s.cut && this.#entries[s.index] !== s))
      throw new Error('This placeholder is not in the output: it was rolled back or belongs to another sink')
    if (s.blocks !== undefined) throw new Error('A placeholder can be filled only once')
    const placed: Block[] = []
    s.blocks = placed
    if (s.cut) return 'stopped'
    this.#filled++
    for (const block of blocks) {
      const text = normalizeText(block.text)
      if (text === '') continue
      for (let limit = this.#overflow(text.length); limit !== undefined; limit = this.#overflow(text.length)) {
        if (this.#failOnLimit) this.#fail(limit)
        // Nothing after the slot is left to give way: the cut is inside it.
        if (this.#entries.length === s.index + 1) return this.#truncate(limit)
        this.#evictLast()
        this.#truncate(limit)
      }
      this.#charge(text.length, 0, 0)
      placed.push(textBlock(block, text))
    }
    return this.#stopped ? 'stopped' : placed.length > 0 ? 'added' : 'empty'
  }

  /** Whether `slot` is past the cut of the truncated output (see fill): its fill would place nothing. */
  isCut(slot: BuilderSlot): boolean {
    return (slot as unknown as Slot).cut === true
  }

  warnUnsupported(part: string, kind: WarningKind, count = 1): void {
    this.#open()
    const last = this.#lastUnsupported.get(kind)
    if (last !== undefined && last.part === part) {
      last.warning.count = (last.warning.count ?? 0) + count
      return
    }
    // The kind comes first: it never holds '\n', so the key is unambiguous whatever the part name holds.
    const key = `${kind}\n${partKey(part)}`
    let warning = this.#unsupported.get(key)
    if (warning !== undefined) warning.count = (warning.count ?? 0) + count
    else {
      warning = { code: 'UNSUPPORTED_CONTENT', message: UNSUPPORTED[kind], part: clip(part, MAX_PART), kind, count }
      this.#unsupported.set(key, warning)
      if (kind === 'image') this.#images.push(warning)
      else this.#warnings.push(warning)
    }
    this.#lastUnsupported.set(kind, { part, warning })
  }

  /**
   * One CONTENT_SKIPPED warning per (part, kind): content the reader met and left out (see SkippedKind); `count`
   * (default 1) is summed. Without a part the warning has none. The result becomes partial.
   */
  warnSkipped(part: string | undefined, kind: SkippedKind, count = 1): void {
    this.#open()
    this.#lost = true
    // The kind comes first: it never holds '\n', so the key is unambiguous whatever the part name holds.
    const key = `${kind}\n${partKey(part ?? '')}`
    const known = this.#contentSkipped.get(key)
    if (known !== undefined) {
      known.count = (known.count ?? 0) + count
      return
    }
    const warning: Warning = { code: 'CONTENT_SKIPPED', message: SKIPPED[kind] }
    if (part !== undefined) warning.part = clip(part, MAX_PART)
    warning.kind = kind
    warning.count = count
    this.#contentSkipped.set(key, warning)
    this.#warnings.push(warning)
  }

  /**
   * One UNSUPPORTED_ENCODING warning per part, the first: the part declares an `encoding` this runtime cannot decode,
   * or (`encoding` undefined) holds bytes that are not valid in its encoding. `count` is the number of U+FFFD the
   * decoder wrote in it (0 included). The result becomes partial.
   */
  warnEncoding(part: string, encoding: string | undefined, count: number): void {
    this.#open()
    this.#lost = true
    const key = partKey(part)
    if (this.#encoded.has(key)) return
    this.#encoded.add(key)
    this.#warnings.push({
      code: 'UNSUPPORTED_ENCODING',
      message:
        encoding === undefined
          ? 'The part holds bytes that are not valid in its encoding; each was replaced with U+FFFD'
          : `The part declares the encoding "${clip(encoding)}", which this runtime cannot decode; it was read as UTF-8`,
      part: clip(part, MAX_PART),
      count,
    })
  }

  /**
   * One FORMULA_RESULT_MISSING warning per part (XLSX-16: formulas without a cached result); `count` (default 1) is
   * summed. It never makes the result partial (spec §7.1).
   */
  warnFormulaResultMissing(part: string, count = 1): void {
    this.#open()
    const key = partKey(part)
    const known = this.#formulaMissing.get(key)
    if (known !== undefined) {
      known.count = (known.count ?? 0) + count
      return
    }
    const warning: Warning = {
      code: 'FORMULA_RESULT_MISSING',
      message: 'Formulas without a cached result are left empty; formulas are not evaluated',
      part: clip(part, MAX_PART),
      count,
    }
    this.#formulaMissing.set(key, warning)
    this.#warnings.push(warning)
  }

  /**
   * A CONVERSION_SKIPPED warning: the converter was called and gave no file that could be read; `reason` says why. It
   * never makes the result partial.
   */
  warnConversionSkipped(reason: string): void {
    this.#open()
    this.#warnings.push({ code: 'CONVERSION_SKIPPED', message: reason })
  }

  /**
   * A PART_SKIPPED warning that native reading failed (as corrupt, with `reason`, in `part` when known) and that the
   * file was read through the converter; the result becomes partial.
   */
  nativeReadFailed(part: string | undefined, reason: string): void {
    this.#open()
    this.#lost = true
    const warning: Warning = {
      code: 'PART_SKIPPED',
      message: `The file could not be read natively (${tidy(reason, 200)}); it was read through options.convert instead, so content may be missing`,
    }
    if (part !== undefined) warning.part = clip(part, MAX_PART)
    this.#warnings.push(warning)
  }

  countHidden(kind: HiddenKind, n = 1): void {
    this.#open()
    this.#hidden[kind] += n
  }

  /** Captures the entries (placeholders included), the output counters and the hidden counts. */
  mark(): BuilderMark {
    this.#open()
    const state: MarkState = {
      owner: this,
      id: ++this.#marks,
      entries: this.#entries.length,
      filled: this.#filled,
      blocks: this.#blocks,
      chars: this.#chars,
      extra: this.#extra,
      cells: this.#cells,
      rows: this.#rows,
      hidden: { ...this.#hidden },
    }
    return state as unknown as BuilderMark
  }

  /**
   * Returns to `m`: the blocks and placeholders added since are removed and the counters restored; warnings stay
   * (and so does a stop). `m` stays valid; the marks taken after it become stale.
   *
   * Misuse throws a plain Error (an internal error, never a document error):
   * - `m` is stale (marks roll back in LIFO order: a rollback to an earlier mark voided it) or from another builder;
   * - a placeholder reserved before `m` was filled after it. That is forbidden between a mark and its rollback, as the
   *   rollback cannot remove those blocks. A mark has no end, so the breach is known only here: filling such a
   *   placeholder is allowed while `m` is never rolled back.
   */
  rollback(m: BuilderMark): void {
    this.#open()
    const state = m as unknown as MarkState
    if (state.owner !== this) throw new Error('This mark belongs to another builder')
    const voided = this.#voided
    let kept = voided.length
    while (kept > 0 && (voided[kept - 1] as VoidedMarks).from >= state.id) kept--
    const below = voided[kept - 1]
    if ((below !== undefined && state.id <= below.to) || state.entries > this.#entries.length)
      throw new Error('This mark is stale: a rollback to an earlier mark voided it (marks roll back in LIFO order)')
    let removedFills = 0
    for (let i = state.entries; i < this.#entries.length; i++) {
      const entry = this.#entries[i]
      if (entry instanceof Slot && entry.blocks !== undefined) removedFills++
    }
    if (this.#filled - removedFills !== state.filled)
      throw new Error('A placeholder reserved before this mark was filled after it; rollback cannot undo that')
    // The ranges from this mark on are covered by the new one.
    voided.length = kept
    if (this.#marks > state.id) voided.push({ from: state.id, to: this.#marks })
    this.#entries.length = state.entries
    this.#filled = state.filled
    this.#blocks = state.blocks
    this.#chars = state.chars
    this.#extra = state.extra
    this.#cells = state.cells
    this.#rows = state.rows
    Object.assign(this.#hidden, state.hidden)
  }

  /** Whether a block was added since `m`, placed by fill() included; empty or unfilled placeholders do not count. */
  hasBlocksSince(m: BuilderMark): boolean {
    this.#open()
    const entries = this.#entries
    for (let i = (m as unknown as MarkState).entries; i < entries.length; i++) {
      const entry = entries[i]
      if (!(entry instanceof Slot) || (entry.blocks !== undefined && entry.blocks.length > 0)) return true
    }
    return false
  }

  /** Sets the `path` of every non-heading block added since `m` (placed by fill() included) to `path`, capped. */
  setPathSince(m: BuilderMark, path: readonly string[]): void {
    this.#open()
    const capped = capPath(path)
    eachBlock(this.#entries, (m as unknown as MarkState).entries, (block) => {
      if (block.kind !== 'heading') block.path = capped.slice()
    })
  }

  /**
   * Adds a PART_SKIPPED warning for `part`, once per part; the result becomes partial. A part named by a relationship
   * is named as long as the document makes it, and a document can name many, so what is kept of them is bounded (spec
   * §9: a small file cannot produce a huge result): a warning shows the first MAX_PART characters of the name, names
   * that differ anywhere stay different parts, and the first MAX_SKIPPED parts are named; one more warning, with no
   * part, says that more were skipped. The message has no control characters and at most 1,024 characters (see tidy).
   */
  skipPart(part: string, reason: string): void {
    this.#open()
    this.#lost = true
    if (this.#skippedMore) return
    const name = partKey(part)
    // Past the bound, a name is told apart by its length and a 64-bit hash of the whole of it: a short key of its own.
    const long = name.length > MAX_PART
    const key = long ? `${name.length}:${hash(name)}` : name
    const keys = long ? this.#skippedLong : this.#skipped
    if (keys.has(key)) return
    if (this.#skipped.size + this.#skippedLong.size === MAX_SKIPPED) {
      this.#skippedMore = true
      this.#warnings.push({
        code: 'PART_SKIPPED',
        message: `More parts could not be read and were skipped; only the first 1,000 are named`,
      })
      return
    }
    keys.add(key)
    this.#warnings.push({
      code: 'PART_SKIPPED',
      message: tidy(`The part could not be read and was skipped: ${reason}`),
      part: clip(part, MAX_PART),
    })
  }

  /**
   * Stops the output at `limit` like a cut there: LIMIT_EXCEEDED in error mode, else OUTPUT_TRUNCATED. No-op once
   * stopped. For a reader that knows content was lost to a limit before it reached the output (an embedded document
   * whose recording was cut, see src/xml/recorder.ts), so that it is not lost silently.
   */
  stop(limit: OutputLimit): 'stopped' {
    this.#open()
    if (this.#stopped) return 'stopped'
    if (this.#failOnLimit) this.#fail(limit)
    return this.#truncate(limit)
  }

  /** Counts one unit in the output: a slide (pptx) or a sheet (xlsx). */
  countUnit(): void {
    this.#open()
    this.#units++
  }

  /**
   * The successful result: blocks in output order (placeholders resolved), their text, stats and warnings. The result
   * shares no mutable object with the builder, so later calls do not change it. Throws a plain Error (internal) when
   * the output counters are out of step with the blocks, which would void the output limits.
   */
  finish(metadata: Metadata, conversion?: Conversion, inputFormat?: InputFormat): ExtractSuccess {
    this.#open()
    const blocks: Block[] = []
    // Copies: setPathSince sets the path of a stored block. Their arrays are never changed in place.
    eachBlock(this.#entries, 0, (block) => blocks.push({ ...block }))
    // Copies: warnUnsupported sums into its warning in place.
    const warnings = this.#warnings.map((warning) => ({ ...warning }))
    if (blocks.length === 0) for (const warning of this.#images) warnings.push({ ...warning })
    return this.#result(blocks, warnings, metadata, conversion, inputFormat)
  }

  /**
   * The result of finish, built without copying: its blocks and warnings are the objects the builder stored (the
   * entries array itself when it holds no placeholder), so the output is never held twice. The builder then ends:
   * every later call but `stopped`, `limits` and `isCut` throws a plain Error. Throws as finish does when the output
   * counters are out of step.
   */
  handOver(metadata: Metadata, conversion?: Conversion, inputFormat?: InputFormat): ExtractSuccess {
    this.#open()
    const entries = this.#entries
    let blocks: Block[]
    if (entries.some((entry) => entry instanceof Slot)) {
      const placed: Block[] = []
      eachBlock(entries, 0, (block) => placed.push(block))
      blocks = placed
    } else blocks = entries as Block[]
    const images = blocks.length === 0 && this.#images.length > 0
    const warnings = images ? this.#warnings.concat(this.#images) : this.#warnings
    const result = this.#result(blocks, warnings, metadata, conversion, inputFormat)
    this.#handedOver = true
    return result
  }

  /** The successful result of `blocks` (in output order) and `warnings`; see finish. */
  #result(
    blocks: Block[],
    warnings: Warning[],
    metadata: Metadata,
    conversion: Conversion | undefined,
    inputFormat: InputFormat | undefined,
  ): ExtractSuccess {
    const text = blocks.map((block) => block.text).join('\n\n')
    if (blocks.length !== this.#blocks || text.length !== this.#chars)
      throw new Error(
        `The output counters are out of step: ${blocks.length} blocks and ${text.length} characters, counted ${this.#blocks} and ${this.#chars}`,
      )
    const stats: ExtractSuccess['stats'] = { blocks: blocks.length, chars: text.length }
    if (this.#format === 'pptx') stats.slides = this.#units
    else if (this.#format === 'xlsx') stats.sheets = this.#units
    const h = this.#hidden
    const hidden: HiddenSummary = {
      found: h.slides + h.sheets + h.rows + h.columns + h.shapes + h.paragraphs > 0,
      included: this.includeHidden,
      complete: !this.#stopped,
      slides: h.slides,
      sheets: h.sheets,
      rows: h.rows,
      columns: h.columns,
      shapes: h.shapes,
      paragraphs: h.paragraphs,
    }
    const result: ExtractSuccess = {
      status: this.#lost ? 'partial' : blocks.length > 0 ? 'ok' : this.#unsupported.size > 0 ? 'partial' : 'empty',
      format: this.#format,
      ...(inputFormat === undefined ? {} : { inputFormat }),
      text,
      blocks,
      stats,
      hidden,
      metadata,
      warnings,
      version: EXTRACTOR_VERSION,
    }
    if (conversion !== undefined) result.conversion = conversion
    return result
  }

  /** Throws once the result was handed over (handOver): the builder cannot change what it handed over. */
  #open(): void {
    if (this.#handedOver) throw new Error('The result was handed over: the builder cannot be used any more')
  }

  /** The block `block` becomes, charged to the budget; 'empty' or 'stopped' (truncate mode) when it is not added. */
  #admit(block: TextBlock): Block | 'empty' | 'stopped' {
    const text = normalizeText(block.text)
    if (text === '') return 'empty'
    const limit = this.#overflow(text.length)
    if (limit !== undefined) {
      if (this.#failOnLimit) this.#fail(limit)
      return this.#truncate(limit)
    }
    this.#charge(text.length, 0, 0)
    return textBlock(block, text)
  }

  /** The limit a text block of `textLength` characters would cross; undefined when it fits. */
  #overflow(textLength: number): OutputLimit | undefined {
    if (this.#blocks + 1 > this.#limits.maxBlocks) return 'maxBlocks'
    if (this.#chars + this.#extra + this.#separator() + textLength > this.#limits.maxOutputChars)
      return 'maxOutputChars'
    return undefined
  }

  #push(block: TableBlock, area: number, rows: number, extra: number): void {
    this.#charge(block.text.length, area, rows)
    this.#extra += extra
    this.#shares.set(block, { cells: area, rows, extra })
    this.#entries.push(block)
  }

  /**
   * Removes the last block of the output, or the last entry when that is an empty or unfilled slot (which is then
   * cut), and gives back its share of the counters (see fill).
   */
  #evictLast(): void {
    const last = this.#entries.at(-1) as Block | Slot
    if (last instanceof Slot) {
      const block = last.blocks?.pop()
      if (block !== undefined) {
        this.#refund(block)
        return
      }
      this.#entries.pop()
      last.cut = true
      if (last.blocks !== undefined) this.#filled--
      return
    }
    this.#entries.pop()
    this.#refund(last)
  }

  /**
   * Gives back the share of the last block of the output: its text and the separator before it, its block, its cells,
   * rows and the characters its rows hold beyond its text.
   */
  #refund(block: Block): void {
    this.#blocks--
    this.#chars -= block.text.length + this.#separator()
    const share = this.#shares.get(block)
    if (share !== undefined) {
      this.#cells -= share.cells
      this.#rows -= share.rows
      this.#extra -= share.extra
    }
  }

  /** Characters the next block pays for the separator before it. */
  #separator(): number {
    return this.#blocks > 0 ? SEPARATOR : 0
  }

  #charge(textLength: number, area: number, rows: number): void {
    this.#chars += this.#separator() + textLength
    this.#blocks++
    this.#cells += area
    this.#rows += rows
  }

  #fail(limit: OutputLimit): never {
    throw new DocError(
      'LIMIT_EXCEEDED',
      `The extracted output is larger than ${limit} (${this.#limits[limit]} ${UNIT[limit]})`,
      { limit },
    )
  }

  /** The output is cut by `limit`: it stops, and its one OUTPUT_TRUNCATED warning names `limit` (the latest cut). */
  #truncate(limit: OutputLimit): 'stopped' {
    this.#stopped = true
    this.#lost = true
    const message = `The output was truncated at ${limit} (${this.#limits[limit]} ${UNIT[limit]}); the rest of the document was not read`
    if (this.#truncated === undefined) {
      this.#truncated = { code: 'OUTPUT_TRUNCATED', message, limit }
      this.#warnings.push(this.#truncated)
    } else {
      this.#truncated.message = message
      this.#truncated.limit = limit
    }
    return 'stopped'
  }
}

/** A BlockSink that keeps nothing and reports whether any block would produce text (spec §8.6 hidden counts). */
class Probe implements BlockSink {
  readonly includeHidden: boolean = true
  #found = false

  get found(): boolean {
    return this.#found
  }

  add(block: TextBlock): AddResult {
    return this.#see(() => normalizeText(block.text) !== '')
  }

  addTable(t: TableInput): AddResult {
    return this.#see(() => t.rows.some(rowHasText))
  }

  placeholder(): BuilderSlot {
    return {} as BuilderSlot
  }

  fill(_slot: BuilderSlot, blocks: readonly TextBlock[]): AddResult {
    if (this.#found) return 'stopped'
    for (const block of blocks) if (this.add(block) === 'stopped') return 'stopped'
    return 'empty'
  }

  warnUnsupported(): void {
    // A probe reports nothing.
  }

  countHidden(): void {
    // A probe counts nothing.
  }

  #see(producesText: () => boolean): AddResult {
    if (!this.#found && !producesText()) return 'empty'
    this.#found = true
    return 'stopped'
  }
}

/**
 * A sink that stores nothing: the first block that produces text sets `found` and returns 'stopped' (before it,
 * 'empty'). It answers "would this slide add text with include.hidden: true?" (Task 15), so `includeHidden` is true.
 */
export function createProbe(): BlockSink & { readonly found: boolean } {
  return new Probe()
}

const normalizeCell = (cell: Cell): Cell => (typeof cell === 'string' ? normalizeCellText(cell) : cell)

/** The characters the string cells of `row` hold beyond their lines (extraChars): what `rows` adds to the text. */
function rowExtra(row: readonly Cell[]): number {
  let n = 0
  for (const cell of row) if (typeof cell === 'string') n += extraChars(cell)
  return n
}

/**
 * The columns whose vertical merges a table reader follows whatever maxCells is: more than any Office application
 * writes (PowerPoint allows 75, Word 63), and few enough to cost nothing.
 */
const MERGED_COLUMNS = 1024

/**
 * The columns of a table row, from the first, whose vertical merges a table reader follows (a PPTX `rowSpan`, a DOCX
 * `w:vMerge`): max(floor(maxCells) + 1, MERGED_COLUMNS). A row that has a cell past floor(maxCells) + 1 columns is
 * wider than any row addTable can output, so that table is cut, with a warning, at its first row (a DOCX table
 * flattened into text, in a cell or a text box, excepted: it is not cut by maxCells). Past those columns a cell that a
 * merge from above would cover is read as a cell of its own, and what a row holds of its merges is bounded by the
 * output limit, not by the cells it has.
 */
export function mergedColumns(maxCells: number): number {
  return Math.max(Math.floor(maxCells) + 1, MERGED_COLUMNS)
}

/**
 * Whether a table cell holds text: null never does, a number or a boolean always does, a string does when its
 * normalized text is not empty. The one test of table text: addTable, the probe and the table readers (hidden-table
 * counts, TableReader.rows()) all use it, so they agree on which tables produce text. A normalized cell gives the same
 * answer (normalizeCellText keeps every character hasText looks for). It stops at the first kept character (hasText),
 * so that a cell left out unread, such as a hidden cell referencing a long shared string, costs no time in proportion
 * to its length.
 */
export function cellHasText(cell: Cell): boolean {
  return cell !== null && (typeof cell !== 'string' || hasText(cell))
}

/** Whether a row holds a cell with text. */
const rowHasText = (row: readonly Cell[]): boolean => row.some(cellHasText)

/** Calls `fn` for each block of `entries` from index `from` on, in output order, the blocks placed in slots included. */
function eachBlock(entries: readonly (Block | Slot)[], from: number, fn: (block: Block) => void): void {
  for (let i = from; i < entries.length; i++) {
    const entry = entries[i] as Block | Slot
    if (!(entry instanceof Slot)) fn(entry)
    else if (entry.blocks !== undefined) for (const block of entry.blocks) fn(block)
  }
}

const displayOf = (cell: Cell): string => (cell === null ? '' : String(cell))

/**
 * The text line of a table row (spec §8.1) in table text format `format`: tableLine of its display texts when given,
 * else of its cells (null as ''). tableLine normalizes each cell, so a cell and its normalized text give the same line.
 * The one rule of a table row's line: addTable, SheetBuilder (TableInput.lines) and the readers that need a table
 * block's text (WordprocBuilder's repeats) use it, each with ResultBuilder.tableText.
 */
export function rowLine(row: readonly Cell[], display: readonly string[] | undefined, format: TableTextFormat): string {
  return tableLine(display ?? row.map(displayOf), format)
}

/**
 * The text of a table block made of the first `count` rows whose lines (rowLine) are `lines`: '\n' between them,
 * without the empty lines before the first non-empty one and after the last.
 */
export function tableText(lines: readonly string[], count: number = lines.length): string {
  let first = 0
  let end = count
  while (first < end && lines[first] === '') first++
  while (end > first && lines[end - 1] === '') end--
  return lines.slice(first, end).join('\n')
}

/** `s` cut to MAX_PATH_ELEMENT characters with '…' when longer, without splitting a surrogate pair. */
export function capElement(s: string): string {
  if (s.length <= MAX_PATH_ELEMENT) return s
  let n = MAX_PATH_ELEMENT - 1
  const c = s.charCodeAt(n - 1)
  if (c >= 0xd800 && c <= 0xdbff) n--
  return detach(`${s.slice(0, n)}…`)
}

const capPath = (path: readonly string[]): string[] => path.map(capElement)

/** A fresh block with the fixed keys of its kind. */
function textBlock(block: TextBlock, text: string): TextBlock {
  const path = capPath(block.path)
  switch (block.kind) {
    case 'heading':
      return { kind: 'heading', level: block.level, text, path, source: block.source }
    case 'paragraph':
      return { kind: 'paragraph', text, path, source: block.source }
    case 'list-item':
      return { kind: 'list-item', level: block.level, ordered: block.ordered, text, path, source: block.source }
  }
}

/**
 * The columns a block keeps of a column-numbered table: indexes `left`…`right` (see addTable); `drop`, the characters
 * the `left` columns dropped take from the start of each line with text (their separators).
 */
interface Columns {
  readonly left: number
  readonly right: number
  readonly drop: number
}

/**
 * The table block of the first `count` rows of `t` (`rows` already normalized unless rawStrings), whose lines
 * (rowLine) are `lines`, keeping only the columns `narrowed` when given; its text is tableText of their lines.
 */
function tableBlock(
  t: TableInput,
  rows: Cell[][],
  lines: readonly string[],
  count: number,
  narrowed?: Columns,
): TableBlock {
  const cut = count < t.rows.length
  let kept = cut ? rows.slice(0, count) : rows
  let keptLines = lines
  let columnNumbers = t.columnNumbers
  if (narrowed !== undefined) {
    const { left, right, drop } = narrowed
    kept = kept.map((row) => row.slice(left, right + 1))
    keptLines = narrowLines(lines, count, drop)
    columnNumbers = columnNumbers?.slice(left, right + 1)
  }
  const rowNumbers = t.rowNumbers !== undefined && cut ? t.rowNumbers.slice(0, count) : t.rowNumbers
  const block: TableBlock = {
    kind: 'table',
    text: tableText(keptLines, count),
    path: capPath(t.path),
    source: cut || narrowed !== undefined ? cutSource(t.source, rowNumbers, columnNumbers) : t.source,
    rows: kept,
  }
  if (rowNumbers !== undefined) block.rowNumbers = rowNumbers
  if (columnNumbers !== undefined) block.columnNumbers = columnNumbers
  if (t.hiddenRows !== undefined) {
    // hiddenRows lists the hidden rows present in `rows`, so a cut keeps only those still there.
    const keptRows = cut && rowNumbers !== undefined ? new Set(rowNumbers) : undefined
    block.hiddenRows = keptRows === undefined ? t.hiddenRows : t.hiddenRows.filter((n) => keptRows.has(n))
  }
  if (t.hiddenColumns !== undefined) {
    // Likewise for hiddenColumns and the columns kept.
    const keptColumns = narrowed !== undefined && columnNumbers !== undefined ? new Set(columnNumbers) : undefined
    block.hiddenColumns =
      keptColumns === undefined ? t.hiddenColumns : t.hiddenColumns.filter((n) => keptColumns.has(n))
  }
  return block
}

/** Whether column `j` of a table row holds a filled cell or display text (see addTable). */
function usesColumn(row: readonly Cell[], display: readonly string[] | undefined, j: number): boolean {
  return cellHasText(row[j] ?? null) || (display !== undefined && hasText(display[j] ?? ''))
}

/**
 * The first `count` of `lines` without their leftmost columns, which hold no text in those rows (see addTable): tableLine
 * writes an empty cell as '' in every table text format, so a line with text starts with one separator for each, `drop`
 * characters in all, and an empty line stays empty.
 */
function narrowLines(lines: readonly string[], count: number, drop: number): string[] {
  const narrowed: string[] = []
  for (let i = 0; i < count; i++) {
    const line = lines[i] as string
    narrowed.push(line === '' ? line : line.slice(drop))
  }
  return narrowed
}

/**
 * The source of a table block cut at a row boundary, or narrowed to the columns its rows use (XLSX-19, spec §7.1): an
 * xlsx source with its range becomes a new literal whose range names the rows and columns kept, from the block's
 * rowNumbers (its last) and columnNumbers (its first and last), where it has them. Any other source is kept as it is.
 * Keep the literal in step with the xlsx Source when that gains a field.
 */
function cutSource(
  s: Source,
  rowNumbers: readonly number[] | undefined,
  columnNumbers: readonly number[] | undefined,
): Source {
  if (s.format !== 'xlsx' || (rowNumbers === undefined && columnNumbers === undefined)) return s
  const { sheet, sheetNumber, hidden, part, firstRow, lastRow, firstColumn, lastColumn } = s
  if (firstRow === undefined || lastRow === undefined || firstColumn === undefined || lastColumn === undefined) return s
  return {
    format: 'xlsx',
    sheet,
    sheetNumber,
    hidden,
    part,
    firstRow,
    lastRow: rowNumbers?.at(-1) ?? lastRow,
    firstColumn: columnNumbers?.[0] ?? firstColumn,
    lastColumn: columnNumbers?.at(-1) ?? lastColumn,
  }
}
