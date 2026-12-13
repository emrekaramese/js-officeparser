import { DocError } from '../api/errors'
import type {
  Block,
  Cell,
  Conversion,
  ExtractSuccess,
  HeadingBlock,
  HiddenKind,
  HiddenSummary,
  Limits,
  ListItemBlock,
  Metadata,
  OfficeFormat,
  ParagraphBlock,
  ResolvedOptions,
  Source,
  TableBlock,
  Warning,
  WarningKind,
} from '../api/types'
import { EXTRACTOR_VERSION } from '../api/version'
import { partKey } from '../opc/part-name'
import { normalizeText, tableLine } from '../text/normalize'
import { clip } from '../xml/tokenizer'
import { detach } from './strings'

// The output of one extraction (spec §7, §8.1, §9). Readers add every block as soon as they produce it, so the
// output budget stops reading at once and memory stays bounded by the output limits. The one sanctioned exception is
// placeholder/fill (SmartArt ordering), whose pending text is bounded by the byte limits of the parts read.

/** A block made of text: everything except a table. */
export type TextBlock = HeadingBlock | ParagraphBlock | ListItemBlock

/** A table as a reader produces it; the builder normalizes its cells (see rawStrings) and derives its text. */
export interface TableInput {
  /** Cells as read; string cells are normalized (line breaks kept) unless rawStrings, null stays null. */
  rows: Cell[][]
  /** The text of each cell for the block text; derived from `rows` when absent (null → ''). */
  display?: string[][]
  path: string[]
  source: Source
  rowNumbers?: number[]
  columnNumbers?: number[]
  hiddenRows?: number[]
  hiddenColumns?: number[]
  /**
   * When true, string cells go into the block's `rows` as given, not normalized (XLSX-15: inline text is kept
   * untrimmed). The block text is still normalized, from `display` or the cells, and whether a cell holds text is still
   * cellHasText. The caller gives fresh arrays it never changes afterwards and owns the memory of the strings (detach).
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
  /** One UNSUPPORTED_CONTENT warning per (part, kind); `count` (default 1) is summed. */
  warnUnsupported(part: string, kind: WarningKind, count?: number): void
  countHidden(kind: HiddenKind, n?: number): void
}

/** The limits that cut the output (spec §9): the output stops at them, or fails in error mode. */
export type OutputLimit = 'maxOutputChars' | 'maxBlocks' | 'maxCells'

const UNIT: Readonly<Record<OutputLimit, string>> = {
  maxOutputChars: 'characters',
  maxBlocks: 'blocks',
  maxCells: 'table cells',
}

const UNSUPPORTED: Readonly<Record<WarningKind, string>> = {
  chart: 'Charts are not extracted',
  ole: 'Embedded OLE objects are not extracted',
  altchunk: 'Embedded content in an unsupported format (altChunk) is not extracted',
  richvalue: 'Rich-value cells are not extracted',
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
  readonly cells: number
  readonly hidden: Readonly<HiddenCounts>
}

/** Mark ids `from + 1` to `to`, voided by a rollback to mark `from` while `to` was the last id taken. */
interface VoidedMarks {
  readonly from: number
  readonly to: number
}

/** Builds the successful result of one extraction and enforces the output budget (spec §9). */
export class ResultBuilder implements BlockSink {
  readonly includeHidden: boolean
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
  #chars = 0
  #cells = 0
  readonly #hidden: HiddenCounts = { slides: 0, sheets: 0, rows: 0, columns: 0, shapes: 0, paragraphs: 0 }
  #units = 0
  #stopped = false
  /** The one OUTPUT_TRUNCATED warning, once the output is cut. */
  #truncated: Warning | undefined = undefined
  /** The cells each table entry was charged (see fill's eviction). */
  readonly #areas = new WeakMap<Block, number>()
  /** Whether a PART_SKIPPED or OUTPUT_TRUNCATED warning exists. */
  #lost = false
  readonly #warnings: Warning[] = []
  /** The keys of the parts skipped (see skipPart): a name up to MAX_PART characters, past it its length and hash. */
  readonly #skipped = new Set<string>()
  readonly #skippedLong = new Set<string>()
  /** More than MAX_SKIPPED parts were skipped: the warning that says so has been given. */
  #skippedMore = false
  readonly #unsupported = new Map<string, Warning>()
  /** The FORMULA_RESULT_MISSING warning of each part, by partKey. */
  readonly #formulaMissing = new Map<string, Warning>()

  constructor(format: OfficeFormat, opts: ResolvedOptions) {
    this.#format = format
    this.#limits = opts.limits
    this.#failOnLimit = opts.onOutputLimit === 'error'
    this.includeHidden = opts.include.hidden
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
    if (this.#stopped) return 'stopped'
    const made = this.#admit(block)
    if (typeof made === 'string') return made
    this.#entries.push(made)
    return 'added'
  }

  /**
   * Adds a table. When it does not fit, truncate mode adds its longest row prefix that fits (none when that prefix
   * has no text) and stops; error mode throws LIMIT_EXCEEDED and adds nothing.
   */
  addTable(t: TableInput): AddResult {
    if (this.#stopped) return 'stopped'
    if (!t.rows.some(rowHasText)) return 'empty'
    const rows = t.rawStrings === true ? t.rows : t.rows.map((row) => row.map(normalizeCell))
    const width = rows.reduce((w, row) => Math.max(w, row.length), 0)
    const lines = rows.map((row, i) => rowLine(row, t.display?.[i]))

    // The longest row prefix that fits. The text of a prefix runs from its first to its last non-empty line.
    let fit = 0
    let limit: OutputLimit | undefined
    if (this.#blocks + 1 > this.#limits.maxBlocks) limit = 'maxBlocks'
    else {
      const room = this.#limits.maxOutputChars - this.#chars - this.#separator()
      let first = -1
      let last = -1
      let lineChars = 0
      for (let k = 0; k < lines.length; k++) {
        const length = (lines[k] as string).length
        if (length > 0) {
          if (first < 0) first = k
          last = k
          lineChars += length
        }
        const textLength = first < 0 ? 0 : lineChars + (last - first)
        // The maxCells cut (the else-if below): TableReader.rows() (pptx) and TableGrid.rows() (docx,
        // src/formats/wordproc/grid.ts) rely on it. When the rows one returns that this cut can let out hold no text
        // but the table has text past them, rows() appends one internal row carrying that text, so that the table is
        // cut (reported as truncated) instead of dropped as empty. That row must always fall at or after the first row
        // this cut refuses (row floor(maxCells / width) when no cells are charged yet, an earlier one otherwise), so it
        // is never output. Any change to this cut (the width it uses, the area charged per row) must keep that so; the
        // tests 'never outputs the internal row of text past maxCells' (pptx) and 'adds one internal row for text found
        // only past the returned rows' (grid.test.ts) pin it.
        if (textLength > room) limit = 'maxOutputChars'
        else if (this.#cells + (k + 1) * width > this.#limits.maxCells) limit = 'maxCells'
        if (limit !== undefined) break
        fit = k + 1
      }
    }
    if (limit === undefined) {
      this.#push(tableBlock(t, rows, lines, rows.length), width * rows.length)
      return 'added'
    }
    if (this.#failOnLimit) this.#fail(limit)
    const kept = rows.slice(0, fit)
    if (kept.some(rowHasText)) this.#push(tableBlock(t, kept, lines, fit), width * fit)
    return this.#truncate(limit)
  }

  /** Reserves a place at the current end of the output. Once the output has stopped, the place is past the cut. */
  placeholder(): BuilderSlot {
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
   * separator it adds, its block, its cells), until it fits; the output is then cut there. Only when it does not fit
   * with nothing after the slot is the fill itself truncated, and every entry after the slot is gone by then. Either
   * way there is one OUTPUT_TRUNCATED warning, which names the limit of the final (earliest) cut. In error mode a
   * block that does not fit throws LIMIT_EXCEEDED and nothing is evicted.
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
      this.#charge(text.length, 0)
      placed.push(textBlock(block, text))
    }
    return this.#stopped ? 'stopped' : placed.length > 0 ? 'added' : 'empty'
  }

  /** Whether `slot` is past the cut of the truncated output (see fill): its fill would place nothing. */
  isCut(slot: BuilderSlot): boolean {
    return (slot as unknown as Slot).cut === true
  }

  warnUnsupported(part: string, kind: WarningKind, count = 1): void {
    // The kind comes first: it never holds '\n', so the key is unambiguous whatever the part name holds.
    const key = `${kind}\n${partKey(part)}`
    const known = this.#unsupported.get(key)
    if (known !== undefined) {
      known.count = (known.count ?? 0) + count
      return
    }
    const warning: Warning = { code: 'UNSUPPORTED_CONTENT', message: UNSUPPORTED[kind], part, kind, count }
    this.#unsupported.set(key, warning)
    this.#warnings.push(warning)
  }

  /**
   * One FORMULA_RESULT_MISSING warning per part (XLSX-16: formulas without a cached result); `count` (default 1) is
   * summed. It never makes the result partial (spec §7.1).
   */
  warnFormulaResultMissing(part: string, count = 1): void {
    const key = partKey(part)
    const known = this.#formulaMissing.get(key)
    if (known !== undefined) {
      known.count = (known.count ?? 0) + count
      return
    }
    const warning: Warning = {
      code: 'FORMULA_RESULT_MISSING',
      message: 'Formulas without a cached result are left empty; formulas are not evaluated',
      part,
      count,
    }
    this.#formulaMissing.set(key, warning)
    this.#warnings.push(warning)
  }

  countHidden(kind: HiddenKind, n = 1): void {
    this.#hidden[kind] += n
  }

  /** Captures the entries (placeholders included), the output counters and the hidden counts. */
  mark(): BuilderMark {
    const state: MarkState = {
      owner: this,
      id: ++this.#marks,
      entries: this.#entries.length,
      filled: this.#filled,
      blocks: this.#blocks,
      chars: this.#chars,
      cells: this.#cells,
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
    this.#cells = state.cells
    Object.assign(this.#hidden, state.hidden)
  }

  /** Whether a block was added since `m`, placed by fill() included; empty or unfilled placeholders do not count. */
  hasBlocksSince(m: BuilderMark): boolean {
    const entries = this.#entries
    for (let i = (m as unknown as MarkState).entries; i < entries.length; i++) {
      const entry = entries[i]
      if (!(entry instanceof Slot) || (entry.blocks !== undefined && entry.blocks.length > 0)) return true
    }
    return false
  }

  /** Sets the `path` of every non-heading block added since `m` (placed by fill() included) to `path`, capped. */
  setPathSince(m: BuilderMark, path: readonly string[]): void {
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
   * part, says that more were skipped.
   */
  skipPart(part: string, reason: string): void {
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
      message: `The part could not be read and was skipped: ${reason}`,
      part: clip(part, MAX_PART),
    })
  }

  /**
   * Stops the output at `limit` like a cut there: LIMIT_EXCEEDED in error mode, else OUTPUT_TRUNCATED. No-op once
   * stopped. For a reader that knows content was lost to a limit before it reached the output (an embedded document
   * whose recording was cut, see src/xml/recorder.ts), so that it is not lost silently.
   */
  stop(limit: OutputLimit): 'stopped' {
    if (this.#stopped) return 'stopped'
    if (this.#failOnLimit) this.#fail(limit)
    return this.#truncate(limit)
  }

  /** Counts one unit in the output: a slide (pptx) or a sheet (xlsx). */
  countUnit(): void {
    this.#units++
  }

  /**
   * The successful result: blocks in output order (placeholders resolved), their text, stats and warnings. The result
   * shares no mutable object with the builder, so later calls do not change it. Throws a plain Error (internal) when
   * the output counters are out of step with the blocks, which would void the output limits.
   */
  finish(metadata: Metadata, conversion?: Conversion): ExtractSuccess {
    const blocks: Block[] = []
    // Copies: setPathSince sets the path of a stored block. Their arrays are never changed in place.
    eachBlock(this.#entries, 0, (block) => blocks.push({ ...block }))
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
      status: this.#lost ? 'partial' : blocks.length === 0 ? 'empty' : 'ok',
      format: this.#format,
      text,
      blocks,
      stats,
      hidden,
      metadata,
      // Copies: warnUnsupported sums into its warning in place.
      warnings: this.#warnings.map((warning) => ({ ...warning })),
      version: EXTRACTOR_VERSION,
    }
    if (conversion !== undefined) result.conversion = conversion
    return result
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
    this.#charge(text.length, 0)
    return textBlock(block, text)
  }

  /** The limit a text block of `textLength` characters would cross; undefined when it fits. */
  #overflow(textLength: number): OutputLimit | undefined {
    if (this.#blocks + 1 > this.#limits.maxBlocks) return 'maxBlocks'
    if (this.#chars + this.#separator() + textLength > this.#limits.maxOutputChars) return 'maxOutputChars'
    return undefined
  }

  #push(block: TableBlock, area: number): void {
    this.#charge(block.text.length, area)
    this.#areas.set(block, area)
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

  /** Gives back the share of the last block of the output: its text and the separator before it, its block, its cells. */
  #refund(block: Block): void {
    this.#blocks--
    this.#chars -= block.text.length + this.#separator()
    this.#cells -= this.#areas.get(block) ?? 0
  }

  /** Characters the next block pays for the separator before it. */
  #separator(): number {
    return this.#blocks > 0 ? SEPARATOR : 0
  }

  #charge(textLength: number, area: number): void {
    this.#chars += this.#separator() + textLength
    this.#blocks++
    this.#cells += area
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

const normalizeCell = (cell: Cell): Cell => (typeof cell === 'string' ? normalizeText(cell) : cell)

/**
 * Whether a table cell holds text: null never does, a number or a boolean always does, a string does when its
 * normalized text is not empty. The one test of table text: addTable, the probe and the table readers (hidden-table
 * counts, TableReader.rows()) all use it, so they agree on which tables produce text. A normalized cell gives the same
 * answer (normalizeText is idempotent).
 */
export function cellHasText(cell: Cell): boolean {
  return cell !== null && (typeof cell !== 'string' || normalizeText(cell) !== '')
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
 * The text line of a table row (spec §8.1): tableLine of its display texts when given, else of its cells (null as
 * ''). tableLine normalizes each cell, so a cell and its normalized text give the same line. The one rule of a table
 * row's line: addTable and the readers that need a table block's text (WordprocBuilder's repeats) use it.
 */
export function rowLine(row: readonly Cell[], display?: readonly string[]): string {
  return tableLine(display ?? row.map(displayOf))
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

/** A 64-bit hash of the UTF-16 code units of `s`, in base 36: a flat one-byte string of at most 15 characters. */
function hash(s: string): string {
  // Two 32-bit lanes: FNV-1a, and a multiply-xorshift hash of other constants.
  let h = 0x811c9dc5
  let g = 0x9e3779b9
  for (let i = 0; i < s.length; i++) {
    const c = s.charCodeAt(i)
    h = Math.imul(h ^ c, 0x01000193)
    g = Math.imul(g ^ c, 0x5bd1e995)
    g ^= g >>> 15
  }
  return `${(h >>> 0).toString(36)}:${(g >>> 0).toString(36)}`
}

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
 * The table block of the first `count` rows of `t` (`rows` already normalized unless rawStrings, and cut to them); its
 * text is tableText of their lines.
 */
function tableBlock(t: TableInput, rows: Cell[][], lines: readonly string[], count: number): TableBlock {
  const cut = count < t.rows.length
  const rowNumbers = t.rowNumbers !== undefined && cut ? t.rowNumbers.slice(0, count) : t.rowNumbers
  const block: TableBlock = {
    kind: 'table',
    text: tableText(lines, count),
    path: capPath(t.path),
    source: cut ? cutSource(t.source, rowNumbers?.at(-1)) : t.source,
    rows,
  }
  if (rowNumbers !== undefined) block.rowNumbers = rowNumbers
  if (t.columnNumbers !== undefined) block.columnNumbers = t.columnNumbers
  if (t.hiddenRows !== undefined) {
    // hiddenRows lists the hidden rows present in `rows`, so a cut keeps only those still there.
    const kept = cut && rowNumbers !== undefined ? new Set(rowNumbers) : undefined
    block.hiddenRows = kept === undefined ? t.hiddenRows : t.hiddenRows.filter((n) => kept.has(n))
  }
  if (t.hiddenColumns !== undefined) block.hiddenColumns = t.hiddenColumns
  return block
}

/**
 * The source of a table block cut at a row boundary whose last kept row is `lastRow` (XLSX-19, from its rowNumbers):
 * an xlsx source with its range becomes a new literal whose range ends at that row. The columns stay, as a cut drops no
 * column and the table stays rectangular. Any other source is kept as it is.
 */
function cutSource(s: Source, lastRow: number | undefined): Source {
  if (s.format !== 'xlsx' || lastRow === undefined) return s
  const { sheet, sheetNumber, hidden, part, firstRow, firstColumn, lastColumn } = s
  if (firstRow === undefined || s.lastRow === undefined || firstColumn === undefined || lastColumn === undefined)
    return s
  return { format: 'xlsx', sheet, sheetNumber, hidden, part, firstRow, lastRow, firstColumn, lastColumn }
}
