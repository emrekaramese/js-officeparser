import { DEFAULT_TABLE_TEXT } from '../../api/options'
import type { Source } from '../../api/types'
import {
  type BuilderMark,
  type ResultBuilder,
  rowLine,
  StopReading,
  type TextBlock,
  tableText,
} from '../../core/result'
import { detach } from '../../core/strings'
import { cellLine, NESTED_SEPARATOR, normalizeText, TextBuffer, type TextKind } from '../../text/normalize'
import { knownColumns, spanAt, TableGrid } from './grid'

// The shared output rules of the word-processing readers (roadmap §3.1; spec §7.1, §7.2, §8.3, §8.6). DOCX writes its
// story events here, as DOC, ODT and RTF will: this module knows blocks, paths, joins, tables, text boxes and repeats,
// never XML.

/** The story a paragraph is in: the `part` of its block's source. */
export type StoryPart = 'body' | 'header' | 'footer' | 'footnote' | 'endnote' | 'comment'

export type ParaKind =
  | { readonly kind: 'paragraph' }
  | { readonly kind: 'heading'; readonly level: number } // 1–9
  | { readonly kind: 'list-item'; readonly level: number; readonly ordered: boolean } // level from 0

export interface ParaFlags {
  /**
   * The paragraph holds hidden text: counted once in hidden.paragraphs (spec §8.6). The caller passes `text` with the
   * hidden runs already left out, or kept when include.hidden is on.
   */
  readonly hidden?: boolean
  /** Joined to the next paragraph with no separator (drop cap, hidden paragraph mark). */
  readonly joinNext?: boolean
}

const PARAGRAPH: ParaKind = { kind: 'paragraph' }

/** The most separators or line breaks a flattened table appends at once (see appendRepeated). */
const REPEAT_BATCH = 1024

/** The length of the '\n\n' between two blocks in the text of the output (ResultBuilder). */
const BLOCK_SEPARATOR = 2

/**
 * The paragraphs held to be joined (ParaFlags.joinNext): the kind of the first one with text (while none has, of the
 * last one so far), and their text so far.
 */
interface Join {
  kind: ParaKind
  /** Bounded by the room its flow has left (see the class): a join no output can show is not held whole. */
  readonly text: TextBuffer
}

/** A paragraph a text box holds for the story level: a node of a Segment. */
interface Node {
  readonly kind: ParaKind
  /** Bounded by the room left (TextBuffer), and detached. */
  readonly text: string
  /** Its output length, plus the separator before its block. */
  readonly cost: number
  prev: Node | undefined
  next: Node | undefined
}

/**
 * Paragraphs held for the story level, in order: a doubly linked list, so that what a text box holds moves to the
 * flow around it as one piece, and can be cut from its end.
 */
interface Segment {
  head: Node | undefined
  tail: Node | undefined
  /** The total cost of its nodes, and their number. */
  cost: number
  count: number
}

/**
 * Paragraphs that end up in a cell's text: joined with '\n' in one TextBuffer, 'cell' for a cell of a table block
 * (`rows` keeps its line breaks), 'line' for a cell of a flattened table (only its line is shown).
 */
interface Lines {
  readonly text: TextBuffer
  /** Whether a paragraph has been appended: the next one gets a '\n' first. */
  lines: boolean
}

/** What every place paragraphs go to (a flow) has. */
interface FlowState {
  /** Each flow joins its own paragraphs, so a join never runs into or out of another flow. */
  join: Join | undefined
  /**
   * `waiting` holds what the text boxes that ended in this flow hold, one entry per box, in order, waiting for their
   * place: right after the next paragraph of this flow (their anchor) has been added, with its join if it has one; in
   * a cell, at the end of the cell. The first `anchored` entries have seen their anchor and wait for its join.
   */
  anchored: number
  /** The total size of `waiting`: costs at the story level (Segment.cost), output lengths in a cell. */
  waitingSize: number
}

/** The story level: its paragraphs are blocks. */
interface StoryFlow extends FlowState {
  readonly type: 'story'
  readonly waiting: Segment[]
  /** The number of paragraphs in `waiting`. */
  waitingCount: number
}

/** A text box whose text ends up at the story level (it is there, or in such a box): its paragraphs become blocks. */
interface BoxFlow extends FlowState {
  readonly type: 'box'
  /**
   * The cost and the number of what comes before this box's own paragraphs in the output (see the class): the
   * paragraphs held around it, a pending join and the boxes waiting before it, when it began.
   */
  readonly before: number
  readonly beforeCount: number
  readonly held: Segment
  readonly waiting: Segment[]
  waitingCount: number
}

/** A table cell: its paragraphs make its text, joined with '\n'. */
interface CellFlow extends FlowState {
  readonly type: 'cell'
  /** The grid positions the cell spans (beginCell's `columns`). */
  readonly columns: number
  /**
   * The output length of the text known, when it began, in the row or paragraph its text ends up in (see the class):
   * #known of the table it is in.
   */
  readonly before: number
  readonly content: Lines
  readonly waiting: Lines[]
}

/** A text box whose text ends up in a cell (it is in one, or in such a box): held like the cell's own text. */
interface CellBoxFlow extends FlowState {
  readonly type: 'cell-box'
  /** As CellFlow.before. */
  readonly before: number
  readonly content: Lines
  readonly waiting: Lines[]
}

type Flow = StoryFlow | BoxFlow | CellFlow | CellBoxFlow

/** A table at the story level: a table block. */
interface GridTable {
  readonly type: 'grid'
  readonly grid: TableGrid
  /** Whether a row is open. */
  row: boolean
  /** The total output length of the cells ended so far: what comes before the next cell's text. */
  held: number
}

/**
 * A table inside a cell or a text box: no grid is kept; each row becomes its line as it ends. Its text is the lines of
 * its rows, '\n' between rows, without the empty lines at its ends: the cells' lines (cellLine) joined with
 * NESTED_SEPARATOR whatever the table text format, nothing escaped, positions without text '' and none at the end of a
 * row (as tableLine). A row with no position adds no line, as TableGrid stores none.
 */
interface FlatTable {
  readonly type: 'flat'
  /** knownColumns of beginTable's `columns`: spans are capped to it as in TableGrid (spanAt). */
  readonly columns: number | undefined
  /** As CellFlow.before: #known of the flow it is in when it began. */
  readonly before: number
  /** Its text so far; its TextKind is that of the flow it is in. */
  readonly text: TextBuffer
  row: boolean
  /** The rows with text so far, and the rows without text since the last of them (written when one with text comes). */
  lines: number
  blank: number
  /** The open row: its grid position, whether a position with text was written, and the empty positions since. */
  cursor: number
  written: boolean
  gap: number
}

type Table = GridTable | FlatTable
type Frame = Flow | Table

/** What a header or footer story needs to be compared with the earlier ones of its part (see endStory). */
interface Repeats {
  /**
   * The normalized texts of the blocks the story added, in order; a table's in the default table text format, whatever
   * the tableText option, so that which stories repeat, and so which blocks stay, does not depend on it.
   */
  readonly texts: string[]
  /** The texts of the earlier stories of the same part that were kept. */
  readonly seen: Set<string>
}

interface Story {
  readonly part: StoryPart
  /** Where the story starts in the output: a repeated header or footer, or an abandoned story, goes back to it. */
  readonly mark: BuilderMark
  /** For a body story, the heading stack as it began (an abandoned story leaves it so); undefined for the others. */
  readonly headings: readonly Heading[] | undefined
  /** Set for a header or footer story; undefined for the others. */
  readonly repeats: Repeats | undefined
}

interface Heading {
  readonly level: number
  /** Normalized: as the heading's block has it. */
  readonly text: string
}

/**
 * Turns the paragraphs, tables and text boxes of a word-processing document into blocks, story by story (roadmap
 * §3.1; spec §7.1):
 *
 * - Each block's source is `{ format: 'docx', part }`, part being its story. ResultBuilder normalizes its text and caps
 *   its path elements (200 characters, '…').
 * - Body blocks get the heading stack as path, the block itself left out; the other stories get []. Only a body
 *   heading at the story level changes the stack: one of level N keeps the levels below N, then goes on top. A heading
 *   whose normalized text is empty adds no block and leaves the stack alone. In the other stories a heading stays a
 *   heading. A heading's text is one line (XP-21, see cellLine): its line breaks become a space, in its block and so
 *   in the path.
 * - Paragraphs go to the innermost open story level, cell or text box (a flow). A paragraph with `joinNext` is held,
 *   and the next paragraph of its flow is appended to it with no separator; the joined paragraph has the kind of the
 *   first of them with text (any character normalizeText keeps). One deleted or hidden whole, its mark too, so leaves
 *   no trace: the next one keeps its own kind, as in Word's accepted view. A pending join is added as it is when its
 *   story, cell or text box ends, and when a table starts in its flow.
 * - `hidden` counts one hidden paragraph for each paragraph() call, empty or joined (spec §8.6: one per Word paragraph).
 * - A table at the story level is a table block (TableGrid, ResultBuilder.addTable); one without text adds nothing. A
 *   cell's text is its paragraphs joined with '\n' (headings and list items as plain text). A table in a cell or a
 *   text box is flattened into one paragraph of that flow: the text its table block would have (see FlatTable); one
 *   without text adds nothing.
 * - A text box's paragraphs are held. At the story level, and in a text box, they are placed right after the next
 *   paragraph of the flow the box is in (its anchor, even one with no text), or after that paragraph's join when it
 *   has one; so nested boxes each follow their own anchor. Boxes whose anchor never comes are placed at the end of
 *   their story or box. In a cell they are appended to the cell text when the cell ends. A heading from a box changes
 *   the stack when it is added.
 *
 * What is held is bounded by the output limits together, not per container (spec §5.2, §9): each new cell, flattened
 * table, join or text box gets as room what limits.maxOutputChars leaves after the text known so far that the output
 * must also hold for its text to be shown (`before`), and its TextBuffer holds no more than that room and one more
 * character, so a cut is still reported (the row or block that holds it cannot be output). `before` is a lower bound:
 * counting text the output may not hold would cut text that then fits, and the output would show it cut with no
 * warning.
 *
 * - A block is added whole or not at all, and so is each row of a table block (its rows that fit are added). A cell's
 *   text ends up in such a row, or in a paragraph of a story-level box (a flattened table); so in a cell, or a table or
 *   box in one, all the text known so far in that row or paragraph counts, whatever its order: the cells ended before
 *   (in a story-level table, those of the earlier rows too), the text of the open cells and flattened tables around
 *   it, the boxes waiting in those cells and their pending joins, and what the story-level box holds before it.
 * - At the story level and in a text box there, whose paragraphs are blocks of their own, what comes before it in the
 *   output counts: the paragraphs held before it, a pending join that has text, the boxes waiting before it. Each
 *   costs its length plus the block separator and counts as one block. A paragraph is held unless what comes before
 *   it (not the boxes waiting in its own box, which come after it) costs more than maxOutputChars and one separator
 *   (the first block of the output has none) or is more than maxBlocks blocks: the paragraph that reports a cut is
 *   kept, as TextBuffer keeps the character that does. When boxes are placed after an anchor, their paragraphs past
 *   those bounds are let go from the end. A paragraph with no text is not held there, as it adds nothing.
 * - A box in a cell is held like the cell's text, in one TextBuffer: its paragraphs with no text are line breaks. A box
 *   whose text has no character that is kept (all its paragraphs without text: hidden, or not written) adds no line
 *   to the cell, as a story-level box adds no block and a flattened table without text nothing.
 *
 * - A header or footer story whose text (its normalized block texts, tables included, joined with '\n\n') equals that
 *   of an earlier kept story of the same part is taken back (ResultBuilder.mark/rollback), its hidden counts included.
 *   An empty story is never taken back: it adds no block, and its hidden counts stay.
 * - A story can be abandoned instead of ended (abortStory): it is taken back whole, as if it had never begun.
 *
 * Once the output has stopped, every call but abortStory() throws StopReading; the reader does not catch it. A call
 * made outside a story, beginStory() inside one, or a table or text box call out of order (a row outside a table,
 * endCell() with no open cell, a paragraph in a table outside its cells, endStory() inside a table or box...) throws a
 * plain Error (a programming error).
 */
export class WordprocBuilder {
  readonly #out: ResultBuilder
  /** limits.maxOutputChars and limits.maxBlocks: the bounds on what is held (see the class). */
  readonly #maxChars: number
  readonly #maxBlocks: number
  #story: Story | undefined = undefined
  /** The open flows and tables, the story level first; empty outside a story. */
  readonly #frames: Frame[] = []
  /** The body's heading stack: levels increase from the bottom up. */
  readonly #headings: Heading[] = []
  /** The texts of the header stories kept, and of the footer stories (see Repeats). */
  readonly #headers = new Set<string>()
  readonly #footers = new Set<string>()

  constructor(out: ResultBuilder) {
    this.#out = out
    this.#maxChars = out.limits.maxOutputChars
    this.#maxBlocks = out.limits.maxBlocks
  }

  /** Starts a story. Body blocks get the heading stack as path; the other stories get []. */
  beginStory(part: StoryPart): void {
    if (this.#out.stopped) throw new StopReading()
    if (this.#story !== undefined)
      throw new Error('beginStory() was called while a story is open: call endStory() first')
    const seen = part === 'header' ? this.#headers : part === 'footer' ? this.#footers : undefined
    const repeats = seen === undefined ? undefined : { texts: [], seen }
    // The stack holds at most 9 headings, levels 1 to 9 increasing: a copy is cheap.
    const headings = part === 'body' ? this.#headings.slice() : undefined
    this.#story = { part, mark: this.#out.mark(), headings, repeats }
    this.#frames.push({ type: 'story', waiting: [], waitingCount: 0, ...flowState() })
  }

  /**
   * Ends the story. A header or footer story whose text equals an earlier header/footer story of the same part is
   * taken back (ResultBuilder.mark/rollback).
   */
  endStory(): void {
    const { mark, repeats } = this.#open('endStory')
    if (this.#frames.length !== 1) this.#outOfOrder('endStory', 'every table and text box of the story closed')
    this.#end(this.#frames[0] as StoryFlow)
    this.#frames.length = 0
    this.#story = undefined
    if (repeats === undefined || repeats.texts.length === 0) return
    // Normalized texts are flat strings that own their memory, and so is their join: nothing to detach.
    const text = repeats.texts.join('\n\n')
    if (repeats.seen.has(text)) this.#out.rollback(mark)
    else repeats.seen.add(text)
  }

  /**
   * Abandons the open story, as if it had never begun: what it added is taken back (ResultBuilder.mark/rollback, its
   * hidden counts included), what it holds is dropped (a pending join, the text boxes waiting for their anchor, its
   * open tables, cells and boxes), and a body story's heading stack is as the story found it. A header or footer story
   * is neither compared with the earlier ones of its part nor kept for the later ones (see endStory).
   *
   * For a reader whose part breaks mid-parse, wherever it is (DOCX: a side part that is skipped, see readSecondary):
   * endStory() there would add what the story holds, and throws inside a table or box. Unlike the other methods it
   * does not throw StopReading once the output has stopped; outside a story it throws a plain Error.
   */
  abortStory(): void {
    const story = this.#story
    if (story === undefined) throw new Error('abortStory() needs an open story: call beginStory() first')
    this.#frames.length = 0
    this.#story = undefined
    if (story.headings !== undefined) this.#headings.splice(0, this.#headings.length, ...story.headings)
    this.#out.rollback(story.mark)
  }

  /**
   * Inside a cell: appended to the cell text with '\n'. Inside a text box: held until the anchoring paragraph is
   * added, then added after it. Otherwise added now.
   */
  paragraph(text: string, kind: ParaKind, flags?: ParaFlags): void {
    const flow = this.#flow('paragraph')
    if (flags?.hidden === true) this.#out.countHidden('paragraphs', 1)
    // This paragraph anchors the text boxes waiting here; in a cell they wait for the end of the cell.
    if (flow.type !== 'cell') flow.anchored = flow.waiting.length
    const join = flow.join
    if (join !== undefined) {
      // No text yet: what is held adds nothing, nor does its kind.
      if (join.text.length === 0) join.kind = kind
      join.text.append(text)
      if (flags?.joinNext !== true) this.#flush(flow)
    } else if (flags?.joinNext === true) {
      const held = new TextBuffer(this.#room(this.#known(flow)), textKind(flow))
      held.append(text)
      flow.join = { kind, text: held }
    } else {
      this.#emit(flow, kind, text)
      this.#release(flow)
    }
  }

  /**
   * `columns`: the grid's column count when known (DOCX tblGrid, DOC itcMac, ODF table-column, RTF cellx). A span is
   * capped to it. A table inside a cell is flattened into the cell text (rows '\n', cells NESTED_SEPARATOR, whatever the
   * table text format).
   */
  beginTable(columns?: number): void {
    const flow = this.#flow('beginTable')
    this.#flush(flow)
    if (flow.type === 'story') {
      const grid = new TableGrid(columns, this.#out.limits.maxCells)
      this.#frames.push({ type: 'grid', grid, row: false, held: 0 })
      return
    }
    const before = this.#known(flow)
    this.#frames.push({
      type: 'flat',
      columns: knownColumns(columns),
      before,
      text: new TextBuffer(this.#room(before), textKind(flow)),
      row: false,
      lines: 0,
      blank: 0,
      cursor: 0,
      written: false,
      gap: 0,
    })
  }

  beginRow(): void {
    const table = this.#table('beginRow', false)
    table.row = true
    if (table.type === 'grid') {
      table.grid.beginRow()
      return
    }
    table.cursor = 0
    table.written = false
    table.gap = 0
  }

  /** `columns` defaults to 1. */
  beginCell(columns?: number): void {
    const table = this.#table('beginCell', true)
    const before = table.type === 'grid' ? table.held : table.before + table.text.length
    const content = lines(this.#room(before), table.type === 'grid' ? 'cell' : 'line')
    this.#frames.push({ type: 'cell', columns: columns ?? 1, before, content, waiting: [], ...flowState() })
  }

  /** A continuation of a vertical or horizontal merge: null over `columns`. */
  coveredCell(columns?: number): void {
    const table = this.#table('coveredCell', true)
    if (table.type === 'grid') table.grid.covered(columns ?? 1)
    else this.#position(table, null, columns ?? 1)
  }

  /** Empty grid positions before or after a row (gridBefore/gridAfter, ODF/RTF gaps). */
  skipCells(columns: number): void {
    const table = this.#table('skipCells', true)
    // A count below 1, or not finite, skips nothing (a span below 1 would be one position).
    if (!(Number.isFinite(columns) && columns >= 1)) return
    if (table.type === 'grid') table.grid.skip(columns)
    else this.#position(table, null, columns)
  }

  endCell(): void {
    const cell = this.#innermost('endCell', 'an open cell', 'cell')
    this.#end(cell)
    this.#frames.pop()
    const table = this.#frames.at(-1) as Table
    const text = cell.content.text
    if (table.type === 'grid') {
      table.held += text.length
      table.grid.cell(text.take(), cell.columns)
    } else {
      this.#position(table, text, cell.columns)
    }
  }

  endRow(): void {
    const table = this.#table('endRow', true)
    table.row = false
    if (table.type === 'grid') table.grid.endRow()
    else if (table.written) {
      table.lines++
      table.blank = 0
    } else if (table.lines > 0 && table.cursor > 0) {
      table.blank++
    }
  }

  endTable(): void {
    const table = this.#table('endTable', false)
    this.#frames.pop()
    if (table.type === 'flat') {
      // TextBuffer.length is 0 exactly when the text has no character normalizeText keeps.
      if (table.text.length === 0) return
      const flow = this.#frames.at(-1) as Flow
      // In a cell, or a box in one, its text is passed on without being read again: a text costs one pass however
      // deep its tables are nested.
      if (flow.type === 'cell' || flow.type === 'cell-box') absorbParagraph(flow.content, table.text)
      else this.#emit(flow, PARAGRAPH, table.text.take())
      return
    }
    const { part, repeats } = this.#story as Story
    const rows = table.grid.rows()
    const path = part === 'body' ? this.#headings.map((h) => h.text) : []
    const result = this.#out.addTable({ rows, path, source: { format: 'docx', part } })
    if (result === 'stopped') throw new StopReading()
    // All of `rows` were added: their table text is the block's in the default format (see Repeats).
    if (result === 'added')
      repeats?.texts.push(tableText(rows.map((row) => rowLine(row, undefined, DEFAULT_TABLE_TEXT))))
  }

  beginTextBox(): void {
    const flow = this.#flow('beginTextBox')
    if (flow.type === 'story' || flow.type === 'box') {
      // The box's paragraphs come after the boxes already waiting in `flow`, and after its pending join (the paragraph
      // that anchors them) once that has text: one with none may add no block, and `before` must stay a lower bound.
      const length = flow.join?.text.length ?? 0
      const join = length > 0 ? 1 : 0
      const before = this.#known(flow) + flow.waitingSize + join * (length + BLOCK_SEPARATOR)
      const beforeCount = (flow.type === 'box' ? flow.beforeCount + flow.held.count : 0) + flow.waitingCount + join
      const held = segment()
      this.#frames.push({ type: 'box', before, beforeCount, held, waiting: [], waitingCount: 0, ...flowState() })
    } else {
      const before = this.#known(flow)
      const content = lines(this.#room(before), flow.content.text.kind)
      this.#frames.push({ type: 'cell-box', before, content, waiting: [], ...flowState() })
    }
  }

  endTextBox(): void {
    const box = this.#innermost('endTextBox', 'an open text box', 'box', 'cell-box')
    this.#end(box)
    this.#frames.pop()
    const flow = this.#frames.at(-1) as Flow
    // A box's text ends up where that of the flow around it does: a story-level box is in a story-level flow.
    if (box.type === 'box') {
      const around = flow as StoryFlow | BoxFlow
      around.waiting.push(box.held)
      around.waitingSize += box.held.cost
      around.waitingCount += box.held.count
    } else {
      const around = flow as CellFlow | CellBoxFlow
      around.waiting.push(box.content)
      around.waitingSize += box.content.text.length
    }
  }

  /** The open story; throws StopReading once the output has stopped, and a plain Error naming `method` outside one. */
  #open(method: string): Story {
    if (this.#out.stopped) throw new StopReading()
    if (this.#story === undefined) throw new Error(`${method}() needs an open story: call beginStory() first`)
    return this.#story
  }

  /** The innermost flow (see #open); a plain Error when a table is innermost, outside its cells. */
  #flow(method: string): Flow {
    this.#open(method)
    const frame = this.#frames.at(-1) as Frame
    if (frame.type !== 'grid' && frame.type !== 'flat') return frame
    return this.#outOfOrder(method, 'a story, a cell or a text box, not a table outside its cells')
  }

  /** The innermost table (see #open), which must have a row open or not as `row` says; else a plain Error. */
  #table(method: string, row: boolean): Table {
    this.#open(method)
    const frame = this.#frames.at(-1) as Frame
    if ((frame.type === 'grid' || frame.type === 'flat') && frame.row === row) return frame
    return this.#outOfOrder(method, row ? 'an open table row and no open cell' : 'an open table and no open row')
  }

  /** The innermost frame (see #open), which must be of one of `types`; else a plain Error saying it needs `need`. */
  #innermost<T extends Frame['type']>(method: string, need: string, ...types: T[]): Extract<Frame, { type: T }> {
    this.#open(method)
    const frame = this.#frames.at(-1) as Frame
    if ((types as Frame['type'][]).includes(frame.type)) return frame as Extract<Frame, { type: T }>
    return this.#outOfOrder(method, need)
  }

  #outOfOrder(method: string, need: string): never {
    throw new Error(`${method}() was called out of order: it needs ${need}`)
  }

  /** What limits.maxOutputChars leaves after `before`: the room of a new TextBuffer (see the class). */
  #room(before: number): number {
    return Math.max(0, this.#maxChars - before)
  }

  /**
   * The size of the text known so far that the output must also hold for the next paragraph or table of `flow` to be
   * shown (see the class): at the story level nothing that is held; in a story-level box, what it holds (what comes
   * before); in a cell or a box in one, all the text known in the row or paragraph it ends up in, its own text, its
   * pending join and the boxes waiting in it included.
   */
  #known(flow: Flow): number {
    if (flow.type === 'story') return 0
    if (flow.type === 'box') return flow.before + flow.held.cost
    return flow.before + flow.content.text.length + flow.waitingSize + (flow.join?.text.length ?? 0)
  }

  /** Ends `flow`: adds its pending join, then places the text boxes whose anchor never came at its end. */
  #end(flow: Flow): void {
    this.#flush(flow)
    this.#place(flow, flow.waiting.length)
  }

  /** Adds the join `flow` holds, if any, as it is, and then the text boxes anchored to it. */
  #flush(flow: Flow): void {
    const join = flow.join
    if (join === undefined) return
    flow.join = undefined
    this.#emit(flow, join.kind, join.text.take())
    this.#release(flow)
  }

  /** Places the text boxes whose anchor has just been added in `flow`. */
  #release(flow: Flow): void {
    const n = flow.anchored
    flow.anchored = 0
    this.#place(flow, n)
  }

  /** Adds one paragraph to `flow`: a block, a paragraph a story-level box holds, or a line of a cell's text. */
  #emit(flow: Flow, kind: ParaKind, text: string): void {
    if (flow.type === 'story') this.#add(kind, text)
    else if (flow.type === 'box') this.#hold(flow, kind, text)
    else appendLine(flow.content, text)
  }

  /** Places the first `n` entries of flow.waiting in `flow`, in order. */
  #place(flow: Flow, n: number): void {
    if (n === 0) return
    if (flow.type === 'story' || flow.type === 'box') {
      const placed = flow.waiting.splice(0, n)
      for (const s of placed) {
        flow.waitingSize -= s.cost
        flow.waitingCount -= s.count
      }
      if (flow.type === 'box') this.#adopt(flow, placed)
      else
        for (const s of placed)
          for (let node = s.head; node !== undefined; node = node.next) this.#add(node.kind, node.text)
      return
    }
    for (const box of flow.waiting.splice(0, n)) {
      flow.waitingSize -= box.text.length
      appendLines(flow.content, box)
    }
  }

  /** Holds one paragraph in a story-level `box`, unless no output could show it or report its cut (see the class). */
  #hold(box: BoxFlow, kind: ParaKind, text: string): void {
    const before = box.before + box.held.cost
    if (before > this.#maxChars + BLOCK_SEPARATOR || box.beforeCount + box.held.count > this.#maxBlocks) return
    const buffer = new TextBuffer(this.#room(before), 'block')
    buffer.append(text)
    const length = buffer.length
    if (length === 0) return
    // Held until the anchor: detached so that it keeps no larger string alive (decision 26).
    push(box.held, kind, detach(buffer.take()), length + BLOCK_SEPARATOR)
  }

  /**
   * Appends what the boxes in `segments` hold, anchored to the paragraph `box` holds last, to `box`; then lets go,
   * from the end, of their paragraphs #hold would not have held after what comes before them.
   */
  #adopt(box: BoxFlow, segments: readonly Segment[]): void {
    const before = box.before + box.held.cost
    const beforeCount = box.beforeCount + box.held.count
    let cost = 0
    let count = 0
    for (const s of segments) {
      cost += s.cost
      count += s.count
      concat(box.held, s)
    }
    while (count > 0) {
      const tail = box.held.tail as Node
      if (before + cost - tail.cost <= this.#maxChars + BLOCK_SEPARATOR && beforeCount + count - 1 <= this.#maxBlocks)
        return
      pop(box.held)
      cost -= tail.cost
      count--
    }
  }

  /**
   * Writes a position of the open row of a flattened table: the text of a cell over `columns` positions (spanAt), or
   * none (`cell` null: covered or skipped). Positions without text are written only when one with text follows them
   * in the row (as tableLine drops trailing empty cells), and so are the rows without text between two with text. The
   * cell's text, a buffer of kind 'line', is taken in as its line without being read again (TextBuffer.absorbLine);
   * NESTED_SEPARATOR goes between two positions, whatever the table text format.
   */
  #position(table: FlatTable, cell: TextBuffer | null, columns: number): void {
    const span = spanAt(columns, table.columns, table.cursor)
    table.cursor += span
    // TextBuffer.length is 0 exactly when the text has no character normalizeText keeps: its line is ''.
    if (cell === null || cell.length === 0) {
      table.gap += span
      return
    }
    const out = table.text
    if (!table.written && table.lines > 0) appendRepeated(out, '\n', table.blank + 1)
    appendRepeated(out, NESTED_SEPARATOR, table.written ? table.gap + 1 : table.gap)
    out.absorbLine(cell)
    table.written = true
    table.gap = span - 1
  }

  /** Adds a paragraph of the story level as a block (see the class). */
  #add(kind: ParaKind, raw: string): void {
    const { part, repeats } = this.#story as Story
    const body = part === 'body'
    const level = body && kind.kind === 'heading' ? kind.level : undefined
    // A heading is one line (XP-21): its line breaks become a space, in its text and so in the path. A body heading's
    // text goes into the stack, a header or footer block's into the story's text: as the block has it.
    const text = kind.kind === 'heading' ? cellLine(raw) : repeats !== undefined ? normalizeText(raw) : raw
    if (text === '') return
    const stack = this.#headings
    // The heading's own path is what it keeps of the stack.
    if (level !== undefined) while (stack.length > 0 && (stack.at(-1) as Heading).level >= level) stack.pop()
    const result = this.#out.add(textBlock(kind, text, body ? stack.map((h) => h.text) : [], part))
    if (result === 'stopped') throw new StopReading()
    if (result === 'empty') return
    if (level !== undefined) stack.push({ level, text })
    repeats?.texts.push(text)
  }
}

/** The calls a story reader makes: WordprocBuilder, or the Recorder (src/xml/recorder.ts) of an altChunk (Task 16). */
export type WordprocSink = Pick<
  WordprocBuilder,
  | 'paragraph'
  | 'beginTable'
  | 'beginRow'
  | 'beginCell'
  | 'coveredCell'
  | 'skipCells'
  | 'endCell'
  | 'endRow'
  | 'endTable'
  | 'beginTextBox'
  | 'endTextBox'
>

/** The state every flow starts with. */
function flowState(): FlowState {
  return { join: undefined, anchored: 0, waitingSize: 0 }
}

/**
 * The kind of text the paragraphs of `flow` end up in: in a cell or a box in one, that of the cell's text ('cell' in a
 * table block, 'line' in a flattened table), else blocks.
 */
function textKind(flow: Flow): TextKind {
  return flow.type === 'cell' || flow.type === 'cell-box' ? flow.content.text.kind : 'block'
}

function segment(): Segment {
  return { head: undefined, tail: undefined, cost: 0, count: 0 }
}

function push(s: Segment, kind: ParaKind, text: string, cost: number): void {
  const node: Node = { kind, text, cost, prev: s.tail, next: undefined }
  if (s.tail === undefined) s.head = node
  else s.tail.next = node
  s.tail = node
  s.cost += cost
  s.count++
}

/** Moves the nodes of `t` to the end of `s`; `t` is not to be used again. */
function concat(s: Segment, t: Segment): void {
  if (t.head === undefined) return
  if (s.tail === undefined) s.head = t.head
  else {
    s.tail.next = t.head
    t.head.prev = s.tail
  }
  s.tail = t.tail
  s.cost += t.cost
  s.count += t.count
}

/** Removes the last node of `s`, which has one. */
function pop(s: Segment): void {
  const tail = s.tail as Node
  s.tail = tail.prev
  if (s.tail === undefined) s.head = undefined
  else s.tail.next = undefined
  s.cost -= tail.cost
  s.count--
}

function lines(max: number, kind: TextKind): Lines {
  return { text: new TextBuffer(max, kind), lines: false }
}

/** Appends one paragraph to `l`, after a '\n' when it is not the first. */
function appendLine(l: Lines, text: string): void {
  if (l.lines) l.text.append('\n')
  l.lines = true
  l.text.append(text)
}

/**
 * Appends the paragraph `text` holds to `l` as appendLine would append its text, without reading it again
 * (TextBuffer.absorb). `text` is not to be used again.
 */
function absorbParagraph(l: Lines, text: TextBuffer): void {
  if (l.lines) l.text.append('\n')
  l.lines = true
  l.text.absorb(text)
}

/**
 * Appends the paragraphs of `other` (a text box's) to `l` as appendLine would, one by one, unless their text has no
 * kept character (its output length is 0): then they add nothing. `other` is not to be used again.
 */
function appendLines(l: Lines, other: Lines): void {
  if (!other.lines || other.text.length === 0) return
  if (l.lines) l.text.append('\n')
  l.lines = true
  l.text.absorb(other.text)
}

/**
 * Appends `piece` `n` times to `buffer`, in batches, until no output can show the text (TextBuffer.full): a run of
 * empty positions is held as a count, however long, and only written when text follows it.
 */
function appendRepeated(buffer: TextBuffer, piece: string, n: number): void {
  for (let left = n; left > 0 && !buffer.full; left -= REPEAT_BATCH)
    buffer.append(piece.repeat(Math.min(left, REPEAT_BATCH)))
}

/** The block of a paragraph: the fixed keys of its kind, and a source of its own (blocks share no object). */
function textBlock(kind: ParaKind, text: string, path: string[], part: StoryPart): TextBlock {
  const source: Source = { format: 'docx', part }
  switch (kind.kind) {
    case 'heading':
      return { kind: 'heading', level: kind.level, text, path, source }
    case 'list-item':
      return { kind: 'list-item', level: kind.level, ordered: kind.ordered, text, path, source }
    case 'paragraph':
      return { kind: 'paragraph', text, path, source }
  }
}
