import type { Cell, Source } from '../../api/types'
import { type BuilderMark, type ResultBuilder, StopReading, type TextBlock } from '../../core/result'
import { detach } from '../../core/strings'
import { normalizeText, TextBuffer, type TextKind, tableLine } from '../../text/normalize'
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

/** The paragraphs held to be joined (ParaFlags.joinNext): the kind of the first one, and their text so far. */
interface Join {
  readonly kind: ParaKind
  /** Bounded by limits.maxOutputChars: a join no output can show is not held whole (see TextBuffer). */
  readonly text: TextBuffer
}

/** A paragraph of a text box, held until its place is known (see the class). */
interface Item {
  readonly kind: ParaKind
  /** Bounded by limits.maxOutputChars (TextBuffer) and detached. */
  readonly text: string
  /** Its output length (TextBuffer.length): what it counts for in `held`. */
  readonly length: number
}

/** What every place paragraphs go to has: the story level, a table cell or a text box. */
interface FlowState {
  /** Each flow joins its own paragraphs, so a join never runs into or out of another flow. */
  join: Join | undefined
  /**
   * The paragraphs of the text boxes that ended in this flow, in order, waiting for their place: right after the next
   * paragraph of this flow (their anchor) has been added, with its join if it has one; in a cell, at the end of the
   * cell. The first `anchored` of them have seen their anchor and wait for its join.
   */
  readonly waiting: Item[]
  anchored: number
  /** The total length of `waiting`. */
  waitingLength: number
}

/** The story level: its paragraphs are blocks. */
interface StoryFlow extends FlowState {
  readonly type: 'story'
  /** The total length of the paragraphs held for this flow by text boxes: in boxes, or waiting here. */
  held: number
}

/** A table cell: its paragraphs make its text, joined with '\n'. */
interface CellFlow extends FlowState {
  readonly type: 'cell'
  /** The grid positions the cell spans (beginCell's `columns`). */
  readonly columns: number
  /** Bounded by limits.maxOutputChars (TextBuffer 'cell'). */
  readonly text: TextBuffer
  /** Whether a paragraph has been appended to `text`. */
  paragraphs: boolean
  /** As StoryFlow.held. */
  held: number
}

/** A text box: its paragraphs are held, then placed in `dest` after its anchor. */
interface BoxFlow extends FlowState {
  readonly type: 'box'
  /** Where its text ends up: the story level, or the cell it is in (through any boxes around it). */
  readonly dest: StoryFlow | CellFlow
  readonly items: Item[]
  /** The total length of `items`. */
  length: number
}

type Flow = StoryFlow | CellFlow | BoxFlow

/** A table at the story level: a table block. */
interface GridTable {
  readonly type: 'grid'
  readonly grid: TableGrid
  /** Whether a row is open. */
  row: boolean
}

/**
 * A table inside a cell or a text box: no grid is kept; each row becomes its line as it ends. Its text is the text its
 * table block would have: the lines of its rows (positions without text are '', see tableLine), '\n' between rows,
 * without the empty lines at its ends.
 */
interface FlatTable {
  readonly type: 'flat'
  /** knownColumns of beginTable's `columns`: spans are capped to it as in TableGrid (spanAt). */
  readonly columns: number | undefined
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

/** What a header or footer story needs to be taken back when it repeats (see endStory). */
interface Repeats {
  /** Where the story starts in the output. */
  readonly mark: BuilderMark
  /** The normalized texts of the blocks the story added, in order. */
  readonly texts: string[]
  /** The texts of the earlier stories of the same part that were kept. */
  readonly seen: Set<string>
}

interface Story {
  readonly part: StoryPart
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
 *   heading.
 * - Paragraphs go to the innermost open story level, cell or text box (a flow). A paragraph with `joinNext` is held,
 *   and the next paragraph of its flow is appended to it with no separator; the joined paragraph has the first one's
 *   kind. A pending join is added as it is when its story, cell or text box ends, and when a table starts in its flow.
 * - `hidden` counts one hidden paragraph for each paragraph() call, empty or joined (spec §8.6: one per Word paragraph).
 * - A table at the story level is a table block (TableGrid, ResultBuilder.addTable); one without text adds nothing. A
 *   cell's text is its paragraphs joined with '\n' (headings and list items as plain text). A table in a cell or a
 *   text box is flattened into one paragraph of that flow: the text its table block would have (see FlatTable); one
 *   without text adds nothing.
 * - A text box's paragraphs are held. At the story level, and in a text box, they are placed right after the next
 *   paragraph of the flow the box is in (its anchor, even one with no text), or after that paragraph's join when it
 *   has one; so nested boxes each follow their own anchor. Boxes whose anchor never comes are placed at the end of
 *   their story or box. In a cell they are appended to the cell text when the cell ends. A heading from a box changes
 *   the stack when it is added. What boxes hold for one story level or cell is bounded by limits.maxOutputChars: a
 *   paragraph is not held when the paragraphs held that come before it (all but those waiting in its own box, which
 *   come after it) are already longer, as no output could show it. At the story level a paragraph with no text is
 *   not held, as it adds nothing; in a cell it is a line.
 * - A header or footer story whose text (its normalized block texts, tables included, joined with '\n\n') equals that
 *   of an earlier kept story of the same part is taken back (ResultBuilder.mark/rollback), its hidden counts included.
 *   An empty story is never taken back: it adds no block, and its hidden counts stay.
 *
 * Once the output has stopped, every call throws StopReading; the reader does not catch it. A call made outside a
 * story, beginStory() inside one, or a table or text box call out of order (a row outside a table, endCell() with no
 * open cell, a paragraph in a table outside its cells, endStory() inside a table or box...) throws a plain Error (a
 * programming error).
 */
export class WordprocBuilder {
  readonly #out: ResultBuilder
  /** limits.maxOutputChars: the bound on the text a join, a cell or a text box holds. */
  readonly #maxChars: number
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
  }

  /** Starts a story. Body blocks get the heading stack as path; the other stories get []. */
  beginStory(part: StoryPart): void {
    if (this.#out.stopped) throw new StopReading()
    if (this.#story !== undefined)
      throw new Error('beginStory() was called while a story is open: call endStory() first')
    const seen = part === 'header' ? this.#headers : part === 'footer' ? this.#footers : undefined
    const repeats = seen === undefined ? undefined : { mark: this.#out.mark(), texts: [], seen }
    this.#story = { part, repeats }
    this.#frames.push({ type: 'story', held: 0, ...flowState() })
  }

  /**
   * Ends the story. A header or footer story whose text equals an earlier header/footer story of the same part is
   * taken back (ResultBuilder.mark/rollback).
   */
  endStory(): void {
    const { repeats } = this.#open('endStory')
    if (this.#frames.length !== 1) this.#outOfOrder('endStory', 'every table and text box of the story closed')
    this.#end(this.#frames[0] as StoryFlow)
    this.#frames.length = 0
    this.#story = undefined
    if (repeats === undefined || repeats.texts.length === 0) return
    // Normalized texts are flat strings that own their memory, and so is their join: nothing to detach.
    const text = repeats.texts.join('\n\n')
    if (repeats.seen.has(text)) this.#out.rollback(repeats.mark)
    else repeats.seen.add(text)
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
      join.text.append(text)
      if (flags?.joinNext !== true) this.#flush(flow)
    } else if (flags?.joinNext === true) {
      const held = new TextBuffer(this.#maxChars, textKind(flow))
      held.append(text)
      flow.join = { kind, text: held }
    } else {
      this.#emit(flow, kind, text)
      this.#release(flow)
    }
  }

  /**
   * `columns`: the grid's column count when known (DOCX tblGrid, DOC itcMac, ODF table-column, RTF cellx). A span is
   * capped to it. A table inside a cell is flattened into the cell text (rows '\n', cells ' | ').
   */
  beginTable(columns?: number): void {
    const flow = this.#flow('beginTable')
    this.#flush(flow)
    if (flow.type === 'story') {
      this.#frames.push({ type: 'grid', grid: new TableGrid(columns, this.#out.limits.maxCells), row: false })
      return
    }
    this.#frames.push({
      type: 'flat',
      columns: knownColumns(columns),
      text: new TextBuffer(this.#maxChars, textKind(flow)),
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
    this.#table('beginCell', true)
    this.#frames.push({
      type: 'cell',
      columns: columns ?? 1,
      text: new TextBuffer(this.#maxChars, 'cell'),
      paragraphs: false,
      held: 0,
      ...flowState(),
    })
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
    const cell = this.#innermost('endCell', 'cell')
    this.#end(cell)
    this.#frames.pop()
    const table = this.#frames.at(-1) as Table
    const text = cell.text.take()
    if (table.type === 'grid') table.grid.cell(text, cell.columns)
    else this.#position(table, text, cell.columns)
  }

  endRow(): void {
    const table = this.#table('endRow', true)
    table.row = false
    if (table.type === 'grid') table.grid.endRow()
    else if (table.written) {
      table.lines++
      table.blank = 0
    } else if (table.lines > 0) {
      table.blank++
    }
  }

  endTable(): void {
    const table = this.#table('endTable', false)
    this.#frames.pop()
    if (table.type === 'flat') {
      // TextBuffer.length is 0 exactly when the text has no character normalizeText keeps.
      if (table.text.length > 0) this.#emit(this.#frames.at(-1) as Flow, PARAGRAPH, table.text.take())
      return
    }
    const { part, repeats } = this.#story as Story
    const rows = table.grid.rows()
    const path = part === 'body' ? this.#headings.map((h) => h.text) : []
    const result = this.#out.addTable({ rows, path, source: { format: 'docx', part } })
    if (result === 'stopped') throw new StopReading()
    if (result === 'added') repeats?.texts.push(tableText(rows))
  }

  beginTextBox(): void {
    const flow = this.#flow('beginTextBox')
    const dest = flow.type === 'box' ? flow.dest : flow
    this.#frames.push({ type: 'box', dest, items: [], length: 0, ...flowState() })
  }

  endTextBox(): void {
    const box = this.#innermost('endTextBox', 'box')
    this.#end(box)
    this.#frames.pop()
    const flow = this.#frames.at(-1) as Flow
    for (const item of box.items) flow.waiting.push(item)
    flow.waitingLength += box.length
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

  /** The innermost frame (see #open), which must be a cell or a text box as `type` says; else a plain Error. */
  #innermost<T extends 'cell' | 'box'>(method: string, type: T): Extract<Frame, { type: T }> {
    this.#open(method)
    const frame = this.#frames.at(-1) as Frame
    if (frame.type === type) return frame as Extract<Frame, { type: T }>
    return this.#outOfOrder(method, type === 'cell' ? 'an open cell' : 'an open text box')
  }

  #outOfOrder(method: string, need: string): never {
    throw new Error(`${method}() was called out of order: it needs ${need}`)
  }

  /** Ends `flow`: adds its pending join, then places the text boxes whose anchor never came at its end. */
  #end(flow: Flow): void {
    this.#flush(flow)
    this.#place(flow, flow.waiting.splice(0))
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
    if (n === 0) return
    flow.anchored = 0
    this.#place(flow, flow.waiting.splice(0, n))
  }

  /** Adds one paragraph to `flow`: a block, a line of the cell text, or a paragraph a text box holds. */
  #emit(flow: Flow, kind: ParaKind, text: string): void {
    if (flow.type === 'story') this.#add(kind, text)
    else if (flow.type === 'cell') this.#append(flow, text)
    else this.#hold(flow, kind, text)
  }

  /** Places `items`, just taken from flow.waiting (still counted in waitingLength), in `flow`, in order. */
  #place(flow: Flow, items: readonly Item[]): void {
    for (const item of items) {
      if (flow.type === 'box') {
        // As #hold: what comes after this paragraph is the rest of `waiting`; it is let go when what comes before it
        // is already too long (an anchor held after it can push it out).
        const dest = flow.dest
        if (dest.held - flow.waitingLength > this.#maxChars) {
          dest.held -= item.length
        } else {
          flow.items.push(item)
          flow.length += item.length
        }
        flow.waitingLength -= item.length
      } else {
        flow.waitingLength -= item.length
        flow.held -= item.length
        if (flow.type === 'story') this.#add(item.kind, item.text)
        else this.#append(flow, item.text)
      }
    }
  }

  /** Appends one paragraph to the text of `cell`, after a '\n' when it is not the first. */
  #append(cell: CellFlow, text: string): void {
    if (cell.paragraphs) cell.text.append('\n')
    cell.paragraphs = true
    cell.text.append(text)
  }

  /** Holds one paragraph in `box` (see the class for the bound). */
  #hold(box: BoxFlow, kind: ParaKind, text: string): void {
    const dest = box.dest
    // Everything held for `dest` comes before this paragraph, except what waits in this box for its next anchor.
    if (dest.held - box.waitingLength > this.#maxChars) return
    const buffer = new TextBuffer(this.#maxChars, textKind(box))
    buffer.append(text)
    const length = buffer.length
    if (length === 0 && dest.type === 'story') return
    // Held until the anchor: detached so that it keeps no larger string alive (decision 26).
    box.items.push({ kind, text: detach(buffer.take()), length })
    box.length += length
    dest.held += length
  }

  /**
   * Writes a position of the open row of a flattened table: the text of a cell over `columns` positions (spanAt), or
   * none (`text` null: covered or skipped). Positions without text are written only when one with text follows them
   * in the row (tableLine drops trailing empty cells), and so are the rows without text between two with text.
   */
  #position(table: FlatTable, text: string | null, columns: number): void {
    const span = spanAt(columns, table.columns, table.cursor)
    table.cursor += span
    const line = text === null ? '' : tableLine([text])
    if (line === '') {
      table.gap += span
      return
    }
    const out = table.text
    if (!table.written && table.lines > 0) appendRepeated(out, '\n', table.blank + 1)
    appendRepeated(out, ' | ', table.written ? table.gap + 1 : table.gap)
    out.append(line)
    table.written = true
    table.gap = span - 1
  }

  /** Adds a paragraph of the story level as a block (see the class). */
  #add(kind: ParaKind, raw: string): void {
    const { part, repeats } = this.#story as Story
    const body = part === 'body'
    const level = body && kind.kind === 'heading' ? kind.level : undefined
    // A body heading's text goes into the stack, a header or footer block's into the story's text: as the block has it.
    const text = level !== undefined || repeats !== undefined ? normalizeText(raw) : raw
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
  return { join: undefined, waiting: [], anchored: 0, waitingLength: 0 }
}

/** The kind of text the paragraphs of `flow` end up in: a cell's text inside a cell, else blocks. */
function textKind(flow: Flow): TextKind {
  const dest = flow.type === 'box' ? flow.dest : flow
  return dest.type === 'cell' ? 'cell' : 'block'
}

/**
 * Appends `piece` `n` times to `buffer`, in batches, until no output can show the text (TextBuffer.full): a run of
 * empty positions is held as a count, however long, and only written when text follows it.
 */
function appendRepeated(buffer: TextBuffer, piece: string, n: number): void {
  for (let left = n; left > 0 && !buffer.full; left -= REPEAT_BATCH)
    buffer.append(piece.repeat(Math.min(left, REPEAT_BATCH)))
}

/**
 * The text of the table block ResultBuilder.addTable makes of `rows` (all of them added): the lines of its rows
 * (tableLine, null as ''), '\n' between them, without the empty lines at its ends.
 */
function tableText(rows: readonly Cell[][]): string {
  const lines = rows.map((row) => tableLine(row.map((cell) => (cell === null ? '' : String(cell)))))
  let first = 0
  let end = lines.length
  while (first < end && lines[first] === '') first++
  while (end > first && lines[end - 1] === '') end--
  return lines.slice(first, end).join('\n')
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
