import type { Source } from '../../api/types'
import { type BuilderMark, type ResultBuilder, StopReading, type TextBlock } from '../../core/result'
import { normalizeText, TextBuffer } from '../../text/normalize'

// The shared output rules of the word-processing readers (roadmap §3.1; spec §7.1, §7.2, §8.3, §8.6). DOCX writes its
// story events here, as DOC, ODT and RTF will: this module knows blocks, paths, joins and repeats, never XML.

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

/** The paragraphs held to be joined (ParaFlags.joinNext): the kind of the first one, and their text so far. */
interface Join {
  readonly kind: ParaKind
  /** Bounded by limits.maxOutputChars: a join no output can show is not held whole (see TextBuffer). */
  readonly text: TextBuffer
}

/**
 * Where paragraphs go: the story level (Task 7 adds table cells and text boxes). Each container joins its own
 * paragraphs, so a join never runs into or out of another container.
 */
interface Container {
  join: Join | undefined
}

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
 * Turns the paragraphs of a word-processing document into blocks, story by story (roadmap §3.1):
 *
 * - Each block's source is `{ format: 'docx', part }`, part being its story. ResultBuilder normalizes its text and caps
 *   its path elements (200 characters, '…').
 * - Body blocks get the heading stack as path, the block itself left out; the other stories get []. Only a body
 *   heading changes the stack: one of level N keeps the levels below N, then goes on top. A heading whose normalized
 *   text is empty adds no block and leaves the stack alone. In the other stories a heading stays a heading.
 * - A paragraph with `joinNext` is held, and the next paragraph of its container is appended to it with no separator;
 *   the joined block has the first paragraph's kind. A join still held when the story ends is added as it is.
 * - `hidden` counts one hidden paragraph for each paragraph() call, empty or joined (spec §8.6: one per Word paragraph).
 * - A header or footer story whose text (its normalized block texts joined with '\n\n') equals that of an earlier kept
 *   story of the same part is taken back (ResultBuilder.mark/rollback), its hidden counts included. An empty story is
 *   never taken back: it adds no block, and its hidden counts stay.
 *
 * Once the output stops, every call that adds a block throws StopReading; the reader does not catch it. A call made
 * outside a story, or beginStory() inside one, throws a plain Error (a programming error).
 */
export class WordprocBuilder {
  readonly #out: ResultBuilder
  /** limits.maxOutputChars: the bound on the text a join holds. */
  readonly #maxChars: number
  #story: Story | undefined = undefined
  /** The open containers, the story level first; empty outside a story. */
  readonly #containers: Container[] = []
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
    if (this.#story !== undefined)
      throw new Error('beginStory() was called while a story is open: call endStory() first')
    const seen = part === 'header' ? this.#headers : part === 'footer' ? this.#footers : undefined
    const repeats = seen === undefined ? undefined : { mark: this.#out.mark(), texts: [], seen }
    this.#story = { part, repeats }
    this.#containers.push({ join: undefined })
  }

  /**
   * Ends the story. A header or footer story whose text equals an earlier header/footer story of the same part is
   * taken back (ResultBuilder.mark/rollback).
   */
  endStory(): void {
    const { repeats } = this.#open('endStory')
    this.#flush(this.#containers[0] as Container)
    this.#containers.length = 0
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
    this.#open('paragraph')
    if (flags?.hidden === true) this.#out.countHidden('paragraphs', 1)
    const container = this.#containers.at(-1) as Container
    const join = container.join
    if (join !== undefined) {
      join.text.append(text)
      if (flags?.joinNext !== true) this.#flush(container)
    } else if (flags?.joinNext === true) {
      const held = new TextBuffer(this.#maxChars, 'block')
      held.append(text)
      container.join = { kind, text: held }
    } else {
      this.#add(kind, text)
    }
  }

  /**
   * `columns`: the grid's column count when known (DOCX tblGrid, DOC itcMac, ODF table-column, RTF cellx). A span is
   * capped to it. A table inside a cell is flattened into the cell text (rows '\n', cells ' | ').
   */
  beginTable(_columns?: number): void {
    throw new Error('not implemented')
  }

  beginRow(): void {
    throw new Error('not implemented')
  }

  /** `columns` defaults to 1. */
  beginCell(_columns?: number): void {
    throw new Error('not implemented')
  }

  /** A continuation of a vertical or horizontal merge: null over `columns`. */
  coveredCell(_columns?: number): void {
    throw new Error('not implemented')
  }

  /** Empty grid positions before or after a row (gridBefore/gridAfter, ODF/RTF gaps). */
  skipCells(_columns: number): void {
    throw new Error('not implemented')
  }

  endCell(): void {
    throw new Error('not implemented')
  }

  endRow(): void {
    throw new Error('not implemented')
  }

  endTable(): void {
    throw new Error('not implemented')
  }

  beginTextBox(): void {
    throw new Error('not implemented')
  }

  endTextBox(): void {
    throw new Error('not implemented')
  }

  /** The open story; throws a plain Error naming `method` outside one. */
  #open(method: string): Story {
    if (this.#story === undefined) throw new Error(`${method}() needs an open story: call beginStory() first`)
    return this.#story
  }

  /** Adds the join `container` holds, if any, as it is. */
  #flush(container: Container): void {
    const join = container.join
    if (join === undefined) return
    container.join = undefined
    this.#add(join.kind, join.text.take())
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
