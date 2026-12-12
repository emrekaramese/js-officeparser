import { hasText, TextBuffer } from '../../text/normalize'
import { NS } from '../../xml/namespaces'
import { unexpectedRoot, type XmlAttrs, type XmlHandler, type XmlName } from '../../xml/parse'
import { isOn } from '../../xml/xsd'
import type { ParaFlags, ParaKind, WordprocSink } from '../wordproc/builder'
import { checkBoxText, FieldStack } from './fields'
import type { ListKind, Numbering } from './numbering'
import {
  integer,
  NO_TOGGLES,
  numberingLevel,
  outlineLevel,
  readToggle,
  type StyleSheet,
  type ToggleState,
} from './styles'
import { symbolChar } from './sym'

/** What a StoryReader needs to know about the story part it reads. */
export interface StoryEnv {
  /** The part's name, for its errors. */
  readonly part: string
  /** The local name of the part's root element, in the `w` namespace. */
  readonly root: 'document' | 'hdr' | 'ftr' | 'footnotes' | 'endnotes' | 'comments'
  /** limits.maxOutputChars: what a paragraph's text holds is bounded by it (TextBuffer). */
  readonly maxChars: number
  /** limits.maxXmlDepth: the most fields open at once (FieldStack). */
  readonly maxDepth: number
  /** The document's styles: they decide which paragraphs are headings, and give paragraphs their numbering. */
  readonly styles: StyleSheet
  /** The document's numbering definitions: they decide which paragraphs are list items. */
  readonly numbering: Numbering
  /** include.hidden: whether hidden text is written (it is counted either way). */
  readonly includeHidden: boolean
}

/** What a `w:rPr` gives the hidden-text decision so far: its toggles (readToggle) and its first `w:rStyle@w:val`. */
interface RunFormat extends ToggleState {
  rStyle: string | undefined
}

/** An open `w:r` of a paragraph: its depth, and what its own `w:rPr` gives so far. */
interface OpenRun extends RunFormat {
  readonly depth: number
}

/** An open `w:p`: its depth, and the properties of its own `w:pPr` read so far. */
interface OpenParagraph {
  readonly depth: number
  /** Whether it is in the content of a content control whose text is not read (see #quietDepth): it is not written. */
  readonly quiet: boolean
  /** The first `w:pStyle@w:val`. */
  pStyle: string | undefined
  /** The first valid `w:outlineLvl@w:val` (see outlineLevel). */
  outline: number | undefined
  /** The first `w:numPr/w:numId@w:val`. */
  numId: string | undefined
  /** The first `w:numPr/w:ilvl@w:val` (see numberingLevel). */
  ilvl: number | undefined
  /** The toggles of its mark (`w:pPr/w:rPr`; readToggle). */
  readonly mark: ToggleState
  /** Whether its mark is deleted: its `w:pPr/w:rPr` has a `w:del` or a `w:moveFrom`. */
  deleted: boolean
  /** The first `w:framePr@w:dropCap`. */
  dropCap: string | undefined
  /** Whether hidden text that has a character the output keeps (hasText) was written to it, or would have been. */
  hidden: boolean
}

/**
 * Where a content control is (see StoryReader.#context): in a paragraph (`inline`), where blocks go (`block`: the
 * story or a cell), or in a table outside its cells (`row`: around rows or cells).
 */
type ControlPlace = 'inline' | 'block' | 'row'

/** An open `w:sdt` (a content control; DOCX-25, DOCX-26): its depth, and what its own `w:sdtPr` gives so far. */
interface OpenControl {
  readonly depth: number
  readonly place: ControlPlace
  /** The first `w:showingPlcHdr` (isOn): its content is placeholder text. */
  placeholder: boolean | undefined
  /** Whether it has a `w14:checkbox`. */
  checkbox: boolean
  /** The first `w14:checked@w14:val` of its `w14:checkbox`s (isOn); none: unchecked. */
  checked: boolean | undefined
  /** What the `w:rPr` of its own `w:sdtPr` gives (see readFormat). */
  readonly format: RunFormat
  /**
   * Whether the last `w:r` that ended in its content, when that content is quiet, was hidden (StyleSheet.runHidden,
   * with that run's paragraph); undefined when none did.
   */
  content: boolean | undefined
  /** A `row` checkbox: whether the first cell read in its content has been given its state (see #beginCell). */
  placed: boolean
}

/**
 * Where the reading of an open `w:tr` or `w:tc` is: before its first content element (`open`: its own properties are
 * read), read (its events are written), or not read (`skipped`: a deleted row, a covered cell; its content is skipped).
 */
type Phase = 'open' | 'read' | 'skipped'

/** An open `w:tbl` (DOCX-06, DOCX-07): its depth, its columns and its open row. */
interface OpenTable {
  readonly depth: number
  /** The number of `w:gridCol` children of its own first `w:tblGrid`. */
  columns: number
  /** Whether its own first `w:tblGrid` has started. */
  grid: boolean
  /** Whether sink.beginTable has been called: at its first row read. */
  begun: boolean
  /** Its open `w:tr`; undefined when none. */
  row: OpenRow | undefined
}

/** An open `w:tr` of a table: its depth, what its own `w:trPr` gives so far, and its open cell. */
interface OpenRow {
  readonly depth: number
  phase: Phase
  /** The first `w:gridBefore@w:val` and the first `w:gridAfter@w:val` (see gridCount). */
  before: string | undefined
  after: string | undefined
  /** Whether its own `w:trPr` has a `w:del` (an EXCLUDED subtree: start() sees it). */
  deleted: boolean
  /** Its open `w:tc`; undefined when none. */
  cell: OpenCell | undefined
}

/** An open `w:tc` of a row: its depth, and what its own `w:tcPr` gives so far. */
interface OpenCell {
  readonly depth: number
  phase: Phase
  /** The first `w:gridSpan@w:val` (see gridCount). */
  span: string | undefined
  /** Whether its first `w:vMerge`, and its first `w:hMerge`, make it covered (see covers); undefined: none. */
  vMerge: boolean | undefined
  hMerge: boolean | undefined
  /** Whether its own `w:tcPr` has a `w:cellDel`: a tracked-deleted cell, not read and taking no position. */
  deleted: boolean
  /** The `row` checkbox whose state is its text (see #beginCell); undefined when none. */
  glyph: OpenControl | undefined
}

/**
 * What the innermost open element the reader tracks is (see StoryReader.#context): a paragraph, a table outside its
 * rows, a row outside its cells, a cell, or none of them (`flow`: the story). A cell's content is read where blocks go,
 * as the story's.
 */
type Context = 'flow' | 'paragraph' | 'table' | 'row' | 'cell'

/**
 * The property containers whose content is read: the own `w:pPr` of the innermost open `w:p` (`paragraph`), the own
 * `w:rPr` of the innermost open `w:r` (`run`), the own `w:sdtPr` of the innermost open `w:sdt` (`control`), a
 * `w:fldChar` that begins a field (`field`: its `w:ffData`), the own first `w:tblGrid` of the innermost open `w:tbl`
 * (`grid`), and the own `w:trPr` of its open row (`row`) and the own `w:tcPr` of that row's open cell (`cell`) before
 * their first content element.
 */
type ReadProperties = 'paragraph' | 'run' | 'control' | 'field' | 'grid' | 'row' | 'cell'

/**
 * The child of a read property container whose own children are read too: the `w:numPr` (`numbering`) and the
 * `w:rPr` (`mark`) of a paragraph's `w:pPr`, the `w14:checkbox` (`checkbox`) and the `w:rPr` (`glyph`) of a
 * control's `w:sdtPr`, the `w:ffData` of a field (`form`).
 */
type InnerProperties = 'numbering' | 'mark' | 'checkbox' | 'glyph' | 'form'

/** Where the reading of the first `w:checkBox` or the first `w:ddList` of a field's `w:ffData` is. */
type FormPhase = 'unread' | 'open' | 'read'

/** What the `w:ffData` of a field gives it (DOCX-26), read as it goes. */
interface FormData {
  box: FormPhase
  /** The first `w:checked@w:val` and the first `w:default@w:val` of the first `w:checkBox` (isOn). */
  checked: boolean | undefined
  fallback: boolean | undefined
  list: FormPhase
  /** The first integer `w:result@w:val` and `w:default@w:val` of the first `w:ddList`, before its first entry. */
  result: number | undefined
  initial: number | undefined
  /** The selected index, fixed at the first `w:listEntry`: `result`, else `initial`, else 0. */
  index: number | undefined
  /** The number of `w:listEntry` read. */
  entries: number
  /** The selected entry, as a block holds it (see StoryReader.#held). */
  entry: string | undefined
}

const PARAGRAPH: ParaKind = { kind: 'paragraph' }

/** The `w:framePr@w:dropCap` values of a drop cap, as written (ST_DropCap): it joins the next paragraph (DOCX-31). */
const DROP_CAPS: ReadonlySet<string> = new Set(['drop', 'margin'])

/**
 * Subtrees whose content is never read, their properties included: deleted and moved-from content, field
 * instructions, ruby readings and the old properties of tracked changes (spec §8.3).
 */
const EXCLUDED: ReadonlySet<string> = new Set([
  'del',
  'moveFrom',
  'instrText',
  'delInstrText',
  'rt',
  'pPrChange',
  'rPrChange',
  'tblPrChange',
  'trPrChange',
  'tcPrChange',
  'sectPrChange',
  'tblGridChange',
  'numberingChange',
])

/** The children of a paragraph mark (`w:pPr/w:rPr`) that delete it; both are EXCLUDED subtrees. */
const DELETED_MARK: ReadonlySet<string> = new Set(['del', 'moveFrom'])

/**
 * The zero-width markers of the `w` namespace (EG_RangeMarkupElements, `w:proofErr`, `w:permStart`, `w:permEnd`): they
 * mark a place and hold nothing, so they decide neither a row nor a cell (producers write them before the properties).
 */
const MARKERS: ReadonlySet<string> = new Set([
  'bookmarkStart',
  'bookmarkEnd',
  'commentRangeStart',
  'commentRangeEnd',
  'moveFromRangeStart',
  'moveFromRangeEnd',
  'moveToRangeStart',
  'moveToRangeEnd',
  'customXmlInsRangeStart',
  'customXmlInsRangeEnd',
  'customXmlDelRangeStart',
  'customXmlDelRangeEnd',
  'customXmlMoveFromRangeStart',
  'customXmlMoveFromRangeEnd',
  'customXmlMoveToRangeStart',
  'customXmlMoveToRangeEnd',
  'permStart',
  'permEnd',
  'proofErr',
])

/** Property containers: they give no text; only the properties named for them are read inside. */
const PROPERTIES: ReadonlySet<string> = new Set([
  'pPr',
  'rPr',
  'tblPr',
  'tblPrEx',
  'trPr',
  'tcPr',
  'sectPr',
  'tblGrid',
  'rubyPr',
  'sdtPr',
  'sdtEndPr',
])

/** The text of the run content elements that stand for a character (spec §8.1, §8.3); `w:sym` is read apart. */
const CHARACTERS: ReadonlyMap<string, string> = new Map([
  ['tab', '\t'],
  ['ptab', '\t'],
  ['br', '\n'],
  ['cr', '\n'],
  ['noBreakHyphen', '-'],
])

/**
 * Reads one story part of a Word document (spec §8.3) and writes its paragraphs to `sink`, in a single pass over the
 * part's events: it knows the XML of a story, not blocks, paths or tables (WordprocBuilder's).
 *
 * - The root element must be `w:<env.root>`; any other throws CORRUPT (unexpectedRoot). Of a `w:document`, only the
 *   content of `w:body` is read; the content of the other roots is not read yet (headers, notes and comments come
 *   with Task 15).
 * - Each `w:p` is a paragraph, written when it ends (`sink.paragraph`): a heading when `env.styles.headingLevel`
 *   gives its `w:pStyle` and `w:outlineLvl` a level (of each, the first one in the paragraph's own `w:pPr` that has
 *   a valid value); else a list item when `env.numbering.listKind` gives it a kind (see #listKind: the first
 *   `w:numId` and `w:ilvl` with a value in its own `w:pPr/w:numPr`); else a plain paragraph. A heading is never a
 *   list item (DOCX-13) and the numbers themselves are not written (DOCX-14). Its text comes only from `w:t`
 *   (whatever its `xml:space`), and from the run content that stands for a character: `w:tab` and `w:ptab` give a
 *   tab, `w:br` (of any type) and `w:cr` a line break, `w:noBreakHyphen` a hyphen, `w:sym` its character
 *   (symbolChar); `w:softHyphen`, `w:lastRenderedPageBreak` and the white space between elements give nothing.
 *   Nothing outside a paragraph gives text.
 * - Tables (DOCX-06, DOCX-07, spec §7.1): a `w:tbl` where blocks go (the story, a cell) or in a paragraph is a table:
 *   sink.beginTable at its first row read, with the number of `w:gridCol` children of its own first `w:tblGrid`
 *   (undefined when none), and sink.endTable at its end when it began. A `w:tr` of it is a row: not read, content
 *   included, when its own `w:trPr` has a `w:del`; else sink.beginRow, sink.skipCells over its `w:gridBefore`, its
 *   cells, sink.skipCells over its `w:gridAfter`, sink.endRow. A `w:tc` of a row read is not read either, and takes
 *   no position, when its own `w:tcPr` has a `w:cellDel` (a tracked-deleted cell; spec §8.3 reads the accepted view);
 *   else it is a cell over its `w:gridSpan` positions: covered (sink.coveredCell; its content is not read) when its
 *   first `w:vMerge` or its first `w:hMerge` has no `w:val` or `continue`, as written; else sink.beginCell, its
 *   content where blocks go, sink.endCell. A row and a cell are decided at their first content element (an element
 *   that is neither a property container nor a zero-width marker, see MARKERS), else at their end: only their own
 *   properties before it count, of each the first with a value (gridCount: not a finite integer
 *   is 1 for a span, 0 for a skip; a skip below 1 is not written). Between a table and its rows, and a row and its
 *   cells, `w:sdt`, `w:sdtContent`, `w:customXml` and unknown elements are read through, a stray `w:tr` or `w:tc` too;
 *   a `w:p` or `w:tbl` there is not read, as it would be outside the cells. Rows and cells in content controls whose
 *   text is not read are written all the same, without their text.
 * - Complex fields (DOCX-03, DOCX-26): the `w:fldChar`s of a paragraph (`w:fldCharType` exactly `begin`, `separate`
 *   or `end`) open, separate and close fields on a FieldStack, which spans paragraphs and is emptied at the end of the
 *   story; the text of a paragraph's `w:instrText`s is the instruction of the innermost open field, never text. Text
 *   (every event above, and what follows) is written only where FieldStack.visible: the results of the outermost
 *   fields, not their instructions nor the cached values of the fields nested in those. The content of a `w:fldChar`
 *   gives no text; of a begin, the `w:ffData` gives its form field the state of its first `w:checkBox` (its first
 *   `w:checked`, else its first `w:default`, else unchecked) and the selected entry of its first `w:ddList` (the
 *   index of its first integer `w:result`, else of its first integer `w:default`, else 0, each read only before the
 *   first `w:listEntry`; an index out of range selects ''). The text a field's end gives (FieldStack.end) is written
 *   where the field was, when visible there.
 * - Content controls (DOCX-25, DOCX-26): a `w:sdt` is read through, unless its own `w:sdtPr` has a `w:showingPlcHdr`
 *   that is on (isOn) or a `w14:checkbox`: then the text of its `w:sdtContent` is not written, nor the paragraphs
 *   that start in it, though its structure is read (the fields in it still open and close; its tables keep their rows
 *   and cells). A checkbox writes its state instead (`☒` when its first `w14:checked` is on, else `☐`), where text
 *   would be written: at its end, into the paragraph's text when it is inline (ControlPlace), as a plain paragraph of
 *   its own as a block; around rows or cells, as the text of the first cell read in it (a plain paragraph of that
 *   cell, at its end; when no cell is read, nowhere).
 * - Hidden text (DOCX-27…DOCX-31, spec §8.6): text is hidden when StyleSheet.runHidden says so for the innermost open
 *   `w:r` of its paragraph (the first `w:vanish`, `w:specVanish` and `w:rStyle` of its own `w:rPr`) and the
 *   paragraph's `w:pStyle`; text outside a run is decided as a run without properties. A checkbox's state is hidden
 *   as the last `w:r` that ended in its content was, else as a run whose own properties are the `w:rPr` of the
 *   control's `w:sdtPr` (see #glyphHidden; a block checkbox is a paragraph of its own). Hidden text is written only
 *   with `env.includeHidden`; either way, a paragraph to which hidden text that the output would keep (hasText) is
 *   written, or would be, is passed with `hidden` (once, however many runs). What is not written anyway (see above:
 *   instructions, cached values of nested fields, placeholders, excluded subtrees) is not counted. A paragraph is
 *   passed with `joinNext` when its mark (its own `w:pPr/w:rPr`: the first `w:vanish` and `w:specVanish`) is hidden
 *   'always' by StyleSheet.markHidden, or 'hidden' while `env.includeHidden` is off; when the mark is deleted (a
 *   `w:del` or `w:moveFrom` in it); and when its first `w:framePr` with a `w:dropCap` makes it a drop cap (`drop` or
 *   `margin`, as written). `w:webHidden` is not hidden; the old properties of tracked changes are excluded subtrees.
 * - Property containers (see PROPERTIES) give no text. The subtrees of EXCLUDED are skipped whole, inside property
 *   containers too. Every other element, of any namespace (`w:ins`, `w:moveTo`, `w:hyperlink`, `w:fldSimple`,
 *   `w:smartTag`, `w:customXml`, unknown wrappers), is read through (D02), but for what Tables says; the parser has
 *   already skipped the ignorable ones.
 *
 * The open paragraph's text is held in a TextBuffer, so what is held is bounded by the output limit (spec §5.2, §9);
 * so is a dropdown's entry (#held), and the FieldStack is bounded by `env.maxDepth`. A `w:p` inside an open one (in a
 * text box) ends a paragraph of its own, of the kind its own `w:pPr` gives; the text of the outer one so far goes
 * with it. Errors of `sink` (StopReading once the output has stopped) and of the FieldStack pass through.
 */
export class StoryReader implements XmlHandler {
  readonly #sink: WordprocSink
  readonly #env: StoryEnv
  /** The number of open elements. */
  #depth = 0
  /** The depth of the open element whose content is read (`w:body`); 0 when there is none. */
  #storyDepth = 0
  /** The depth of the outermost open element whose subtree is skipped; 0 when there is none. */
  #skipDepth = 0
  /** The depth of the open `w:instrText` of a paragraph, the root of the skipped subtree; 0 when there is none. */
  #instrDepth = 0
  /** The depth of the outermost open property container; 0 when there is none. */
  #propDepth = 0
  /** What of that property container is read; undefined: nothing. */
  #properties: ReadProperties | undefined
  /** The open child of that container whose own children are read (InnerProperties); undefined: none. */
  #inner: InnerProperties | undefined
  /** What the `w:ffData` of the open begin `w:fldChar` gave so far; undefined when there is none. */
  #form: FormData | undefined
  /** The open `w:p`, innermost last. */
  readonly #paragraphs: OpenParagraph[] = []
  /** The open `w:r` of paragraphs, innermost last. */
  readonly #runs: OpenRun[] = []
  /** The open `w:sdt`, innermost last. */
  readonly #controls: OpenControl[] = []
  /** The open `w:tbl`, innermost last; each holds its open row, and the row its open cell. */
  readonly #tables: OpenTable[] = []
  /** The depth of the outermost open `w:sdtContent` whose text is not read (see the class); 0 when there is none. */
  #quietDepth = 0
  /** The control of that `w:sdtContent`; undefined when there is none. */
  #quietControl: OpenControl | undefined
  /** The depth of the open `w:t`; 0 when there is none. */
  #tDepth = 0
  /** The open paragraph's text. */
  readonly #text: TextBuffer
  /** The open fields of the story. */
  readonly #fields: FieldStack

  constructor(sink: WordprocSink, env: StoryEnv) {
    this.#sink = sink
    this.#env = env
    this.#text = new TextBuffer(env.maxChars, 'block')
    this.#fields = new FieldStack(env.maxDepth, env.part)
  }

  start(name: XmlName, attrs: XmlAttrs): void {
    const depth = ++this.#depth
    if (this.#skipDepth !== 0) return
    const w = name.ns === NS.w
    if (depth === 1) {
      if (!w || name.local !== this.#env.root) throw unexpectedRoot(name, this.#env.part)
      return
    }
    if (this.#storyDepth === 0) {
      if (depth === 2 && w && this.#env.root === 'document' && name.local === 'body') this.#storyDepth = depth
      else this.#skipDepth = depth
      return
    }
    if (w && EXCLUDED.has(name.local)) {
      this.#skipDepth = depth
      if (name.local === 'instrText' && this.#propDepth === 0 && this.#context() === 'paragraph')
        this.#instrDepth = depth
      else if (this.#inner === 'mark' && depth === this.#propDepth + 2 && DELETED_MARK.has(name.local))
        (this.#paragraphs.at(-1) as OpenParagraph).deleted = true
      else if (this.#properties === 'row' && depth === this.#propDepth + 1 && name.local === 'del')
        ((this.#tables.at(-1) as OpenTable).row as OpenRow).deleted = true
      return
    }
    if (this.#propDepth !== 0) {
      if (this.#properties !== undefined) this.#property(name, attrs, depth - this.#propDepth)
      return
    }
    const local = name.local
    if (w && PROPERTIES.has(local)) {
      this.#openProperties(local, depth)
      return
    }
    const context = this.#context()
    // Any other element but a marker is a content element of the open row or cell: it decides it (unknown ones too,
    // D02).
    const content = !(w && MARKERS.has(local))
    if ((context === 'row' || context === 'cell') && content && !this.#decide(context, depth)) return
    if (!w) return
    if (local === 'sdt') {
      const place = context === 'paragraph' ? 'inline' : context === 'table' || context === 'row' ? 'row' : 'block'
      this.#controls.push({
        depth,
        place,
        placeholder: undefined,
        checkbox: false,
        checked: undefined,
        format: { vanish: undefined, specVanish: undefined, rStyle: undefined },
        content: undefined,
        placed: false,
      })
      return
    }
    if (local === 'sdtContent') {
      this.#controlContent(depth)
      return
    }
    if (context === 'table' || context === 'row') {
      this.#tableContent(local, depth, context)
      return
    }
    if (local === 'tbl') {
      this.#tables.push({ depth, columns: 0, grid: false, begun: false, row: undefined })
      return
    }
    if (local === 'p') {
      this.#paragraphs.push({
        depth,
        quiet: this.#quietDepth !== 0,
        pStyle: undefined,
        outline: undefined,
        numId: undefined,
        ilvl: undefined,
        mark: { vanish: undefined, specVanish: undefined },
        deleted: false,
        dropCap: undefined,
        hidden: false,
      })
      return
    }
    if (context !== 'paragraph') return
    if (local === 'r') {
      this.#runs.push({ depth, vanish: undefined, specVanish: undefined, rStyle: undefined })
      return
    }
    if (local === 't') {
      this.#tDepth = depth
      return
    }
    if (local === 'fldChar') {
      this.#fieldChar(attrs.get('fldCharType', NS.w), depth)
      return
    }
    const char = CHARACTERS.get(local)
    if (char !== undefined) this.#write(char)
    else if (local === 'sym') this.#write(symbolChar(attrs.get('font', NS.w), attrs.get('char', NS.w)))
  }

  end(): void {
    const depth = this.#depth--
    if (this.#skipDepth !== 0) {
      if (depth === this.#skipDepth) {
        this.#skipDepth = 0
        this.#instrDepth = 0
      }
      return
    }
    if (this.#propDepth !== 0) {
      if (depth === this.#propDepth) {
        this.#propDepth = 0
        this.#properties = undefined
        this.#inner = undefined
        this.#form = undefined
      } else if (this.#properties === 'field' && depth === this.#propDepth + 2) this.#endFormChoice()
      return
    }
    const table = this.#tables.at(-1)
    if (depth === this.#tDepth) this.#tDepth = 0
    else if (depth === this.#runs.at(-1)?.depth) this.#endRun()
    else if (depth === this.#paragraphs.at(-1)?.depth) this.#endParagraph()
    else if (depth === this.#quietDepth) {
      this.#quietDepth = 0
      this.#quietControl = undefined
    } else if (depth === this.#controls.at(-1)?.depth) this.#endControl()
    else if (table !== undefined && depth === table.row?.cell?.depth) this.#endCell(table.row)
    else if (table !== undefined && depth === table.row?.depth) this.#endRow(table, table.row)
    else if (depth === table?.depth) this.#endTable()
    else if (depth === this.#storyDepth) {
      this.#storyDepth = 0
      this.#fields.reset()
    }
  }

  text(text: string): void {
    if (this.#instrDepth !== 0 && this.#depth === this.#instrDepth) this.#fields.instruction(text)
    else if (this.#tDepth !== 0 && this.#depth === this.#tDepth) this.#write(text)
  }

  /** Whether text is written here: not in a `w:sdtContent` whose text is not read, and visible to the fields. */
  #writes(): boolean {
    return this.#quietDepth === 0 && this.#fields.visible
  }

  /**
   * What the innermost open element of the paragraphs, tables, rows and cells is (Context): the deepest of the
   * innermost paragraph and the innermost table's open cell, else its open row, else the table itself.
   */
  #context(): Context {
    const table = this.#tables.at(-1)
    const row = table?.row
    const cell = row?.cell
    const depth = cell?.depth ?? row?.depth ?? table?.depth ?? 0
    if ((this.#paragraphs.at(-1)?.depth ?? 0) > depth) return 'paragraph'
    if (cell !== undefined) return 'cell'
    if (row !== undefined) return 'row'
    return table === undefined ? 'flow' : 'table'
  }

  /**
   * An element at `depth` that is a content element of the innermost table's open row (`row`) or of that row's open
   * cell (`cell`): decides that row or cell, if it is still open. False when its content is not read (a deleted row, a
   * covered cell): the element is skipped with its subtree.
   */
  #decide(context: 'row' | 'cell', depth: number): boolean {
    const table = this.#tables.at(-1) as OpenTable
    const row = table.row as OpenRow
    const open = context === 'row' ? row : (row.cell as OpenCell)
    if (open.phase === 'open') {
      if (context === 'row') this.#beginRow(table, row)
      else this.#beginCell(row.cell as OpenCell)
    }
    if (open.phase === 'read') return true
    this.#skipDepth = depth
    return false
  }

  /**
   * A `w:<local>` at `depth` in the innermost table outside its rows (`table`) or in its open row outside its cells
   * (`row`): a row or a cell starts; a paragraph or a table is skipped, as its paragraphs would be outside the cells;
   * anything else is read through.
   */
  #tableContent(local: string, depth: number, context: 'table' | 'row'): void {
    const table = this.#tables.at(-1) as OpenTable
    if (local === 'tr' && context === 'table')
      table.row = { depth, phase: 'open', before: undefined, after: undefined, deleted: false, cell: undefined }
    else if (local === 'tc' && context === 'row')
      (table.row as OpenRow).cell = {
        depth,
        phase: 'open',
        span: undefined,
        vMerge: undefined,
        hMerge: undefined,
        deleted: false,
        glyph: undefined,
      }
    else if (local === 'p' || local === 'tbl') this.#skipDepth = depth
  }

  /**
   * Decides the open `row` of `table`: a deleted row is skipped; else the table begins if it has not (with the columns
   * of its grid, when it has any), then the row, then its gridBefore positions.
   */
  #beginRow(table: OpenTable, row: OpenRow): void {
    if (row.deleted) {
      row.phase = 'skipped'
      return
    }
    row.phase = 'read'
    if (!table.begun) {
      table.begun = true
      this.#sink.beginTable(table.columns > 0 ? table.columns : undefined)
    }
    this.#sink.beginRow()
    const before = gridCount(row.before, 0)
    if (before >= 1) this.#sink.skipCells(before)
  }

  /**
   * Decides the open `cell`: deleted (`w:cellDel`: skipped with no event, as a deleted row), covered (its content is
   * skipped) or read. A cell read is the first one of the content of a `row` checkbox whose text is not read when that
   * checkbox's state has not been given to a cell yet: it gets it.
   */
  #beginCell(cell: OpenCell): void {
    if (cell.deleted) {
      cell.phase = 'skipped'
      return
    }
    const span = gridCount(cell.span, 1)
    if (cell.vMerge === true || cell.hMerge === true) {
      cell.phase = 'skipped'
      this.#sink.coveredCell(span)
      return
    }
    cell.phase = 'read'
    const control = this.#quietControl
    if (control?.place === 'row' && control.checkbox && !control.placed) {
      control.placed = true
      cell.glyph = control
    }
    this.#sink.beginCell(span)
  }

  /**
   * The open cell of `row` has ended: decided now if it was still open. A cell read ends, with the state of its
   * checkbox first (#glyphParagraph) when it has one and text is written outside that checkbox's content.
   */
  #endCell(row: OpenRow): void {
    const cell = row.cell as OpenCell
    if (cell.phase === 'open') this.#beginCell(cell)
    row.cell = undefined
    if (cell.phase !== 'read') return
    // Inside the checkbox's content text is not written (#writes); outside it, it is where the fields show it.
    if (cell.glyph !== undefined && this.#fields.visible) this.#glyphParagraph(cell.glyph)
    this.#sink.endCell()
  }

  /** The open `row` of `table` has ended: decided now if it was still open. A row read ends after its gridAfter. */
  #endRow(table: OpenTable, row: OpenRow): void {
    if (row.phase === 'open') this.#beginRow(table, row)
    table.row = undefined
    if (row.phase !== 'read') return
    const after = gridCount(row.after, 0)
    if (after >= 1) this.#sink.skipCells(after)
    this.#sink.endRow()
  }

  /** The innermost table has ended: it ends when it began. */
  #endTable(): void {
    const table = this.#tables.pop() as OpenTable
    if (table.begun) this.#sink.endTable()
  }

  /**
   * Writes `text`, which a text event of the innermost open paragraph gives, to its text where text is written
   * (#writes). When it is hidden text (`hidden`, else #runHidden), it marks the paragraph as holding hidden text if it
   * has a character the output keeps (hasText), whether include.hidden is on or not; and it is written only with
   * include.hidden.
   */
  #write(text: string, hidden?: boolean): void {
    if (!this.#writes()) return
    const paragraph = this.#paragraphs.at(-1) as OpenParagraph
    if (hidden ?? this.#runHidden(paragraph)) {
      if (!paragraph.hidden && hasText(text)) paragraph.hidden = true
      if (!this.#env.includeHidden) return
    }
    this.#text.append(text)
  }

  /**
   * Whether text written now in `paragraph` (the innermost open one) is hidden (StyleSheet.runHidden): the innermost
   * open `w:r` of that paragraph decides with its own toggles and `w:rStyle`, not the runs around it (a ruby base in a
   * run). Text outside a run (only in a malformed paragraph: a checkbox's state is decided apart, see #glyphHidden)
   * is decided as a run without properties: by the paragraph chain and docDefaults.
   */
  #runHidden(paragraph: OpenParagraph): boolean {
    const last = this.#runs.at(-1)
    const run = last !== undefined && last.depth > paragraph.depth ? last : undefined
    return this.#env.styles.runHidden(run ?? NO_TOGGLES, run?.rStyle, paragraph.pStyle)
  }

  /** A property container `w:<local>` at `depth`, outside any other: decides what of it is read (ReadProperties). */
  #openProperties(local: string, depth: number): void {
    this.#propDepth = depth
    this.#properties = undefined
    const paragraph = this.#paragraphs.at(-1)
    const run = this.#runs.at(-1)
    const control = this.#controls.at(-1)
    const table = this.#tables.at(-1)
    const row = table?.row
    const cell = row?.cell
    if (local === 'pPr' && paragraph !== undefined && depth === paragraph.depth + 1) this.#properties = 'paragraph'
    else if (local === 'rPr' && run !== undefined && depth === run.depth + 1) this.#properties = 'run'
    else if (local === 'sdtPr' && control !== undefined && depth === control.depth + 1) this.#properties = 'control'
    else if (local === 'tblGrid' && table !== undefined && depth === table.depth + 1 && !table.grid) {
      table.grid = true
      this.#properties = 'grid'
    } else if (local === 'trPr' && row?.phase === 'open' && depth === row.depth + 1) this.#properties = 'row'
    else if (local === 'tcPr' && cell?.phase === 'open' && depth === cell.depth + 1) this.#properties = 'cell'
  }

  /** An element `level` levels inside (1: a child of) the open property container that is read. */
  #property(name: XmlName, attrs: XmlAttrs, level: number): void {
    if (level === 1) this.#inner = undefined
    else if (this.#inner === undefined) return
    if (this.#properties === 'paragraph') {
      if (level === 1) this.#paragraphProperty(name, attrs)
      else if (level === 2) this.#paragraphInner(name, attrs)
    } else if (this.#properties === 'run') {
      if (level === 1) this.#runProperty(name, attrs)
    } else if (this.#properties === 'control') {
      if (level === 1) this.#controlProperty(name, attrs)
      else if (level === 2) this.#controlInner(name, attrs)
    } else if (this.#properties === 'grid' || this.#properties === 'row' || this.#properties === 'cell') {
      // No child of these is read: `level` is 1 here.
      if (name.ns === NS.w) this.#tableProperty(this.#properties, name.local, attrs)
    } else if (level === 1) {
      if (name.ns === NS.w && name.local === 'ffData') {
        this.#inner = 'form'
        this.#form ??= newForm()
      }
    } else if (name.ns === NS.w) this.#formProperty(name.local, attrs, level)
  }

  /** A child of the innermost open paragraph's own `w:pPr`. */
  #paragraphProperty(name: XmlName, attrs: XmlAttrs): void {
    if (name.ns !== NS.w) return
    const paragraph = this.#paragraphs.at(-1) as OpenParagraph
    if (name.local === 'pStyle') paragraph.pStyle ??= attrs.get('val', NS.w)
    else if (name.local === 'outlineLvl') paragraph.outline ??= outlineLevel(attrs.get('val', NS.w))
    else if (name.local === 'framePr') paragraph.dropCap ??= attrs.get('dropCap', NS.w)
    else if (name.local === 'numPr') this.#inner = 'numbering'
    else if (name.local === 'rPr') this.#inner = 'mark'
  }

  /**
   * A child of the `w:numPr` or of the `w:rPr` (the mark) of the innermost open paragraph's own `w:pPr`. A `w:del` or
   * `w:moveFrom` of the mark is an excluded subtree: start() sees it.
   */
  #paragraphInner(name: XmlName, attrs: XmlAttrs): void {
    if (name.ns !== NS.w) return
    const paragraph = this.#paragraphs.at(-1) as OpenParagraph
    if (this.#inner === 'mark') readToggle(paragraph.mark, name.local, attrs.get('val', NS.w))
    else if (name.local === 'numId') paragraph.numId ??= attrs.get('val', NS.w)
    else if (name.local === 'ilvl') paragraph.ilvl ??= numberingLevel(attrs.get('val', NS.w))
  }

  /** A child of the innermost open run's own `w:rPr`. */
  #runProperty(name: XmlName, attrs: XmlAttrs): void {
    if (name.ns === NS.w) readFormat(this.#runs.at(-1) as OpenRun, name.local, attrs)
  }

  /** A child of the innermost open control's own `w:sdtPr`. */
  #controlProperty(name: XmlName, attrs: XmlAttrs): void {
    const control = this.#controls.at(-1) as OpenControl
    if (name.ns === NS.w && name.local === 'showingPlcHdr') control.placeholder ??= isOn(attrs.get('val', NS.w))
    else if (name.ns === NS.w && name.local === 'rPr') this.#inner = 'glyph'
    else if (name.ns === NS.w14 && name.local === 'checkbox') {
      control.checkbox = true
      this.#inner = 'checkbox'
    }
  }

  /** A child of the `w14:checkbox` or of the `w:rPr` (`glyph`) of the innermost open control's own `w:sdtPr`. */
  #controlInner(name: XmlName, attrs: XmlAttrs): void {
    const control = this.#controls.at(-1) as OpenControl
    if (this.#inner === 'glyph') {
      if (name.ns === NS.w) readFormat(control.format, name.local, attrs)
    } else if (name.ns === NS.w14 && name.local === 'checked') control.checked ??= isOn(attrs.get('val', NS.w14))
  }

  /**
   * A child `w:<local>` of the own first `w:tblGrid` of the innermost open table (`grid`), or of the own `w:trPr` of
   * its open row (`row`) or the own `w:tcPr` of that row's open cell (`cell`) before their first content element. A
   * `w:del` of the `w:trPr` is an excluded subtree: start() sees it.
   */
  #tableProperty(properties: 'grid' | 'row' | 'cell', local: string, attrs: XmlAttrs): void {
    const table = this.#tables.at(-1) as OpenTable
    if (properties === 'grid') {
      if (local === 'gridCol') table.columns++
      return
    }
    const row = table.row as OpenRow
    if (properties === 'row') {
      if (local === 'gridBefore') row.before ??= attrs.get('val', NS.w)
      else if (local === 'gridAfter') row.after ??= attrs.get('val', NS.w)
      return
    }
    const cell = row.cell as OpenCell
    if (local === 'gridSpan') cell.span ??= attrs.get('val', NS.w)
    else if (local === 'vMerge') cell.vMerge ??= covers(attrs.get('val', NS.w))
    else if (local === 'hMerge') cell.hMerge ??= covers(attrs.get('val', NS.w))
    else if (local === 'cellDel') cell.deleted = true
  }

  /** A `w:<local>` `level` levels inside a begin `w:fldChar`, in its `w:ffData` (level 1). */
  #formProperty(local: string, attrs: XmlAttrs, level: number): void {
    const form = this.#form as FormData
    if (level === 2) {
      if (local === 'checkBox' && form.box === 'unread') form.box = 'open'
      else if (local === 'ddList' && form.list === 'unread') form.list = 'open'
    } else if (level === 3 && form.box === 'open') {
      if (local === 'checked') form.checked ??= isOn(attrs.get('val', NS.w))
      else if (local === 'default') form.fallback ??= isOn(attrs.get('val', NS.w))
    } else if (level === 3 && form.list === 'open') {
      if (local === 'listEntry') {
        form.index ??= form.result ?? form.initial ?? 0
        if (form.entries++ === form.index) form.entry = this.#held(attrs.get('val', NS.w) ?? '')
      } else if (form.index === undefined) {
        if (local === 'result') form.result ??= integer(attrs.get('val', NS.w))
        else if (local === 'default') form.initial ??= integer(attrs.get('val', NS.w))
      }
    }
  }

  /** The end of a child of the `w:ffData` of a begin `w:fldChar`: gives the field its checkbox or dropdown value. */
  #endFormChoice(): void {
    const form = this.#form
    if (form?.box === 'open') {
      form.box = 'read'
      this.#fields.checkBox(form.checked ?? form.fallback ?? false)
    } else if (form?.list === 'open') {
      form.list = 'read'
      this.#fields.dropDown(form.entry ?? '')
    }
  }

  /**
   * `text` as a block's TextBuffer holds it: what any output shows of it (also joined with other text), in at most
   * about three times the output limit, however long it is.
   */
  #held(text: string): string {
    const buffer = new TextBuffer(this.#env.maxChars, 'block')
    buffer.append(text)
    return buffer.take()
  }

  /** A `w:fldChar` at `depth` in a paragraph, of type `type`; its content is a property container. */
  #fieldChar(type: string | undefined, depth: number): void {
    this.#propDepth = depth
    this.#properties = undefined
    if (type === 'begin') {
      this.#fields.begin()
      this.#properties = 'field'
      this.#form = undefined
    } else if (type === 'separate') this.#fields.separate()
    else if (type === 'end') {
      const text = this.#fields.end()
      if (text !== '') this.#write(text)
    }
  }

  /** A `w:sdtContent` at `depth`: when it is the innermost open control's, its text is read or not (see the class). */
  #controlContent(depth: number): void {
    const control = this.#controls.at(-1)
    if (this.#quietDepth !== 0 || control === undefined || depth !== control.depth + 1) return
    if (control.placeholder !== true && !control.checkbox) return
    this.#quietDepth = depth
    this.#quietControl = control
  }

  /** The innermost open run has ended: in quiet content, it gives that content's control its hidden state. */
  #endRun(): void {
    if (this.#quietControl !== undefined)
      this.#quietControl.content = this.#runHidden(this.#paragraphs.at(-1) as OpenParagraph)
    this.#runs.pop()
  }

  /**
   * The innermost open control has ended: a checkbox writes its state where text would be written, hidden as
   * #glyphHidden says. Inline, it goes to the paragraph's text (#write); as a block, it is a paragraph of its own
   * (#glyphParagraph); around rows or cells, it has gone to the first cell read in it (#endCell), if any.
   */
  #endControl(): void {
    const control = this.#controls.pop() as OpenControl
    if (!control.checkbox || control.place === 'row' || !this.#writes()) return
    if (control.place === 'block') {
      this.#glyphParagraph(control)
      return
    }
    const pStyle = (this.#paragraphs.at(-1) as OpenParagraph).pStyle
    this.#write(checkBoxText(control.checked === true), this.#glyphHidden(control, pStyle))
  }

  /**
   * Writes the state of the checkbox `control` as a plain paragraph of its own: a block one's, or the text of the
   * first cell read in one around rows or cells. Hidden as #glyphHidden says, with the default paragraph style; then
   * written only with include.hidden, and counted either way.
   */
  #glyphParagraph(control: OpenControl): void {
    const hidden = this.#glyphHidden(control, undefined)
    const text = hidden && !this.#env.includeHidden ? '' : checkBoxText(control.checked === true)
    this.#sink.paragraph(text, PARAGRAPH, { hidden })
  }

  /**
   * Whether the state a checkbox `control` writes is hidden: as the last `w:r` that ended in its content was (the
   * glyph Word shows is that run's character, in its formatting); without one, as a run whose own properties are
   * the `w:rPr` of the control's `w:sdtPr` (ECMA-376 §17.5.2.27: the formatting of text put in the control), in a
   * paragraph of style `pStyle` (a block control: undefined, the default paragraph style).
   */
  #glyphHidden(control: OpenControl, pStyle: string | undefined): boolean {
    return control.content ?? this.#env.styles.runHidden(control.format, control.format.rStyle, pStyle)
  }

  /** Writes the innermost open paragraph, which has ended, unless it is quiet (its text is the outer one's). */
  #endParagraph(): void {
    const paragraph = this.#paragraphs.pop() as OpenParagraph
    if (paragraph.quiet) return
    const level = this.#env.styles.headingLevel(paragraph.pStyle, paragraph.outline)
    let kind = PARAGRAPH
    if (level !== undefined) kind = { kind: 'heading', level }
    else {
      const list = this.#listKind(paragraph)
      if (list !== undefined) kind = { kind: 'list-item', level: list.level, ordered: list.ordered }
    }
    this.#sink.paragraph(this.#text.take(), kind, this.#flags(paragraph))
  }

  /**
   * The flags of `paragraph` (spec §8.6, DOCX-28, DOCX-31): `hidden` when it holds hidden text (OpenParagraph.hidden;
   * a hidden mark alone does not count); `joinNext` when its mark is hidden 'always' (specVanish), or 'hidden' while
   * include.hidden is off, or deleted; or when it is a drop cap.
   */
  #flags(paragraph: OpenParagraph): ParaFlags {
    let joinNext = paragraph.deleted || (paragraph.dropCap !== undefined && DROP_CAPS.has(paragraph.dropCap))
    if (!joinNext) {
      const mark = this.#env.styles.markHidden(paragraph.mark, paragraph.pStyle)
      joinNext = mark === 'always' || (mark === 'hidden' && !this.#env.includeHidden)
    }
    return { hidden: paragraph.hidden, joinNext }
  }

  /**
   * The list kind of `paragraph` (DOCX-10, DOCX-11): its numbering is the `numId` of its own `w:numPr`, else the
   * nearest of its style chain (StyleSheet.paragraphNumbering), and the `ilvl` of its own `w:numPr`, else the nearest
   * of that chain, each on its own; Numbering.listKind decides the rest. Undefined without a `numId`.
   */
  #listKind(paragraph: OpenParagraph): ListKind | undefined {
    const { styles, numbering } = this.#env
    const chain = styles.paragraphNumbering(paragraph.pStyle)
    const numId = paragraph.numId ?? chain?.numId
    if (numId === undefined) return undefined
    return numbering.listKind({ numId, ilvl: paragraph.ilvl ?? chain?.ilvl }, styles)
  }
}

/**
 * Reads a child `w:<local>` of a `w:rPr` into `format`: the first `w:rStyle` with a value, and its toggles
 * (readToggle).
 */
function readFormat(format: RunFormat, local: string, attrs: XmlAttrs): void {
  if (local === 'rStyle') format.rStyle ??= attrs.get('val', NS.w)
  else readToggle(format, local, attrs.get('val', NS.w))
}

/**
 * A grid count of a table (DOCX-06, DOCX-07): the `w:val` of a `w:gridSpan`, `w:gridBefore` or `w:gridAfter` as an
 * integer as written (see integer: surrounding white space, a sign and leading zeros allowed), any value; `fallback`
 * (1 for a span, 0 for a skip) when there is no value or it is not a finite integer. TableGrid caps it.
 */
function gridCount(value: string | undefined, fallback: number): number {
  const n = integer(value)
  return n !== undefined && Number.isFinite(n) ? n : fallback
}

/**
 * Whether a `w:vMerge` or `w:hMerge` of `w:val` `value` makes its cell covered: with no `w:val`, or `continue` as
 * written (ST_Merge: an omitted `w:val` is `continue`; ECMA-376 Part 1 §17.4.22 for hMerge, vMerge alike). `restart`,
 * and any other value, starts a cell.
 */
function covers(value: string | undefined): boolean {
  return value === undefined || value === 'continue'
}

/** The state of a field's `w:ffData` before any of it is read. */
function newForm(): FormData {
  return {
    box: 'unread',
    checked: undefined,
    fallback: undefined,
    list: 'unread',
    result: undefined,
    initial: undefined,
    index: undefined,
    entries: 0,
    entry: undefined,
  }
}
