import type { SkippedKind, WarningKind } from '../../api/types'
import { mergedColumns, type OutputLimit } from '../../core/result'
import { detach } from '../../core/strings'
import { hasText, TextBuffer } from '../../text/normalize'
import { NS } from '../../xml/namespaces'
import { unexpectedRoot, type XmlAttrs, type XmlHandler, type XmlName } from '../../xml/parse'
import { replay } from '../../xml/recorder'
import { isOn } from '../../xml/xsd'
import { lastSegment, unsupportedKind } from '../drawingml/graphic'
import { TextBodyReader } from '../drawingml/text-body'
import { OmmlLinearizer } from '../omml'
import type { ParaFlags, ParaKind, WordprocSink } from '../wordproc/builder'
import { knownColumns, spanAt } from '../wordproc/grid'
import type { ChunkContent } from './altchunk'
import type { Diagrams } from './diagrams'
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
import { symbolChar, symbolFont, symbolsIn } from './sym'

/** What a StoryReader needs to know about the story part it reads. */
export interface StoryEnv {
  /** The part's name, for its errors. */
  readonly part: string
  /**
   * The local name of the part's root element, in the `w` namespace: `document` (the body), `hdr` and `ftr` (a header
   * and a footer: the root holds the story), `footnotes`, `endnotes` and `comments` (each note or comment of the root
   * holds a story of the part's, see StoryReader).
   */
  readonly root: 'document' | 'hdr' | 'ftr' | 'footnotes' | 'endnotes' | 'comments'
  /** limits.maxOutputChars: what a paragraph's text holds is bounded by it (TextBuffer). */
  readonly maxChars: number
  /** limits.maxXmlDepth: the most fields open at once (FieldStack). */
  readonly maxDepth: number
  /** limits.maxCells: the positions of a table row whose vertical merges are followed (mergedColumns). */
  readonly maxCells: number
  /** The document's styles: they decide which paragraphs are headings, and give paragraphs their numbering. */
  readonly styles: StyleSheet
  /** The document's numbering definitions: they decide which paragraphs are list items. */
  readonly numbering: Numbering
  /** include.hidden: whether hidden text is written (it is counted either way). */
  readonly includeHidden: boolean
  /**
   * The kind of the part a section of a body names by an `r:id` (DOCX-17): of the main part's internal `header` or
   * `footer` relationship with that Id (of an Id written twice, the first; see sectionKind in read.ts); undefined when
   * it names none. A reference whose `r:id` names none of its kind leads nowhere (see StoryReader, Sections). None is
   * named where no header or footer is read (NO_SECTION_KIND): the other roots, an embedded document.
   */
  readonly sectionKind: (id: string) => 'header' | 'footer' | undefined
  /**
   * The texts of the part's SmartArt diagrams, read before the part (readDiagrams), by the Id of the part's
   * `diagramData` relationship: what a `dgm:relIds@r:dm` naming it plays as a text box.
   */
  readonly smartArt: Diagrams
  /** Reports content of the part that is not extracted: one UNSUPPORTED_CONTENT per part and kind, counted. */
  readonly warn: (kind: WarningKind) => void
  /**
   * Reports content of the part that was met and left out: one CONTENT_SKIPPED per part and kind, `count` summed (the
   * characters a field that never ends hid, see StoryReader).
   */
  readonly skipped: (kind: SkippedKind, count: number) => void
  /**
   * The part's altChunks, read before the part (readChunks), by the Id of the part's `aFChunk` relationship: what a
   * `w:altChunk@r:id` naming it plays. 'unsupported' in an embedded document: every altChunk there is reported, never
   * read, so an embedded document reads no other.
   */
  readonly chunks: ReadonlyMap<string, ChunkContent> | 'unsupported'
  /**
   * Stops the output at `limit` (ResultBuilder.stop), then throws StopReading: after an altChunk whose recording was
   * cut has played, so that what was cut is not lost silently.
   */
  readonly stop: (limit: OutputLimit) => never
}

/** The kinds of the parts the sections of a story part name where no header or footer is read (StoryEnv): none. */
export const NO_SECTION_KIND: StoryEnv['sectionKind'] = () => undefined

/**
 * A header or footer reference of a section of the body (DOCX-17): a `w:headerReference` or `w:footerReference` of a
 * `w:sectPr`, its `w:type` (`first`, `default` or `even` as written; absent or any other value is `default`, the
 * default of ECMA-376) and its `r:id` ('' when absent).
 */
export interface SectionRef {
  readonly kind: 'header' | 'footer'
  readonly type: 'first' | 'default' | 'even'
  readonly relId: string
  /** The section's position in the body, from 0: its `w:sectPr` is the section's last element. */
  readonly section: number
}

/** The `w:type` values of a header or footer reference, as written; any other is `default` (SectionRef). */
const REFERENCE_TYPES: ReadonlyMap<string, SectionRef['type']> = new Map([
  ['first', 'first'],
  ['default', 'default'],
  ['even', 'even'],
])

/** The `w:type`s of header and footer references, in the order they are read within a section (DOCX-17). */
export const TYPE_ORDER: Readonly<Record<SectionRef['type'], number>> = { first: 0, default: 1, even: 2 }

/** The kinds of the parts a section's references name. */
const SECTION_KINDS: readonly SectionRef['kind'][] = ['header', 'footer']

/** The `first` header or footer reference in force after a section of the body (see StoryReader.#endSection). */
interface FirstInForce {
  /** Its `r:id`. */
  readonly id: string
  /** Whether it names a part of its kind (StoryEnv.sectionKind). */
  readonly names: boolean
  /** Whether it is in StoryReader.shownFirst already. */
  shown: boolean
}

/** The `w` elements a reader that drains skips in an anchor it still reads (see StoryReader, Draining). */
const DRAIN_SKIPPED: ReadonlySet<string> = new Set(['p', 'tbl', 'txbxContent', 'altChunk'])

/** The element of each notes or comments root that holds one of its stories: a note or a comment (see StoryReader). */
const NOTES: ReadonlyMap<string, string> = new Map([
  ['footnotes', 'footnote'],
  ['endnotes', 'endnote'],
  ['comments', 'comment'],
])

/**
 * The `w:type` values, as written, of the notes that are page layout, not text (DOCX-19): not read. The separators
 * set the notes off from the text; the continuation notice is what Word shows only when a note goes on to the next
 * page.
 */
const LAYOUT_NOTES: ReadonlySet<string> = new Set(['separator', 'continuationSeparator', 'continuationNotice'])

/** What a `w:rPr` gives the hidden-text decision so far: its toggles (readToggle) and its first `w:rStyle@w:val`. */
interface RunFormat extends ToggleState {
  rStyle: string | undefined
}

/** An open `w:r` of a paragraph: its depth, and what its own `w:rPr` gives so far. */
interface OpenRun extends RunFormat {
  readonly depth: number
  /** Whether it is in a hidden run's content (see StoryReader.#outerHidden): then it is hidden whatever it says. */
  readonly outer: boolean
  /**
   * The symbol font its own first `w:rFonts` names for the characters U+0000–U+007F, by its `w:ascii`, in lower case
   * (symbolFont, taken once for all its text); undefined when that names none, is absent (the font then comes from the
   * style, which is not read), or there is no `w:rFonts` (DOCX-8; see symbolsIn).
   */
  asciiSymbols: string | undefined
  /** The same for the characters above U+007F, by its `w:hAnsi`. */
  hAnsiSymbols: string | undefined
  /** Whether its own first `w:rFonts` has been read. */
  fontRead: boolean
}

/** An open `w:p`: its depth, its text, and the properties of its own `w:pPr` read so far. */
interface OpenParagraph {
  readonly depth: number
  /** Whether it is in the content of a content control whose text is not read (see #quietDepth): it is not written. */
  readonly quiet: boolean
  /** Whether it is in the content of a hidden run (see StoryReader.#outerHidden): its text is hidden. */
  readonly outer: boolean
  /** The room its text was given (see StoryReader.#openParagraph). */
  readonly room: number
  /** Its text so far: bounded by `room` (TextBuffer), of the kind of text it ends up in (a cell's, or a block's). */
  readonly text: TextBuffer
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
  /** Whether it is in the content of a hidden run (see StoryReader.#outerHidden): its checkbox state is hidden. */
  readonly outer: boolean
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
  /**
   * The grid positions (from 0) where a cell of the row read last opens or continues a vertical merge (DOCX-22), in
   * increasing order: OpenRow.merges of that row.
   */
  merges: readonly number[]
  /**
   * The first index of `merges` whose position the row being read has not passed: a row asks for its positions in
   * increasing order (see mergedAt), so the positions it has passed are not looked at again.
   */
  cursor: number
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
  /**
   * The grid position (from 0) of its next cell: after its `w:gridBefore`, then past each cell decided, each taking the
   * positions TableGrid gives it (spanAt, with the table's columns), so a position is the one the sink writes at.
   */
  at: number
  /**
   * The positions where its cells open or continue a vertical merge (see StoryReader.#beginCell), in increasing order
   * (each cell decided takes at least one position); undefined while there is none, so a row without one holds no
   * list. Each cell read adds at most one position, and only one of the positions whose merges are followed
   * (mergedColumns), so the list holds no more numbers than the row has cells or a row the output can hold has
   * positions (at least 1,024), however far to the right its cells are.
   */
  merges: number[] | undefined
}

/** No vertical merge: the merges of a table before its first row read (OpenTable.merges). */
const NO_MERGES: readonly number[] = []

/**
 * Whether the row above the one being read in `table` opens or continues a vertical merge at `at`: a position past
 * those asked before in that row (see OpenTable.cursor).
 */
function mergedAt(table: OpenTable, at: number): boolean {
  const merges = table.merges
  let i = table.cursor
  while (i < merges.length && (merges[i] as number) < at) i++
  table.cursor = i
  return merges[i] === at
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
 * rows, a row outside its cells, a cell, or none of them (`flow`: the story, or a text box). A cell's content is read
 * where blocks go, as the story's.
 */
type Context = 'flow' | 'paragraph' | 'table' | 'row' | 'cell'

/**
 * The property containers whose content is read: the own `w:pPr` of the innermost open `w:p` (`paragraph`), the own
 * `w:rPr` of the innermost open `w:r` (`run`), the own `w:sdtPr` of the innermost open `w:sdt` (`control`), a
 * `w:fldChar` that begins a field (`field`: its `w:ffData`), the own first `w:tblGrid` of the innermost open `w:tbl`
 * (`grid`), the own `w:trPr` of its open row (`row`) and the own `w:tcPr` of that row's open cell (`cell`) before
 * their first content element, and a `w:sectPr` of `w:body` (`section`).
 */
type ReadProperties = 'paragraph' | 'run' | 'control' | 'field' | 'grid' | 'row' | 'cell' | 'section'

/**
 * The child of a read property container whose own children are read too: the `w:numPr` (`numbering`), the `w:rPr`
 * (`mark`) and, in a body, the `w:sectPr` (`section`) of a paragraph's `w:pPr`, the `w14:checkbox` (`checkbox`) and
 * the `w:rPr` (`glyph`) of a control's `w:sdtPr`, the `w:ffData` of a field (`form`).
 */
type InnerProperties = 'numbering' | 'mark' | 'section' | 'checkbox' | 'glyph' | 'form'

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

/**
 * An open `w:txbxContent` (a text box): its depth, and what of the fields around it its own (StoryReader.#fields)
 * replace while it is read.
 */
interface OpenBox {
  readonly depth: number
  /** The fields of the story around it, as they were when it started, and given back at its end. */
  readonly fields: FieldStack
  /** Whether the fields of the stories around that one show text (StoryReader.#around, before the box). */
  readonly around: boolean
  /** StoryReader.#hider before the box. */
  readonly hider: FieldStack | undefined
}

/** An open `w:object` (an embedded or linked object): its depth, and whether it has been found to be an OLE object. */
interface OpenObject {
  readonly depth: number
  ole: boolean
}

/**
 * An open `w:sdt` in an equation: what its own `w:sdtPr` says of its content, read as a control's outside equations
 * (OpenControl.placeholder, checkbox, checked).
 */
interface MathControl {
  readonly depth: number
  placeholder: boolean | undefined
  checkbox: boolean
  checked: boolean | undefined
}

/** An open `m:oMathPara` of a paragraph: its equations are written with a space between them. */
interface OpenMathPara {
  readonly depth: number
  /** The paragraph it is in: only the equations of that paragraph are its own (not those of a text box in it). */
  readonly paragraph: OpenParagraph
  /** Whether an equation of it has written text. */
  written: boolean
}

const PARAGRAPH: ParaKind = { kind: 'paragraph' }

/** The `w:framePr@w:dropCap` values of a drop cap, as written (ST_DropCap): it joins the next paragraph (DOCX-31). */
const DROP_CAPS: ReadonlySet<string> = new Set(['drop', 'margin'])

/**
 * Subtrees whose content is never read, their properties included: deleted and moved-from content, field
 * instructions, ruby readings and the old properties of tracked changes (spec §8.3); and the marks of notes and
 * comments (DOCX-16), empty by the schema, which Word shows as a number or not at all: their references in the text,
 * the reference marks and separators in the notes.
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
  'footnoteReference',
  'endnoteReference',
  'commentReference',
  'footnoteRef',
  'endnoteRef',
  'annotationRef',
  'separator',
  'continuationSeparator',
])

/** A math run's elements, and no attributes: a checkbox in an equation gives the equation its state as such a run. */
const MATH_RUN: XmlName = { ns: NS.m, local: 'r' }
const MATH_TEXT: XmlName = { ns: NS.m, local: 't' }
const NO_ATTRS: XmlAttrs = { get: () => undefined }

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
 * - The root element must be `w:<env.root>`; any other throws CORRUPT (unexpectedRoot). What is read is the content of
 *   the elements that hold the part's stories (DOCX-16): of a `w:document`, its `w:body`; of a `w:hdr` or `w:ftr`, the
 *   root itself; of a `w:footnotes`, `w:endnotes` or `w:comments`, each `w:footnote`, `w:endnote` or `w:comment` child
 *   in order, but for the notes whose `w:type` is `separator`, `continuationSeparator` or `continuationNotice`, as
 *   written, whatever their id (DOCX-19: page layout, see LAYOUT_NOTES). Any other child of a root is skipped. Each
 *   such element is read as a story of its own: the fields it leaves open end with it (FieldStack.reset), and so, for a
 *   note or a comment, does what its paragraphs hold in the sink (a pending join, text boxes waiting for their anchor):
 *   one empty plain paragraph at its end places them, and adds nothing else, so a note never runs into the next. The
 *   marks of notes and comments give no text (EXCLUDED).
 * - Sections (DOCX-17): in a body, each `w:sectPr` of a paragraph's own `w:pPr`, wherever the paragraph is, and each
 *   `w:sectPr` child of `w:body`, is a section, numbered from 0 in document order. The `w:headerReference` and
 *   `w:footerReference` children of each are collected in `sections` (SectionRef), in document order. One whose
 *   `r:id` names a part of its kind (`env.sectionKind`) is kept unless an earlier one has its kind, type and `r:id`:
 *   it would read nothing new, as the earlier one names the same part and comes first in reading order (by section,
 *   then type; TYPE_ORDER). Of the others, which lead nowhere (no `r:id`, an Id that names nothing, or names a part
 *   of another kind), only the first in reading order of each kind is kept, in its place: the one warning the main
 *   part's relationships part gets names it (ResultBuilder.skipPart keeps the first reason), and the others would
 *   add nothing. So what is held is bounded by the main part's header and footer relationships, not by how many
 *   references are written, nor how often. The first-page references a page shows are collected too (shownFirst): a
 *   section's w:titlePg (the first, on by isOn) shows the first reference in force for it, its own or the nearest
 *   earlier section's.
 * - Each `w:p` is a paragraph, written when it ends (`sink.paragraph`): a heading when `env.styles.headingLevel`
 *   gives its `w:pStyle` and `w:outlineLvl` a level (of each, the first one in the paragraph's own `w:pPr` that has
 *   a valid value); else a list item when `env.numbering.listKind` gives it a kind (see #listKind: the first
 *   `w:numId` and `w:ilvl` with a value in its own `w:pPr/w:numPr`); else a plain paragraph. A heading is never a
 *   list item (DOCX-13) and the numbers themselves are not written (DOCX-14). Its text comes only from `w:t`
 *   (whatever its `xml:space`), and from the run content that stands for a character: `w:tab` and `w:ptab` give a
 *   tab, `w:br` (of any type) and `w:cr` a line break, `w:noBreakHyphen` a hyphen, `w:sym` its character
 *   (symbolChar); `w:softHyphen`, `w:lastRenderedPageBreak` and the white space between elements give nothing.
 *   The text of a w:t goes through the symbol fonts its run's own w:rFonts names: its w:ascii for U+0000–U+007F,
 *   its w:hAnsi for the characters above (symbolsIn); an absent attribute names none. Nothing outside a paragraph
 *   gives text.
 * - Tables (DOCX-06, DOCX-07, spec §7.1): a `w:tbl` where blocks go (the story, a cell) or in a paragraph is a table:
 *   sink.beginTable at its first row read, with the number of `w:gridCol` children of its own first `w:tblGrid`
 *   (undefined when none), and sink.endTable at its end when it began. A `w:tr` of it is a row: not read, content
 *   included, when its own `w:trPr` has a `w:del`; else sink.beginRow, sink.skipCells over its `w:gridBefore`, its
 *   cells, sink.skipCells over its `w:gridAfter`, sink.endRow. A `w:tc` of a row read is not read either, and takes
 *   no position, when its own `w:tcPr` has a `w:cellDel` (a tracked-deleted cell; spec §8.3 reads the accepted view);
 *   else it is a cell over its `w:gridSpan` positions: covered (sink.coveredCell; its content is not read) when its
 *   first `w:hMerge` has no `w:val` or `continue`, as written, or its first `w:vMerge` has and the row read above has
 *   a vertical merge at the cell's grid position (opened by a `w:vMerge` of another value, or continued); a
 *   `w:vMerge` continuation without one is a cell of its own (DOCX-22). Else sink.beginCell, its content where
 *   blocks go, sink.endCell. A row and a cell are decided at their first content element (an element
 *   that is neither a property container nor a zero-width marker, see MARKERS), else at their end: only their own
 *   properties before it count, of each the first with a value (gridCount: not a finite integer is 1 for a span, 0 for
 *   a skip; a skip below 1 is not written). Between a table and its rows, and a row and its cells, `w:sdt`,
 *   `w:sdtContent`, `w:customXml` and unknown elements are read through, a stray `w:tr` or `w:tc` too; a `w:p` or
 *   `w:tbl` there is not read, as it would be outside the cells. Rows and cells in content controls whose text is not
 *   read are written all the same, without their text.
 * - Complex fields (DOCX-03, DOCX-26): the `w:fldChar`s of a paragraph (`w:fldCharType` exactly `begin`, `separate`
 *   or `end`) open, separate and close fields on a FieldStack, which spans paragraphs and is emptied at the end of the
 *   story; a text box has its own, as Word reads each box as a story of its own (see Text boxes). The text of a
 *   paragraph's `w:instrText`s is the instruction of the innermost open field, never text. Text (every event above,
 *   and what follows) is written only where FieldStack.visible: the results of the outermost fields, not their
 *   instructions nor the cached values of the fields nested in those. The content of a `w:fldChar`
 *   gives no text; of a begin, the `w:ffData` gives its form field the state of its first `w:checkBox` (its first
 *   `w:checked`, else its first `w:default`, else unchecked) and the selected entry of its first `w:ddList` (the
 *   index of its first integer `w:result`, else of its first integer `w:default`, else 0, each read only before the
 *   first `w:listEntry`; an index out of range selects ''). The text a field's end gives (FieldStack.end) is written
 *   where the field was, when visible there. A field still in its instruction when its story or text box ends has
 *   hidden the text after it: the characters it hid are reported (env.skipped, kind 'field'). Only text is counted (the
 *   events above, and the state of a checkbox in a paragraph or as a block); a hidden equation, SmartArt diagram or
 *   altChunk is not.
 * - Content controls (DOCX-25, DOCX-26): a `w:sdt` is read through, unless its own `w:sdtPr` has a `w:showingPlcHdr`
 *   that is on (isOn) or a `w14:checkbox`: then the text of its `w:sdtContent` is not written, nor the paragraphs
 *   that start in it, though its structure is read (the fields in it still open and close; its tables keep their rows
 *   and cells). A checkbox writes its state instead (`☒` when its first `w14:checked` is on, else `☐`), where text
 *   would be written: at its end, into the paragraph's text when it is inline (ControlPlace), as a plain paragraph of
 *   its own as a block; around rows or cells, as the text of the first cell read in it (a plain paragraph of that
 *   cell, at its end; when no cell is read, nowhere).
 * - Text boxes (DOCX-01, spec §8.3): a `w:txbxContent`, whatever holds it (`wps:txbx`, `v:textbox`), in a paragraph or
 *   where blocks go, is a text box: sink.beginTextBox at its start, sink.endTextBox at its end, and between them its
 *   content, read where blocks go (its paragraphs with their own properties, its tables, its block controls). In a
 *   table outside its cells it is not read, as a paragraph there. The parser chooses the branch of an
 *   `mc:AlternateContent` (its first `mc:Choice` that is understood, see parseXml), so a box Word writes twice (wps
 *   and VML) is read once, and so is each box of a group (`wpg`), in document order. The paragraph a box is in (its
 *   anchor) keeps its text, properties and flags while the box is read, and reading goes on in it after the box;
 *   WordprocBuilder places the box's paragraphs after it. The fields of a box are its own: those open around it
 *   neither close nor separate in it, those it opens end with it; its text is written where both its fields and those
 *   around it show text.
 * - DrawingML shapes (DOCX-13): an a:txBody (a shape of a locked canvas) is read as a text box too, a plain paragraph
 *   for each a:p.
 * - VML WordArt: a v:textpath with a string (WordArt, a watermark) plays that text as a text box of one plain
 *   paragraph.
 * - SmartArt (DOCX-36): a `dgm:relIds` in a paragraph or where blocks go whose `r:dm` names a diagram of
 *   `env.smartArt` plays that diagram's texts as a text box, a plain paragraph each, where text is written; once per
 *   diagram (the first frame naming it plays it). One that names no diagram there writes nothing.
 * - AltChunks (DOCX-20…DOCX-22): a `w:altChunk` where blocks go (the story, a cell, a text box) or in a paragraph,
 *   whose `r:id` names a chunk of `env.chunks`, plays it at its first reference (one naming no chunk there writes
 *   nothing, and its content, `w:altChunkPr`, is never read): `events` are replayed to the sink (replay) where text is
 *   written (#writes), so in place, into a cell's text in a cell, before the paragraph around it in a paragraph (as a
 *   table there); hidden as content there is (#hiddenAt), then each paragraph that has text is passed with `hidden`,
 *   its text written only with include.hidden (HiddenSink). When the recording was cut and the replay did not stop the
 *   output, the reader drains (see Draining), then calls `env.stop(cut)`. `unsupported` is reported as `altchunk`
 *   (#unsupported: where text is written, unless hidden while include.hidden is off); `skipped` plays nothing. Where
 *   text is not written, the first reference plays nothing, no warning and no stop. With `env.chunks` 'unsupported' (an
 *   embedded document), every `w:altChunk` is reported (#unsupported). In a table outside its cells, as a paragraph
 *   there, it is not read.
 * - Draining (after a cut altChunk): what precedes the cut in the output is still held, by the sink (the open tables,
 *   the text boxes waiting for their anchor, a paragraph waiting to join the next) and here (the open paragraphs). So
 *   the output is stopped only once nothing is open: until then nothing more is written and no row, cell, text box or
 *   paragraph begins (every element that opens is skipped), and the open ones end as their elements do, balanced. The
 *   one exception is the anchors of the text boxes open at the cut (#drainKeep): an anchor's text comes before its
 *   boxes in the output, so its runs, text, fields and equations are still read, but no table, paragraph, text box,
 *   altChunk or element of another namespace (a drawing, SmartArt) in it. The paragraph the cut altChunk is in, if any
 *   (it plays before that paragraph), is not written. When the last open table, text box and paragraph has ended (at
 *   once, when none was open), an empty plain paragraph goes to the sink, as at the end of a note, which places what
 *   the sink holds at the story level (a paragraph waiting to join the next, text boxes waiting for their anchor); then
 *   `env.stop(cut)` is called. So the rows, anchored boxes and joins that precede the cut, and the cut recording
 *   itself, are kept, and nothing that follows the cut is written, but for one side effect tolerated for malformed
 *   input (an altChunk inside a `w:p`, which the schema does not allow): the text boxes that ended in that paragraph
 *   before the altChunk wait for the next paragraph the sink is given, the chunk's first; when the cut recording gave
 *   none, they still wait when draining ends, and that empty paragraph places them at the cut, though uncut they would
 *   follow the chunk's first paragraph, past the cut.
 * - Equations (DOCX-23, DOCX-24): the events of the `m` elements inside an `m:oMath` of a paragraph (not the
 *   `m:oMath` itself) go to an OmmlLinearizer, whose text is written at its end; the excluded subtrees in it are
 *   skipped, and its other elements (`w:ins`, `w:sdt`, `w:rPr`, unknown wrappers) are read through, but for the content
 *   of a placeholder or a checkbox (see Content controls), which is not read: a checkbox gives the equation its state
 *   instead, as a math run where it ends. The equations of an `m:oMathPara` of that paragraph that give text are
 *   written with one space between them. An `m:oMath` outside a
 *   paragraph, or where text is not written, is skipped whole.
 * - Content that is not extracted (DOCX-37): an `a:graphicData` whose `uri` names a chart (unsupportedKind of its
 *   lastSegment) reports that kind (env.warn); a `w:object` that holds an `o:OLEObject`, a `w:objectEmbed` or a
 *   `w:objectLink` (at any depth) reports `ole`, once. Each `a:blip`, and each `v:imagedata` outside a `w:object` (the
 *   preview of an OLE object), reports `image`: pictures are counted, and the warning is given only when the result has
 *   no text (ResultBuilder). None is reported where text is not written (see #writes), nor when it is hidden, as text
 *   there would be, while `env.includeHidden` is off; nor in a table outside its cells.
 * - Hidden text (DOCX-27…DOCX-31, spec §8.6): text is hidden when StyleSheet.runHidden says so for the innermost open
 *   `w:r` of its paragraph (the first `w:vanish`, `w:specVanish` and `w:rStyle` of its own `w:rPr`) and the
 *   paragraph's `w:pStyle`; text outside a run is decided as a run without properties. Whatever is in the content of a
 *   hidden run is hidden with it, whatever its own properties say (Word hides a run's whole content: a ruby base, a
 *   text box or SmartArt in a drawing); each run, paragraph and control knows when it opens whether it is in such
 *   content (#outerHidden). A checkbox's state is hidden as the last `w:r` that ended in its content was, else as a
 *   run whose own properties are the `w:rPr` of the control's `w:sdtPr` (see #glyphHidden; a block checkbox is a
 *   paragraph of its own). Hidden text is written only with `env.includeHidden`; either way, a paragraph to which
 *   hidden text that the output would keep (hasText) is written, or would be, is passed with `hidden` (once, however
 *   many runs); so is each paragraph of a hidden SmartArt diagram. What is not written anyway (see above:
 *   instructions, cached values of nested fields, placeholders, excluded subtrees) is not counted. A paragraph is
 *   passed with `joinNext` when its mark (its own `w:pPr/w:rPr`: the first `w:vanish` and `w:specVanish`) is hidden
 *   'always' by StyleSheet.markHidden, or 'hidden' while `env.includeHidden` is off, unless it is a heading; when the
 *   mark is deleted (a `w:del` or `w:moveFrom` in it); and when its first `w:framePr` with a `w:dropCap` makes it a
 *   drop cap (`drop` or `margin`, as written). A heading does not join for a hidden mark: a style separator
 *   (specVanish) makes only what precedes it the heading (ECMA-376 Part 1 §17.3.2.36), so the heading is a block of
 *   its own and the next paragraph is under it. `w:webHidden` is not hidden; the old properties of tracked changes are
 *   excluded subtrees.
 * - Property containers (see PROPERTIES) give no text. The subtrees of EXCLUDED are skipped whole, inside property
 *   containers too. Every other element, of any namespace (`w:ins`, `w:moveTo`, `w:hyperlink`, `w:fldSimple`,
 *   `w:smartTag`, `w:customXml`, unknown wrappers), is read through (D02), but for what Tables says; the parser has
 *   already skipped the ignorable ones.
 *
 * Each open paragraph's text is held in a TextBuffer, bounded together with the paragraphs it is in (see
 * #openParagraph), so what is held is bounded by the output limit (spec §5.2, §9); so are a dropdown's entry (#held)
 * and an equation's text (OmmlLinearizer); the open fields, of the story and its boxes together, are bounded by
 * `env.maxDepth`. A `w:p` inside an open one (in a text box, or anywhere else) is a paragraph of its own, of the kind
 * its own `w:pPr` gives: written when it ends, before the one around it, whose reading then goes on. Every
 * sink.beginTextBox has its sink.endTextBox, at the end of the element that began it. Errors of `sink` (StopReading
 * once the output has stopped) and of the FieldStack pass through.
 */
export class StoryReader implements XmlHandler {
  readonly #sink: WordprocSink
  readonly #env: StoryEnv
  /**
   * The grid positions of a row, from 0, whose vertical merges are followed (mergedColumns of limits.maxCells): past
   * them a `w:vMerge` continuation is a cell of its own, and a row holds no merge (see #beginCell).
   */
  readonly #mergedColumns: number
  /** The number of open elements. */
  #depth = 0
  /**
   * The depth of the open element that holds a story, whose content is read (`w:body`, the root of a header or footer,
   * a note or a comment; see the class); 0 when there is none.
   */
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
  /**
   * The texts of the outermost open paragraph, one of a block and one of a cell (see #openParagraph): at most one such
   * paragraph is open, so they are used again; the paragraphs inside it get their own.
   */
  readonly #blockText: TextBuffer
  readonly #cellText: TextBuffer
  /** The open `w:txbxContent` (text boxes), innermost last. */
  readonly #boxes: OpenBox[] = []
  /** The reader of the open `a:txBody` (a DrawingML shape, read as a text box), and its depth; undefined and 0: none. */
  #body: TextBodyReader | undefined
  #bodyDepth = 0
  /** The open `w:object`, innermost last. */
  readonly #objects: OpenObject[] = []
  /** The linearizer of the open `m:oMath`, and its depth; undefined and 0 when there is none. */
  #math: OmmlLinearizer | undefined
  #mathDepth = 0
  /** The open `w:sdt` of the open equation, innermost last (see #mathElement). */
  readonly #mathControls: MathControl[] = []
  /** The depths of the innermost one's open own `w:sdtPr`, and of the open `w14:checkbox` in that; 0: none. */
  #mathProps = 0
  #mathCheckbox = 0
  /** The open `m:oMathPara` of a paragraph, the outermost; undefined when there is none. */
  #mathPara: OpenMathPara | undefined
  /** The `r:dm` of the SmartArt diagrams played so far (see #smartArt). */
  readonly #played = new Set<string>()
  /** The `r:id` of the altChunks played so far (see #altChunk). */
  readonly #chunksPlayed = new Set<string>()
  /** The limit a cut altChunk was cut at, while the reader drains before stopping there (see the class). */
  #drain: OutputLimit | undefined = undefined
  /**
   * While draining: the depth of the innermost text box open at the cut (0 when none). The open paragraphs above it
   * are the anchors whose text is still read (see the class).
   */
  #drainKeep = 0
  /** The open fields of the story, or of the innermost open text box: each box has its own (see the class). */
  #fields: FieldStack
  /** Whether the fields around the innermost open text box show text (the boxes around it, the story); true outside. */
  #around = true
  /**
   * Of the stacks of fields around the innermost open text box, the nearest one that hides the text: the text the box
   * does not show for them is counted there (see #hide). Undefined outside a box, or when none hides it.
   */
  #hider: FieldStack | undefined = undefined
  /** The header and footer references of the body's sections (see sections). */
  readonly #sections: SectionRef[] = []
  /** The kind, type and `r:id` of each reference in #sections that names a part, as one key. */
  readonly #references = new Set<string>()
  /** Of the references that lead nowhere, the first in reading order of each kind, held in #sections (see the class). */
  readonly #nowhere: { header?: SectionRef; footer?: SectionRef } = {}
  /** The number of `w:sectPr` of the body begun so far: the open one is the last of them. */
  #sectionCount = 0
  /** The first `w:titlePg` of the open section (isOn); undefined when it has none so far. */
  #titlePg: boolean | undefined
  /** The open section's own `first` references, the first of each kind (their `r:id`). */
  #ownFirst: { header?: string; footer?: string } = {}
  /** The `first` reference of each kind in force after the sections ended so far: its own or an earlier one's. */
  readonly #first: { header?: FirstInForce; footer?: FirstInForce } = {}
  /** The `first` references a page shows (see shownFirst). */
  readonly #shownFirst = new Set<string>()

  constructor(sink: WordprocSink, env: StoryEnv) {
    this.#sink = sink
    this.#env = env
    this.#mergedColumns = mergedColumns(env.maxCells)
    this.#blockText = new TextBuffer(env.maxChars, 'block')
    this.#cellText = new TextBuffer(env.maxChars, 'cell')
    this.#fields = new FieldStack(env.maxDepth, env.part)
  }

  /**
   * The header and footer references of the sections of the body read so far, in document order (see the class): of
   * those that name a part of their kind (`env.sectionKind`), the first of each kind, type and `r:id`; of those that
   * lead nowhere, the first in reading order of each kind. Empty for the other roots.
   */
  get sections(): readonly SectionRef[] {
    return this.#sections
  }

  /**
   * The `first` header and footer references a page of the body shows, as `${kind} ${relId}`: those in force (its own,
   * else the nearest earlier section's) in a section whose `w:titlePg` is on, and that name a part of their kind.
   */
  get shownFirst(): ReadonlySet<string> {
    return this.#shownFirst
  }

  start(name: XmlName, attrs: XmlAttrs): void {
    const depth = ++this.#depth
    if (this.#skipDepth !== 0) return
    const w = name.ns === NS.w
    if (depth === 1) {
      if (!w || name.local !== this.#env.root) throw unexpectedRoot(name, this.#env.part)
      // The root of a header or footer holds its story.
      if (this.#env.root === 'hdr' || this.#env.root === 'ftr') this.#storyDepth = depth
      return
    }
    if (this.#storyDepth === 0) {
      if (depth === 2 && w && this.#holdsStory(name.local, attrs)) this.#storyDepth = depth
      else this.#skipDepth = depth
      return
    }
    if (this.#body !== undefined) {
      this.#body.start(name, attrs)
      return
    }
    if (this.#drain !== undefined && !this.#drainReads(name)) {
      this.#skipDepth = depth
      return
    }
    if (this.#math !== undefined) {
      // In an equation: its elements go to its linearizer. The excluded subtrees are skipped; every other element (a
      // tracked insertion, a content control, a hyperlink, run properties, an unknown wrapper) is read through (D02):
      // the linearizer would join what it holds with spaces, as an element it does not know.
      if (name.ns === NS.m) this.#math.start(name, attrs)
      else if (w && EXCLUDED.has(name.local)) this.#skipDepth = depth
      else this.#mathElement(name, attrs, depth)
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
    if (!w) {
      // Drawings and equations are not read in a table outside its cells, as paragraphs there.
      if (context !== 'table' && context !== 'row') this.#foreign(name, attrs, depth, context)
      return
    }
    if (local === 'sdt') {
      const place = context === 'paragraph' ? 'inline' : context === 'table' || context === 'row' ? 'row' : 'block'
      this.#controls.push({
        depth,
        place,
        outer: this.#outerHidden(),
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
      this.#tables.push({ depth, columns: 0, grid: false, begun: false, row: undefined, merges: NO_MERGES, cursor: 0 })
      return
    }
    if (local === 'p') {
      this.#openParagraph(depth)
      return
    }
    if (local === 'altChunk') {
      // Its content (w:altChunkPr) holds no text.
      this.#skipDepth = depth
      this.#altChunk(attrs.get('id', NS.r), context)
      return
    }
    if (local === 'txbxContent') {
      this.#sink.beginTextBox()
      this.#boxes.push({ depth, fields: this.#fields, around: this.#around, hider: this.#hider })
      if (!this.#fields.visible) this.#hider = this.#fields
      this.#around = this.#visible()
      this.#fields = new FieldStack(this.#env.maxDepth, this.#env.part, this.#fields.open)
      return
    }
    if (local === 'object') {
      this.#objects.push({ depth, ole: false })
      return
    }
    if (local === 'objectEmbed' || local === 'objectLink') {
      this.#oleObject(context)
      return
    }
    if (context !== 'paragraph') return
    if (local === 'r') {
      this.#runs.push({
        depth,
        outer: this.#outerHidden(),
        vanish: undefined,
        specVanish: undefined,
        rStyle: undefined,
        asciiSymbols: undefined,
        hAnsiSymbols: undefined,
        fontRead: false,
      })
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

  end(name: XmlName): void {
    const depth = this.#depth--
    if (this.#skipDepth !== 0) {
      if (depth === this.#skipDepth) {
        this.#skipDepth = 0
        this.#instrDepth = 0
      }
      return
    }
    if (this.#body !== undefined) {
      if (depth === this.#bodyDepth) {
        this.#body = undefined
        this.#bodyDepth = 0
        this.#sink.endTextBox()
      } else this.#body.end(name)
      return
    }
    if (this.#math !== undefined) {
      if (depth === this.#mathDepth) this.#endMath()
      else if (name.ns === NS.m) this.#math.end(name)
      else if (depth === this.#mathCheckbox) this.#mathCheckbox = 0
      else if (depth === this.#mathProps) this.#mathProps = 0
      else if (depth === this.#mathControls.at(-1)?.depth) {
        const control = this.#mathControls.pop() as MathControl
        if (control.checkbox) this.#mathGlyph(checkBoxText(control.checked === true))
      }
      return
    }
    if (this.#propDepth !== 0) {
      if (depth === this.#propDepth) {
        if (this.#properties === 'section') this.#endSection()
        this.#propDepth = 0
        this.#properties = undefined
        this.#inner = undefined
        this.#form = undefined
      } else if (this.#inner === 'section' && depth === this.#propDepth + 1) this.#endSection()
      else if (this.#properties === 'field' && depth === this.#propDepth + 2) this.#endFormChoice()
      return
    }
    const table = this.#tables.at(-1)
    if (depth === this.#tDepth) this.#tDepth = 0
    else if (depth === this.#runs.at(-1)?.depth) this.#endRun()
    else if (depth === this.#paragraphs.at(-1)?.depth) this.#endParagraph()
    else if (depth === this.#boxes.at(-1)?.depth) {
      // The fields still open in the box end with it.
      const box = this.#boxes.pop() as OpenBox
      this.#reportLost()
      this.#fields = box.fields
      this.#around = box.around
      this.#hider = box.hider
      this.#sink.endTextBox()
    } else if (depth === this.#objects.at(-1)?.depth) this.#objects.pop()
    else if (depth === this.#mathPara?.depth) this.#mathPara = undefined
    else if (depth === this.#quietDepth) {
      this.#quietDepth = 0
      this.#quietControl = undefined
    } else if (depth === this.#controls.at(-1)?.depth) this.#endControl()
    else if (table !== undefined && depth === table.row?.cell?.depth) this.#endCell(table.row)
    else if (table !== undefined && depth === table.row?.depth) this.#endRow(table, table.row)
    else if (depth === table?.depth) this.#endTable()
    else if (depth === this.#storyDepth) {
      this.#storyDepth = 0
      this.#reportLost()
      this.#fields.reset()
      // A note or comment places what its paragraphs hold in the sink, and that paragraph adds nothing (see the class).
      if (NOTES.has(this.#env.root)) this.#sink.paragraph('', PARAGRAPH)
    }
    this.#stopWhenDrained()
  }

  text(text: string): void {
    if (this.#body !== undefined) {
      if (this.#skipDepth === 0) this.#body.text(text)
      return
    }
    if (this.#instrDepth !== 0 && this.#depth === this.#instrDepth) this.#fields.instruction(text)
    else if (this.#tDepth !== 0 && this.#depth === this.#tDepth) this.#write(this.#symbols(text))
    else if (this.#math !== undefined && this.#skipDepth === 0) this.#math.text(text)
  }

  /**
   * Whether a child `w:<local>` of the root (`attrs` its attributes) holds a story of the part: the `w:body` of a
   * document, a note that is not page layout (LAYOUT_NOTES), a comment (see the class).
   */
  #holdsStory(local: string, attrs: XmlAttrs): boolean {
    const root = this.#env.root
    if (root === 'document') return local === 'body'
    if (NOTES.get(root) !== local) return false
    if (root === 'comments') return true
    const type = attrs.get('type', NS.w)
    return type === undefined || !LAYOUT_NOTES.has(type)
  }

  /**
   * Whether text is written here: not in a `w:sdtContent` whose text is not read, visible to the fields, and while
   * draining only in an anchor still read (#drainKeep, see the class).
   */
  #writes(): boolean {
    return this.#quietDepth === 0 && this.#visible() && (this.#drain === undefined || this.#inKeptAnchor())
  }

  /** While draining: whether the innermost open paragraph is an anchor still read and is what is innermost open. */
  #inKeptAnchor(): boolean {
    const paragraph = this.#paragraphs.at(-1)
    return paragraph !== undefined && paragraph.depth < this.#drainKeep && this.#context() === 'paragraph'
  }

  /**
   * While draining: whether the element `name` that opens now is read (see the class): in an equation or a property
   * container, as what opened it was; in an anchor still read (#inKeptAnchor), unless it is a table, a paragraph, a
   * text box, an altChunk or of a namespace other than `w` and `m`. Every other is skipped.
   */
  #drainReads(name: XmlName): boolean {
    if (this.#math !== undefined || this.#propDepth !== 0) return true
    if (!this.#inKeptAnchor()) return false
    if (name.ns === NS.w) return !DRAIN_SKIPPED.has(name.local)
    return name.ns === NS.m
  }

  /**
   * While draining: once no table, text box or paragraph is open, stops the output at the cut (env.stop). An empty
   * plain paragraph goes to the sink first, as at the end of a note: it places what the sink holds at the story level,
   * which precedes the cut (a paragraph waiting to join the next, the text boxes waiting for their anchor).
   */
  #stopWhenDrained(): void {
    if (this.#drain === undefined) return
    if (this.#tables.length === 0 && this.#boxes.length === 0 && this.#paragraphs.length === 0) {
      this.#sink.paragraph('', PARAGRAPH)
      this.#env.stop(this.#drain)
    }
  }

  /** Whether the fields show text here: those of the innermost open text box (or story) and those around it. */
  #visible(): boolean {
    return this.#around && this.#fields.visible
  }

  /**
   * What the innermost open element of the paragraphs, text boxes, tables, rows and cells is (Context): the deepest of
   * the innermost paragraph, the innermost text box (`flow`: its content is read where blocks go) and the innermost
   * table's open cell, else its open row, else the table itself.
   */
  #context(): Context {
    const table = this.#tables.at(-1)
    const row = table?.row
    const cell = row?.cell
    const depth = cell?.depth ?? row?.depth ?? table?.depth ?? 0
    const box = this.#boxes.at(-1)?.depth ?? 0
    const paragraph = this.#paragraphs.at(-1)?.depth ?? 0
    if (paragraph > depth && paragraph > box) return 'paragraph'
    if (box > depth) return 'flow'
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
   * (`row`): a row or a cell starts; a paragraph, a table, a text box or an altChunk is skipped, as its paragraphs
   * would be outside the cells; anything else is read through.
   */
  #tableContent(local: string, depth: number, context: 'table' | 'row'): void {
    const table = this.#tables.at(-1) as OpenTable
    if (local === 'tr' && context === 'table')
      table.row = {
        depth,
        phase: 'open',
        before: undefined,
        after: undefined,
        deleted: false,
        cell: undefined,
        at: 0,
        merges: undefined,
      }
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
    else if (local === 'p' || local === 'tbl' || local === 'txbxContent' || local === 'altChunk')
      this.#skipDepth = depth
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
    // Its cells ask for the merges of the row read above from the first one on (mergedAt).
    table.cursor = 0
    if (!table.begun) {
      table.begun = true
      this.#sink.beginTable(table.columns > 0 ? table.columns : undefined)
    }
    this.#sink.beginRow()
    const before = gridCount(row.before, 0)
    if (before >= 1) this.#sink.skipCells(before)
    row.at = before >= 1 ? spanAt(before, knownColumns(table.columns), 0) : 0
  }

  /**
   * Decides the open `cell`: deleted (`w:cellDel`: skipped with no event, as a deleted row, and taking no position),
   * covered (its content is skipped) or read. A `w:vMerge` continuation covers only where the row read above opens or
   * continues a vertical merge at the cell's grid position (DOCX-22), at a position whose merges are followed
   * (mergedColumns, as PPTX's rowSpan): past them it is a cell of its own. A row with a cell there is wider than
   * maxCells allows, so its table is cut with a warning at its first row; a table flattened into text (in a cell or a
   * text box) writes the cell's text, which a merge would have covered. A cell read is the first one of the content of
   * a `row` checkbox whose text is not read when that checkbox's state has not been given to a cell yet: it gets it.
   */
  #beginCell(cell: OpenCell): void {
    if (cell.deleted) {
      cell.phase = 'skipped'
      return
    }
    const table = this.#tables.at(-1) as OpenTable
    const row = table.row as OpenRow
    const span = gridCount(cell.span, 1)
    const at = row.at
    row.at += spanAt(span, knownColumns(table.columns), at)
    // A continuation covers only where the row above has a merge at this position (DOCX-22), among the positions
    // whose merges are followed.
    const followed = at < this.#mergedColumns
    const vCovered = followed && cell.vMerge === true && mergedAt(table, at)
    if (followed && cell.vMerge !== undefined && (cell.vMerge === false || vCovered)) {
      row.merges ??= []
      row.merges.push(at)
    }
    if (vCovered || cell.hMerge === true) {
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
    if (cell.glyph !== undefined && this.#visible()) this.#glyphParagraph(cell.glyph)
    this.#sink.endCell()
  }

  /** The open `row` of `table` has ended: decided now if it was still open. A row read ends after its gridAfter. */
  #endRow(table: OpenTable, row: OpenRow): void {
    if (row.phase === 'open') this.#beginRow(table, row)
    table.row = undefined
    if (row.phase !== 'read') return
    // Only a row read gives the next one its merges: a deleted row (returned above) leaves those above it.
    table.merges = row.merges ?? NO_MERGES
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
   * include.hidden. Returns whether it was written where an output can show it: false also once the paragraph's text
   * is longer than any output can show (TextBuffer.full), which the output then reports as cut.
   */
  #write(text: string, hidden?: boolean): boolean {
    if (!this.#writes()) {
      this.#hide(text.length)
      return false
    }
    const paragraph = this.#paragraphs.at(-1) as OpenParagraph
    if (hidden ?? this.#runHidden(paragraph)) {
      if (!paragraph.hidden && hasText(text)) paragraph.hidden = true
      if (!this.#env.includeHidden) return false
    }
    paragraph.text.append(text)
    return !paragraph.text.full
  }

  /**
   * Counts `n` characters of text that are not written because fields hide them (see FieldStack.hide): for the open
   * fields of the story or text box when they hide it, else for the nearest stack around the box that does (#hider).
   * Text that a content control does not show, or that is not read while draining, is not counted.
   */
  #hide(n: number): void {
    if (this.#quietDepth !== 0 || this.#drain !== undefined) return
    if (!this.#fields.visible) this.#fields.hide(n)
    else if (!this.#around) this.#hider?.hide(n)
  }

  /**
   * The story or text box whose fields are #fields ends: what its fields that never end hid is reported (env.skipped,
   * kind 'field').
   */
  #reportLost(): void {
    const lost = this.#fields.lost
    if (lost > 0) this.#env.skipped('field', lost)
  }

  /**
   * Whether text written now in `paragraph` (the innermost open one) is hidden: when it is in the content of a hidden
   * run (OpenRun.outer, OpenParagraph.outer), else as StyleSheet.runHidden says for the innermost open `w:r` of that
   * paragraph, with its own toggles and `w:rStyle`. Text outside a run (only in a malformed paragraph: a checkbox's
   * state is decided apart, see #glyphHidden) is decided as a run without properties: by the paragraph chain and
   * docDefaults.
   */
  #runHidden(paragraph: OpenParagraph): boolean {
    const run = this.#runs.at(-1)
    if (run !== undefined && run.depth > paragraph.depth)
      return run.outer || this.#env.styles.runHidden(run, run.rStyle, paragraph.pStyle)
    return paragraph.outer || this.#env.styles.runHidden(NO_TOGGLES, undefined, paragraph.pStyle)
  }

  /**
   * Whether what opens now (a run, a paragraph, a control) is in the content of a hidden run: Word hides a run's whole
   * content, whatever the content's own properties say (a ruby base, a text box or SmartArt in a drawing). That is so
   * when the innermost open run is in the innermost open paragraph and is hidden (#runHidden, with that paragraph) or
   * itself in such content; else (no run is open in that paragraph) when that paragraph is in such content, which
   * covers the runs open around it. Each run, paragraph and control asks once, when it opens: no chain is walked.
   */
  #outerHidden(): boolean {
    const paragraph = this.#paragraphs.at(-1)
    if (paragraph === undefined) return false
    const run = this.#runs.at(-1)
    return run !== undefined && run.depth > paragraph.depth ? this.#runHidden(paragraph) : paragraph.outer
  }

  /**
   * Whether content met in `context` is hidden as text there would be: in a paragraph as #runHidden says; elsewhere
   * (where blocks go) as what is around it (#outerHidden).
   */
  #hiddenAt(context: Context): boolean {
    return context === 'paragraph' ? this.#runHidden(this.#paragraphs.at(-1) as OpenParagraph) : this.#outerHidden()
  }

  /**
   * A `w:p` at `depth`: a paragraph opens, of the kind of text it ends up in (a cell's when it is in a cell, else a
   * block's: TextBuffer counts the output length as that text has it), with the room its text may take (what
   * limits.maxOutputChars leaves; spec §5.2, §9). The open paragraphs around it are held while it is read, and do not
   * grow until it ends, so their texts are bounded together: the outermost paragraph has the whole limit, and one
   * inside another what the room of the innermost open one (its anchor) leaves after the anchor's text so far. What is
   * held at once is then at most the limit and one character per open paragraph, however deep they nest.
   *
   * In a text box of the anchor, whose text comes after the anchor's in the output (WordprocBuilder places the box
   * right after its anchor, or at the end of the cell in a cell), that room is a lower bound on what the output leaves
   * it, as the builder's is (counting the anchor's text that follows the box would not be). Elsewhere (a `w:p` directly
   * in the anchor, which the schema does not allow, or in a table in it) the paragraph's text comes before the
   * anchor's in the output, so that room can be less than the output leaves it: when the paragraph's text is cut, the
   * output is cut too, with its warning (the anchor's text so far still comes after it), but earlier than it would be.
   */
  #openParagraph(depth: number): void {
    const outer = this.#paragraphs.at(-1)
    // An open cell of the outermost table holds every open table and paragraph inside it (a table outside its cells
    // reads no paragraph and no table).
    const cell = this.#tables[0]?.row?.cell !== undefined
    let room = this.#env.maxChars
    let text = cell ? this.#cellText : this.#blockText
    if (outer !== undefined) {
      room = Math.max(0, outer.room - outer.text.length)
      text = new TextBuffer(room, cell ? 'cell' : 'block')
    }
    this.#paragraphs.push({
      depth,
      quiet: this.#quietDepth !== 0,
      outer: this.#outerHidden(),
      room,
      text,
      pStyle: undefined,
      outline: undefined,
      numId: undefined,
      ilvl: undefined,
      mark: { vanish: undefined, specVanish: undefined },
      deleted: false,
      dropCap: undefined,
      hidden: false,
    })
  }

  /**
   * An element `name` at `depth` of a namespace other than `w`, in a paragraph or where blocks go (`context`): an
   * equation, an equation paragraph, a graphic that holds content that is not extracted, a SmartArt frame, an OLE
   * object of a `w:object`, a picture (an `a:blip`, a `v:imagedata` outside a `w:object`), the text body of a
   * DrawingML shape (#startBody) or a VML WordArt (#wordArt). Any other is read through.
   */
  #foreign(name: XmlName, attrs: XmlAttrs, depth: number, context: Context): void {
    const local = name.local
    if (name.ns === NS.m) {
      if (local === 'oMath') {
        if (context === 'paragraph' && this.#writes()) {
          this.#math = new OmmlLinearizer(this.#env.maxChars, 'block')
          this.#mathDepth = depth
        } else this.#skipDepth = depth
      } else if (local === 'oMathPara' && context === 'paragraph')
        this.#mathPara ??= { depth, paragraph: this.#paragraphs.at(-1) as OpenParagraph, written: false }
    } else if (name.ns === NS.a && local === 'graphicData') {
      const kind = unsupportedKind(lastSegment(attrs.get('uri')))
      // An OLE graphic in a `w:object` is that object's: it is reported once with it.
      if (kind === 'ole' && this.#objects.length > 0) this.#oleObject(context)
      else if (kind !== undefined) this.#unsupported(kind, context)
    } else if (name.ns === NS.a && local === 'txBody') this.#startBody(depth, context)
    else if (name.ns === NS.dgm && local === 'relIds') this.#smartArt(attrs.get('dm', NS.r), context)
    else if (name.ns === NS.o && local === 'OLEObject') this.#oleObject(context)
    else if (name.ns === NS.v && local === 'textpath') this.#wordArt(attrs.get('string'), context)
    else if (
      (name.ns === NS.a && local === 'blip') ||
      (name.ns === NS.v && local === 'imagedata' && this.#objects.length === 0)
    )
      this.#unsupported('image', context)
  }

  /**
   * An `a:txBody` at `depth` in `context` (DOCX-13): read as a text box where text is written, its subtree skipped
   * elsewhere. Each `a:p` is a plain paragraph of the box (no bullet, no level); hidden as content there is
   * (#hiddenAt), then written only with include.hidden and counted either way.
   */
  #startBody(depth: number, context: Context): void {
    if (!this.#writes()) {
      this.#skipDepth = depth
      return
    }
    const hidden = this.#hiddenAt(context)
    const shown = !hidden || this.#env.includeHidden
    this.#sink.beginTextBox()
    this.#body = new TextBodyReader(
      (p) =>
        this.#sink.paragraph(shown ? p.text : '', PARAGRAPH, hidden && hasText(p.text) ? { hidden: true } : undefined),
      this.#env.maxChars,
      'block',
    )
    this.#bodyDepth = depth
  }

  /**
   * A `v:textpath` in `context` whose `string` is `text` (VML WordArt, a watermark): where text is written and `text`
   * has a character the output keeps, a text box of one plain paragraph; hidden as content there is (#hiddenAt), then
   * written only with include.hidden and counted either way. One without a string (that of a `v:shapetype`) gives
   * nothing.
   */
  #wordArt(text: string | undefined, context: Context): void {
    if (text === undefined || !hasText(text) || !this.#writes()) return
    const hidden = this.#hiddenAt(context)
    this.#sink.beginTextBox()
    this.#sink.paragraph(
      hidden && !this.#env.includeHidden ? '' : this.#held(text),
      PARAGRAPH,
      hidden ? { hidden: true } : undefined,
    )
    this.#sink.endTextBox()
  }

  /**
   * The open `m:oMath` has ended: its text is written to its paragraph (#write), after a space when it is one of the
   * equations of the paragraph's open `m:oMathPara` and an earlier one wrote text.
   */
  #endMath(): void {
    const text = (this.#math as OmmlLinearizer).text()
    this.#math = undefined
    this.#mathDepth = 0
    if (text === '') return
    const para = this.#mathPara
    if (para !== undefined && para.paragraph === this.#paragraphs.at(-1)) {
      if (para.written) this.#write(' ')
      para.written = true
    }
    this.#write(text)
  }

  /**
   * An element `name` at `depth` of the open equation, of a namespace other than `m` and not excluded: read through,
   * but for content controls, read as outside equations (see the class). A `w:sdt` opens one; of the innermost open
   * one, its own `w:sdtPr` gives its first `w:showingPlcHdr` (isOn), whether it has a `w14:checkbox` and that one's
   * first `w14:checked` (isOn); its own `w:sdtContent` is skipped whole when it is a placeholder's or a checkbox's.
   */
  #mathElement(name: XmlName, attrs: XmlAttrs, depth: number): void {
    const w = name.ns === NS.w
    const local = name.local
    if (w && local === 'sdt') {
      this.#mathControls.push({ depth, placeholder: undefined, checkbox: false, checked: undefined })
      return
    }
    const control = this.#mathControls.at(-1)
    if (control === undefined) return
    if (this.#mathProps === 0) {
      if (!w || depth !== control.depth + 1) return
      if (local === 'sdtPr') this.#mathProps = depth
      else if (local === 'sdtContent' && (control.placeholder === true || control.checkbox)) this.#skipDepth = depth
    } else if (depth === this.#mathProps + 1) {
      if (w && local === 'showingPlcHdr') control.placeholder ??= isOn(attrs.get('val', NS.w))
      else if (name.ns === NS.w14 && local === 'checkbox') {
        control.checkbox = true
        this.#mathCheckbox = depth
      }
    } else if (this.#mathCheckbox !== 0 && depth === this.#mathCheckbox + 1) {
      if (name.ns === NS.w14 && local === 'checked') control.checked ??= isOn(attrs.get('val', NS.w14))
    }
  }

  /** Gives the open equation `glyph`, a checkbox's state, as a math run of its own where the checkbox ends. */
  #mathGlyph(glyph: string): void {
    const math = this.#math as OmmlLinearizer
    math.start(MATH_RUN, NO_ATTRS)
    math.start(MATH_TEXT, NO_ATTRS)
    math.text(glyph)
    math.end(MATH_TEXT)
    math.end(MATH_RUN)
  }

  /**
   * A SmartArt frame (`dgm:relIds`) in `context` whose diagram is the target of the relationship `relId`: the first
   * frame of a diagram of env.smartArt plays its texts as a text box, a plain paragraph each, where text is written;
   * hidden as content there is (#hiddenAt), then written only with include.hidden and counted either way.
   */
  #smartArt(relId: string | undefined, context: Context): void {
    if (relId === undefined || this.#played.has(relId)) return
    const texts = this.#env.smartArt.get(relId)
    if (texts === undefined) return
    this.#played.add(relId)
    if (!this.#writes()) return
    const hidden = this.#hiddenAt(context)
    const shown = !hidden || this.#env.includeHidden
    this.#sink.beginTextBox()
    // The texts are normalized and not empty (readSmartArt): each counts when it is hidden.
    for (const text of texts) this.#sink.paragraph(shown ? text : '', PARAGRAPH, { hidden })
    this.#sink.endTextBox()
  }

  /**
   * An altChunk (`w:altChunk`) in `context`, which names the chunk `relId` (see the class): with env.chunks
   * 'unsupported' it is reported; else a chunk of env.chunks plays at its first reference, where text is written. A
   * recording that was cut makes the reader drain, then stop the output (see the class), unless the replay stopped it
   * already (StopReading passes through).
   */
  #altChunk(relId: string | undefined, context: Context): void {
    const chunks = this.#env.chunks
    if (chunks === 'unsupported') {
      this.#unsupported('altchunk', context)
      return
    }
    if (relId === undefined || this.#chunksPlayed.has(relId)) return
    const chunk = chunks.get(relId)
    if (chunk === undefined) return
    this.#chunksPlayed.add(relId)
    if (chunk.kind === 'unsupported') this.#unsupported('altchunk', context)
    if (chunk.kind !== 'events' || !this.#writes()) return
    const hidden = this.#hiddenAt(context)
    replay(chunk.events, hidden ? new HiddenSink(this.#sink, this.#env.includeHidden) : this.#sink)
    if (chunk.cut === undefined) return
    this.#drain = chunk.cut
    this.#drainKeep = this.#boxes.at(-1)?.depth ?? 0
    this.#stopWhenDrained()
  }

  /**
   * Content of `kind` that is not extracted, met in `context`: reported (env.warn) where text is written (#writes),
   * unless it is hidden as content there is (#hiddenAt) and include.hidden is off.
   */
  #unsupported(kind: WarningKind, context: Context): void {
    if (this.#writes() && (this.#env.includeHidden || !this.#hiddenAt(context))) this.#env.warn(kind)
  }

  /** What makes the innermost open `w:object` an OLE object, in `context`: reported once per object (#unsupported). */
  #oleObject(context: Context): void {
    const object = this.#objects.at(-1)
    if (object === undefined || object.ole) return
    object.ole = true
    this.#unsupported('ole', context)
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
    else if (local === 'sectPr' && depth === this.#storyDepth + 1 && this.#env.root === 'document') {
      // A section of the body: its sectPr is a child of w:body.
      this.#properties = 'section'
      this.#sectionCount++
    }
  }

  /** An element `level` levels inside (1: a child of) the open property container that is read. */
  #property(name: XmlName, attrs: XmlAttrs, level: number): void {
    if (level === 1) this.#inner = undefined
    else if (this.#inner === undefined) return
    if (this.#properties === 'paragraph') {
      if (level === 1) this.#paragraphProperty(name, attrs)
      else if (level === 2) this.#paragraphInner(name, attrs)
    } else if (this.#properties === 'section') {
      if (level === 1) this.#reference(name, attrs)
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
    else if (name.local === 'sectPr' && this.#env.root === 'document') {
      // A section of the body, wherever the paragraph is.
      this.#inner = 'section'
      this.#sectionCount++
    }
  }

  /**
   * A child of the `w:numPr`, of the `w:rPr` (the mark) or of the `w:sectPr` of the innermost open paragraph's own
   * `w:pPr`. A `w:del` or `w:moveFrom` of the mark is an excluded subtree: start() sees it.
   */
  #paragraphInner(name: XmlName, attrs: XmlAttrs): void {
    if (name.ns !== NS.w) return
    const paragraph = this.#paragraphs.at(-1) as OpenParagraph
    if (this.#inner === 'section') this.#reference(name, attrs)
    else if (this.#inner === 'mark') readToggle(paragraph.mark, name.local, attrs.get('val', NS.w))
    else if (name.local === 'numId') paragraph.numId ??= attrs.get('val', NS.w)
    else if (name.local === 'ilvl') paragraph.ilvl ??= numberingLevel(attrs.get('val', NS.w))
  }

  /**
   * A child `name` of the open `w:sectPr` of the body: a header or footer reference of its section is collected when it
   * names a part of its kind, unless an earlier one has its kind, type and `r:id`; when it leads nowhere, only if it
   * comes before the one of its kind held so far in reading order, which it then replaces (see the class).
   */
  #reference(name: XmlName, attrs: XmlAttrs): void {
    if (name.ns !== NS.w) return
    if (name.local === 'titlePg') {
      this.#titlePg ??= isOn(attrs.get('val', NS.w))
      return
    }
    const kind = name.local === 'headerReference' ? 'header' : name.local === 'footerReference' ? 'footer' : undefined
    if (kind === undefined) return
    const type = REFERENCE_TYPES.get(attrs.get('type', NS.w) ?? 'default') ?? 'default'
    const id = attrs.get('id', NS.r) ?? ''
    // A section's own first reference replaces the one in force, whether it names a part or not (see #endSection).
    if (type === 'first') this.#ownFirst[kind] ??= detach(id)
    const section = this.#sectionCount - 1
    if (this.#env.sectionKind(id) !== kind) {
      // Sections only grow, so one held from an earlier section comes first; within a section, by type, then the first.
      const held = this.#nowhere[kind]
      if (held !== undefined && (held.section < section || TYPE_ORDER[held.type] <= TYPE_ORDER[type])) return
      // At most twice per kind (even, then default, then first in one section): a cheap search.
      if (held !== undefined) this.#sections.splice(this.#sections.indexOf(held), 1)
      const ref: SectionRef = { kind, type, relId: detach(id), section }
      this.#nowhere[kind] = ref
      this.#sections.push(ref)
      return
    }
    // Held after the part is read: detached (decision 26), so neither it nor its key keeps a larger string alive.
    const relId = detach(id)
    // The kind and the type hold no space: the key is unambiguous.
    const key = `${kind} ${type} ${relId}`
    if (this.#references.has(key)) return
    this.#references.add(key)
    this.#sections.push({ kind, type, relId, section })
  }

  /**
   * The end of the open `w:sectPr` of the body (DOCX-9): its own `first` references come in force, and when its
   * `w:titlePg` is on, the one in force of each kind is shown if it names a part of its kind (ECMA-376 Part 1 §17.10.5,
   * §17.10.6). What #shownFirst holds is bounded by the main part's header and footer relationships.
   */
  #endSection(): void {
    for (const kind of SECTION_KINDS) {
      const own = this.#ownFirst[kind]
      // Looked up once, as it comes in force: the sections that inherit it cost no more (the same work once).
      if (own !== undefined) this.#first[kind] = { id: own, names: this.#env.sectionKind(own) === kind, shown: false }
      const first = this.#first[kind]
      if (this.#titlePg === true && first?.names === true && !first.shown) {
        first.shown = true
        this.#shownFirst.add(`${kind} ${first.id}`)
      }
    }
    this.#titlePg = undefined
    this.#ownFirst = {}
  }

  /** A child of the innermost open run's own `w:rPr`: its first `w:rFonts` names its symbol fonts, if any (DOCX-8). */
  #runProperty(name: XmlName, attrs: XmlAttrs): void {
    if (name.ns !== NS.w) return
    const run = this.#runs.at(-1) as OpenRun
    if (name.local === 'rFonts') {
      if (run.fontRead) return
      run.fontRead = true
      const ascii = attrs.get('ascii', NS.w)
      const hAnsi = attrs.get('hAnsi', NS.w)
      run.asciiSymbols = symbolFont(ascii)
      // Each name is lowered once for the run; one that both attributes give, once.
      run.hAnsiSymbols = hAnsi === ascii ? run.asciiSymbols : symbolFont(hAnsi)
    } else readFormat(run, name.local, attrs)
  }

  /**
   * The text of a `w:t` as its run shows it (DOCX-8): through the symbol fonts of the innermost open run, each for the
   * characters of its range, when that run is in the innermost open paragraph (symbolsIn); else as it is.
   */
  #symbols(text: string): string {
    const run = this.#runs.at(-1)
    const paragraph = this.#paragraphs.at(-1)
    if (run === undefined || paragraph === undefined || run.depth <= paragraph.depth) return text
    if (run.asciiSymbols === undefined && run.hAnsiSymbols === undefined) return text
    return symbolsIn(run.asciiSymbols, run.hAnsiSymbols, text)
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

  /**
   * A `w:fldChar` at `depth` in a paragraph, of type `type`; its content is a property container. At a field's end, the
   * text that stands for it is written; the characters of it that its instruction limit cut (FieldStack.cut) are
   * reported (env.skipped, kind 'field') when it is written where an output can show it (#write). Where fields hide
   * it, they are hidden with it (#hide: a field that never ends reports them); hidden text without include.hidden, text
   * a control does not show, or text past what an output can show (reported as cut) loses nothing more.
   */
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
      const cut = this.#fields.cut
      if (text === '' && cut === 0) return
      const writes = this.#writes()
      if (this.#write(text) && cut > 0) this.#env.skipped('field', cut)
      else if (!writes) this.#hide(cut)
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
    if (!control.checkbox || control.place === 'row') return
    if (!this.#writes()) {
      // Its state is one character of text the fields may hide (#hide).
      this.#hide(1)
      return
    }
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
    return (
      control.content ?? (control.outer || this.#env.styles.runHidden(control.format, control.format.rStyle, pStyle))
    )
  }

  /**
   * Writes the innermost open paragraph, which has ended, unless it is quiet (nothing was written to it); reading goes
   * on in the paragraph around it, if any.
   */
  #endParagraph(): void {
    const paragraph = this.#paragraphs.pop() as OpenParagraph
    // Taken in any case: the outermost paragraph's text is used again.
    const text = paragraph.text.take()
    // While draining, a paragraph that is not an anchor still read comes after the cut (see the class).
    if (paragraph.quiet || (this.#drain !== undefined && paragraph.depth > this.#drainKeep)) return
    const level = this.#env.styles.headingLevel(paragraph.pStyle, paragraph.outline)
    let kind = PARAGRAPH
    if (level !== undefined) kind = { kind: 'heading', level }
    else {
      const list = this.#listKind(paragraph)
      if (list !== undefined) kind = { kind: 'list-item', level: list.level, ordered: list.ordered }
    }
    this.#sink.paragraph(text, kind, this.#flags(paragraph, level !== undefined))
  }

  /**
   * The flags of `paragraph`, a `heading` or not (spec §8.6, DOCX-28, DOCX-31): `hidden` when it holds hidden text
   * (OpenParagraph.hidden; a hidden mark alone does not count); `joinNext` when its mark is hidden 'always'
   * (specVanish), or 'hidden' while include.hidden is off, or deleted; or when it is a drop cap. A heading does not
   * join for a hidden mark: a style separator (specVanish) makes only what precedes it the heading (ECMA-376 Part 1
   * §17.3.2.36), so the heading is a block of its own and the next paragraph is under it (DOCX-6).
   */
  #flags(paragraph: OpenParagraph, heading: boolean): ParaFlags {
    let joinNext = paragraph.deleted || (paragraph.dropCap !== undefined && DROP_CAPS.has(paragraph.dropCap))
    if (!joinNext && !heading) {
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
 * Passes the events of an altChunk in hidden content on to `sink` (see StoryReader, AltChunks): what is in the content
 * of a hidden run is hidden with it, so each paragraph that has text (hasText), or holds hidden text already, is passed
 * with `hidden` (counted once, as a paragraph of a hidden SmartArt diagram), its text kept only when `shown`
 * (include.hidden); its kind and `joinNext` are kept. Every other event is passed on as it is.
 */
class HiddenSink implements WordprocSink {
  readonly #sink: WordprocSink
  readonly #shown: boolean

  constructor(sink: WordprocSink, shown: boolean) {
    this.#sink = sink
    this.#shown = shown
  }

  paragraph(text: string, kind: ParaKind, flags?: ParaFlags): void {
    const hidden = flags?.hidden === true || hasText(text)
    this.#sink.paragraph(this.#shown ? text : '', kind, { ...flags, hidden })
  }

  beginTable(columns?: number): void {
    this.#sink.beginTable(columns)
  }

  beginRow(): void {
    this.#sink.beginRow()
  }

  beginCell(columns?: number): void {
    this.#sink.beginCell(columns)
  }

  coveredCell(columns?: number): void {
    this.#sink.coveredCell(columns)
  }

  skipCells(columns: number): void {
    this.#sink.skipCells(columns)
  }

  endCell(): void {
    this.#sink.endCell()
  }

  endRow(): void {
    this.#sink.endRow()
  }

  endTable(): void {
    this.#sink.endTable()
  }

  beginTextBox(): void {
    this.#sink.beginTextBox()
  }

  endTextBox(): void {
    this.#sink.endTextBox()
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
