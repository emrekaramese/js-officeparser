import { TextBuffer } from '../../text/normalize'
import { NS } from '../../xml/namespaces'
import { unexpectedRoot, type XmlAttrs, type XmlHandler, type XmlName } from '../../xml/parse'
import type { ParaKind, WordprocSink } from '../wordproc/builder'
import type { ListKind, Numbering } from './numbering'
import { numberingLevel, outlineLevel, type StyleSheet } from './styles'
import { symbolChar } from './sym'

/** What a StoryReader needs to know about the story part it reads. */
export interface StoryEnv {
  /** The part's name, for its errors. */
  readonly part: string
  /** The local name of the part's root element, in the `w` namespace. */
  readonly root: 'document' | 'hdr' | 'ftr' | 'footnotes' | 'endnotes' | 'comments'
  /** limits.maxOutputChars: what a paragraph's text holds is bounded by it (TextBuffer). */
  readonly maxChars: number
  /** The document's styles: they decide which paragraphs are headings, and give paragraphs their numbering. */
  readonly styles: StyleSheet
  /** The document's numbering definitions: they decide which paragraphs are list items. */
  readonly numbering: Numbering
}

/** An open `w:p`: its depth, and the properties of its own `w:pPr` read so far. */
interface OpenParagraph {
  readonly depth: number
  /** The first `w:pStyle@w:val`. */
  pStyle: string | undefined
  /** The first valid `w:outlineLvl@w:val` (see outlineLevel). */
  outline: number | undefined
  /** The first `w:numPr/w:numId@w:val`. */
  numId: string | undefined
  /** The first `w:numPr/w:ilvl@w:val` (see numberingLevel). */
  ilvl: number | undefined
}

const PARAGRAPH: ParaKind = { kind: 'paragraph' }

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
 * - Property containers (see PROPERTIES) give no text. The subtrees of EXCLUDED are skipped whole, inside property
 *   containers too. Every other element, of any namespace (`w:ins`, `w:moveTo`, `w:hyperlink`, `w:fldSimple`,
 *   `w:smartTag`, `w:customXml`, unknown wrappers), is read through (D02); the parser has already skipped the
 *   ignorable ones.
 *
 * The open paragraph's text is held in a TextBuffer, so what is held is bounded by the output limit (spec §5.2, §9).
 * A `w:p` inside an open one (in a text box) ends a paragraph of its own, of the kind its own `w:pPr` gives; the text
 * of the outer one so far goes with it. Errors of `sink` (StopReading once the output has stopped) pass through.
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
  /** The depth of the outermost open property container; 0 when there is none. */
  #propDepth = 0
  /** The open `w:p`, innermost last. */
  readonly #paragraphs: OpenParagraph[] = []
  /** The depth of the open `w:pPr` of the innermost open `w:p`; 0 when there is none. */
  #pPrDepth = 0
  /** The depth of the open `w:numPr` of that `w:pPr`; 0 when there is none. */
  #numPrDepth = 0
  /** The depth of the open `w:t`; 0 when there is none. */
  #tDepth = 0
  /** The open paragraph's text. */
  readonly #text: TextBuffer

  constructor(sink: WordprocSink, env: StoryEnv) {
    this.#sink = sink
    this.#env = env
    this.#text = new TextBuffer(env.maxChars, 'block')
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
    if (!w) return
    if (EXCLUDED.has(name.local)) {
      this.#skipDepth = depth
      return
    }
    if (this.#propDepth !== 0) {
      if (this.#pPrDepth !== 0 && depth === this.#pPrDepth + 1) this.#paragraphProperty(name.local, attrs, depth)
      else if (this.#numPrDepth !== 0 && depth === this.#numPrDepth + 1) this.#numberingProperty(name.local, attrs)
      return
    }
    if (PROPERTIES.has(name.local)) {
      this.#propDepth = depth
      const paragraph = this.#paragraphs.at(-1)
      if (name.local === 'pPr' && paragraph !== undefined && depth === paragraph.depth + 1) this.#pPrDepth = depth
      return
    }
    if (name.local === 'p') {
      this.#paragraphs.push({ depth, pStyle: undefined, outline: undefined, numId: undefined, ilvl: undefined })
      return
    }
    if (this.#paragraphs.length === 0) return
    if (name.local === 't') {
      this.#tDepth = depth
      return
    }
    const char = CHARACTERS.get(name.local)
    if (char !== undefined) this.#text.append(char)
    else if (name.local === 'sym') this.#text.append(symbolChar(attrs.get('font', NS.w), attrs.get('char', NS.w)))
  }

  end(): void {
    const depth = this.#depth--
    if (this.#skipDepth !== 0) {
      if (depth === this.#skipDepth) this.#skipDepth = 0
      return
    }
    if (depth === this.#propDepth) {
      this.#propDepth = 0
      this.#pPrDepth = 0
      this.#numPrDepth = 0
    } else if (depth === this.#numPrDepth) this.#numPrDepth = 0
    else if (depth === this.#tDepth) this.#tDepth = 0
    else if (depth === this.#storyDepth) this.#storyDepth = 0
    else if (depth === this.#paragraphs.at(-1)?.depth) this.#endParagraph()
  }

  text(text: string): void {
    if (this.#tDepth !== 0 && this.#depth === this.#tDepth) this.#text.append(text)
  }

  /** A child `w:<local>` at `depth` of the innermost open paragraph's own `w:pPr`. */
  #paragraphProperty(local: string, attrs: XmlAttrs, depth: number): void {
    const paragraph = this.#paragraphs.at(-1) as OpenParagraph
    if (local === 'pStyle') paragraph.pStyle ??= attrs.get('val', NS.w)
    else if (local === 'outlineLvl') paragraph.outline ??= outlineLevel(attrs.get('val', NS.w))
    else if (local === 'numPr') this.#numPrDepth = depth
  }

  /** A child `w:<local>` of the `w:numPr` of the innermost open paragraph's own `w:pPr`. */
  #numberingProperty(local: string, attrs: XmlAttrs): void {
    const paragraph = this.#paragraphs.at(-1) as OpenParagraph
    if (local === 'numId') paragraph.numId ??= attrs.get('val', NS.w)
    else if (local === 'ilvl') paragraph.ilvl ??= numberingLevel(attrs.get('val', NS.w))
  }

  /** Writes the innermost open paragraph, which has ended. */
  #endParagraph(): void {
    const paragraph = this.#paragraphs.pop() as OpenParagraph
    const level = this.#env.styles.headingLevel(paragraph.pStyle, paragraph.outline)
    let kind = PARAGRAPH
    if (level !== undefined) kind = { kind: 'heading', level }
    else {
      const list = this.#listKind(paragraph)
      if (list !== undefined) kind = { kind: 'list-item', level: list.level, ordered: list.ordered }
    }
    this.#sink.paragraph(this.#text.take(), kind)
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
