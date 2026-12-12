import { TextBuffer } from '../../text/normalize'
import { NS } from '../../xml/namespaces'
import { unexpectedRoot, type XmlAttrs, type XmlHandler, type XmlName } from '../../xml/parse'
import { isOn } from '../../xml/xsd'
import type { ParaKind, WordprocSink } from '../wordproc/builder'
import { checkBoxText, FieldStack } from './fields'
import type { ListKind, Numbering } from './numbering'
import { integer, numberingLevel, outlineLevel, type StyleSheet } from './styles'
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
}

/** An open `w:sdt` (a content control; DOCX-25, DOCX-26): its depth, and what its own `w:sdtPr` gives so far. */
interface OpenControl {
  readonly depth: number
  /** Whether it is inline: a `w:p` was open where it started. Else it is a block of its own. */
  readonly inline: boolean
  /** The first `w:showingPlcHdr` (isOn): its content is placeholder text. */
  placeholder: boolean | undefined
  /** Whether it has a `w14:checkbox`. */
  checkbox: boolean
  /** The first `w14:checked@w14:val` of its `w14:checkbox`s (isOn); none: unchecked. */
  checked: boolean | undefined
}

/**
 * The property containers whose content is read: the own `w:pPr` of the innermost open `w:p` (`paragraph`), the own
 * `w:sdtPr` of the innermost open `w:sdt` (`control`), and a `w:fldChar` that begins a field (`field`: its `w:ffData`).
 */
type ReadProperties = 'paragraph' | 'control' | 'field'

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
 *   that start in it, though its structure is read (the fields in it still open and close). A checkbox writes its
 *   state instead (`☒` when its first `w14:checked` is on, else `☐`): at its end, where text would be written, into
 *   the paragraph's text when it is inline (a `w:p` was open where it started), else as a plain paragraph of its own.
 * - Property containers (see PROPERTIES) give no text. The subtrees of EXCLUDED are skipped whole, inside property
 *   containers too. Every other element, of any namespace (`w:ins`, `w:moveTo`, `w:hyperlink`, `w:fldSimple`,
 *   `w:smartTag`, `w:customXml`, unknown wrappers), is read through (D02); the parser has already skipped the
 *   ignorable ones.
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
  /**
   * Whether the open child of that container is the one whose own children are read: `w:numPr` (paragraph),
   * `w14:checkbox` (control) or `w:ffData` (field).
   */
  #inner = false
  /** What the `w:ffData` of the open begin `w:fldChar` gave so far; undefined when there is none. */
  #form: FormData | undefined
  /** The open `w:p`, innermost last. */
  readonly #paragraphs: OpenParagraph[] = []
  /** The open `w:sdt`, innermost last. */
  readonly #controls: OpenControl[] = []
  /** The depth of the outermost open `w:sdtContent` whose text is not read (see the class); 0 when there is none. */
  #quietDepth = 0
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
      if (name.local === 'instrText' && this.#propDepth === 0 && this.#paragraphs.length !== 0) this.#instrDepth = depth
      return
    }
    if (this.#propDepth !== 0) {
      if (this.#properties !== undefined) this.#property(name, attrs, depth - this.#propDepth)
      return
    }
    if (!w) return
    const local = name.local
    if (PROPERTIES.has(local)) {
      this.#openProperties(local, depth)
      return
    }
    if (local === 'p') {
      const quiet = this.#quietDepth !== 0
      this.#paragraphs.push({ depth, quiet, pStyle: undefined, outline: undefined, numId: undefined, ilvl: undefined })
      return
    }
    if (local === 'sdt') {
      const inline = this.#paragraphs.length !== 0
      this.#controls.push({ depth, inline, placeholder: undefined, checkbox: false, checked: undefined })
      return
    }
    if (local === 'sdtContent') {
      this.#controlContent(depth)
      return
    }
    if (this.#paragraphs.length === 0) return
    if (local === 't') {
      this.#tDepth = depth
      return
    }
    if (local === 'fldChar') {
      this.#fieldChar(attrs.get('fldCharType', NS.w), depth)
      return
    }
    const char = CHARACTERS.get(local)
    if (char !== undefined) {
      if (this.#writes()) this.#text.append(char)
    } else if (local === 'sym' && this.#writes())
      this.#text.append(symbolChar(attrs.get('font', NS.w), attrs.get('char', NS.w)))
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
        this.#form = undefined
      } else if (this.#properties === 'field' && depth === this.#propDepth + 2) this.#endFormChoice()
      return
    }
    if (depth === this.#tDepth) this.#tDepth = 0
    else if (depth === this.#paragraphs.at(-1)?.depth) this.#endParagraph()
    else if (depth === this.#quietDepth) this.#quietDepth = 0
    else if (depth === this.#controls.at(-1)?.depth) this.#endControl()
    else if (depth === this.#storyDepth) {
      this.#storyDepth = 0
      this.#fields.reset()
    }
  }

  text(text: string): void {
    if (this.#instrDepth !== 0 && this.#depth === this.#instrDepth) this.#fields.instruction(text)
    else if (this.#tDepth !== 0 && this.#depth === this.#tDepth && this.#writes()) this.#text.append(text)
  }

  /** Whether text is written here: not in a `w:sdtContent` whose text is not read, and visible to the fields. */
  #writes(): boolean {
    return this.#quietDepth === 0 && this.#fields.visible
  }

  /** A property container `w:<local>` at `depth`, outside any other: decides what of it is read (ReadProperties). */
  #openProperties(local: string, depth: number): void {
    this.#propDepth = depth
    this.#properties = undefined
    const paragraph = this.#paragraphs.at(-1)
    const control = this.#controls.at(-1)
    if (local === 'pPr' && paragraph !== undefined && depth === paragraph.depth + 1) this.#properties = 'paragraph'
    else if (local === 'sdtPr' && control !== undefined && depth === control.depth + 1) this.#properties = 'control'
  }

  /** An element `level` levels inside (1: a child of) the open property container that is read. */
  #property(name: XmlName, attrs: XmlAttrs, level: number): void {
    if (level === 1) this.#inner = false
    else if (level === 2 && !this.#inner) return
    if (this.#properties === 'paragraph') {
      if (level === 1) this.#paragraphProperty(name, attrs)
      else if (level === 2) this.#numberingProperty(name, attrs)
    } else if (this.#properties === 'control') {
      if (level === 1) this.#controlProperty(name, attrs)
      else if (level === 2 && name.ns === NS.w14 && name.local === 'checked')
        (this.#controls.at(-1) as OpenControl).checked ??= isOn(attrs.get('val', NS.w14))
    } else if (level === 1) {
      this.#inner = name.ns === NS.w && name.local === 'ffData'
      if (this.#inner) this.#form ??= newForm()
    } else if (this.#inner && name.ns === NS.w) this.#formProperty(name.local, attrs, level)
  }

  /** A child of the innermost open paragraph's own `w:pPr`. */
  #paragraphProperty(name: XmlName, attrs: XmlAttrs): void {
    if (name.ns !== NS.w) return
    const paragraph = this.#paragraphs.at(-1) as OpenParagraph
    if (name.local === 'pStyle') paragraph.pStyle ??= attrs.get('val', NS.w)
    else if (name.local === 'outlineLvl') paragraph.outline ??= outlineLevel(attrs.get('val', NS.w))
    else if (name.local === 'numPr') this.#inner = true
  }

  /** A child of the `w:numPr` of the innermost open paragraph's own `w:pPr`. */
  #numberingProperty(name: XmlName, attrs: XmlAttrs): void {
    if (name.ns !== NS.w) return
    const paragraph = this.#paragraphs.at(-1) as OpenParagraph
    if (name.local === 'numId') paragraph.numId ??= attrs.get('val', NS.w)
    else if (name.local === 'ilvl') paragraph.ilvl ??= numberingLevel(attrs.get('val', NS.w))
  }

  /** A child of the innermost open control's own `w:sdtPr`. */
  #controlProperty(name: XmlName, attrs: XmlAttrs): void {
    const control = this.#controls.at(-1) as OpenControl
    if (name.ns === NS.w && name.local === 'showingPlcHdr') control.placeholder ??= isOn(attrs.get('val', NS.w))
    else if (name.ns === NS.w14 && name.local === 'checkbox') {
      control.checkbox = true
      this.#inner = true
    }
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
      if (text !== '' && this.#writes()) this.#text.append(text)
    }
  }

  /** A `w:sdtContent` at `depth`: when it is the innermost open control's, its text is read or not (see the class). */
  #controlContent(depth: number): void {
    const control = this.#controls.at(-1)
    if (this.#quietDepth !== 0 || control === undefined || depth !== control.depth + 1) return
    if (control.placeholder === true || control.checkbox) this.#quietDepth = depth
  }

  /** The innermost open control has ended: a checkbox writes its state where text would be written. */
  #endControl(): void {
    const control = this.#controls.pop() as OpenControl
    if (!control.checkbox || !this.#writes()) return
    const text = checkBoxText(control.checked === true)
    if (control.inline) this.#text.append(text)
    else this.#sink.paragraph(text, PARAGRAPH)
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
