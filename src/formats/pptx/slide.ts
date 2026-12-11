import type { ResolvedOptions, Source } from '../../api/types'
import {
  type AddResult,
  type BlockSink,
  createProbe,
  type ResultBuilder,
  StopReading,
  type TextBlock,
} from '../../core/result'
import type { OpcPackage } from '../../opc/package'
import { normalizeText } from '../../text/normalize'
import { NS } from '../../xml/namespaces'
import { unexpectedRoot, type XmlAttrs, type XmlHandler, type XmlName } from '../../xml/parse'
import { type DmlParagraph, TextBodyReader } from '../drawingml/text-body'

// One slide part (spec §8.2, §8.6): its shapes in shape-tree order become blocks as soon as they are read.

/** What a slide is read with. */
export interface SlideCtx {
  /** The slide's 1-based position in `p:sldIdLst` (spec §7.2). */
  readonly slide: number
  readonly include: ResolvedOptions['include']
  /** Per extraction: the keys (see partKey) of the parts read so far: slides, notes, SmartArt data and drawings. */
  readonly seen: Set<string>
}

/** What readSlide learns while it reads; filled even when reading fails or stops, so the caller can read it. */
export interface SlideState {
  /** `p:sld@show` is '0' or 'false'. */
  hidden: boolean
  /** The normalized text of the first title added. */
  title: string | undefined
  /** The normalized, non-empty footer (`ftr`) texts. */
  footers: string[]
  /** On an excluded hidden slide: whether a block that produces text was found. */
  probeFound: boolean
}

/**
 * Reads the slide `part` and adds its blocks to `out`, each as soon as it is read, with an empty `path` (the caller
 * sets the slide's path once the slide is read). A hidden slide that is not included is read into a probe instead,
 * which stops at the first block that produces text (`state.probeFound`). Throws StopReading when the output (or the
 * probe) stops, CORRUPT when the root element is not `p:sld`, and the errors of `pkg.parse`.
 */
export async function readSlide(
  pkg: OpcPackage,
  part: string,
  ctx: SlideCtx,
  out: ResultBuilder,
  state: SlideState,
): Promise<void> {
  await pkg.parse(part, new SlideReader(part, ctx, out, state))
}

/** How the paragraphs of a shape become blocks or slide state. */
type TextRole =
  | 'title' // one heading at the end of the shape, its paragraphs joined with ' '
  | 'subTitle' // a paragraph per a:p
  | 'body' // a list item per a:p, a paragraph with a:buNone
  | 'textBox' // a list item per a:p with a:buChar or a:buAutoNum, else a paragraph
  | 'footer' // its text goes to state.footers
  | 'none' // not read: date and slide number

/** The role of a shape's text: `placeholder` is its `p:ph@type` ('obj' when the type is absent), undefined for none. */
function roleOf(placeholder: string | undefined): TextRole {
  switch (placeholder) {
    case 'title':
    case 'ctrTitle':
      return 'title'
    case 'subTitle':
      return 'subTitle'
    case 'body':
    case 'obj':
      return 'body'
    case 'dt':
    case 'sldNum':
      return 'none'
    case 'ftr':
      return 'footer'
    default:
      return 'textBox'
  }
}

/** An xsd:boolean attribute that is true. */
const isTrue = (value: string | undefined): boolean => {
  const v = value?.trim()
  return v === '1' || v === 'true'
}

/** The open `p:sp`. */
interface OpenShape {
  readonly depth: number
  /** Its `p:ph@type`; undefined when it is no placeholder. */
  placeholder: string | undefined
  role: TextRole
  /** The paragraph texts of a title or a footer, kept until the shape ends. */
  readonly texts: string[]
}

/**
 * Walks `p:sld/p:cSld/p:spTree` in document order (z-order), into `p:grpSp` groups, and reads the text body of each
 * `p:sp`. Other shapes and everything outside the tree are skipped; a root other than `p:sld` throws CORRUPT. A
 * state machine over the element depth: it keeps the open shape and the depths of the open groups, never recurses
 * over nesting.
 *
 * Hidden shapes (`p:cNvPr@hidden`): what is added depends on the sink's includeHidden, not on the options, so a probe
 * sees them. A hidden shape or group that produces text is counted once, when the outermost hidden one ends, except
 * on a hidden slide, where the slide is what is counted (spec §8.6). Date and slide-number placeholders are never
 * read, hidden or not, and a hidden footer is never counted.
 */
class SlideReader implements XmlHandler {
  readonly #part: string
  readonly #ctx: SlideCtx
  readonly #out: ResultBuilder
  readonly #state: SlideState
  /** `out`, or a probe once the root shows the slide is hidden and not included. */
  #sink: BlockSink
  /** The number of open elements. */
  #depth = 0
  /** The depth of the outermost open element whose subtree is skipped; 0 when there is none. */
  #skipDepth = 0
  /** The depths of the open `p:sld/p:cSld` and `p:sld/p:cSld/p:spTree`; 0 when not open. */
  #cSldDepth = 0
  #treeDepth = 0
  /** The depths of the open groups, innermost last. */
  readonly #groups: number[] = []
  /** The open `p:nvSpPr` or `p:nvGrpSpPr` of the open shape or group; 0 when none is open. */
  #nvDepth = 0
  #shape: OpenShape | undefined = undefined
  /** The text body being read and its depth. */
  #body: TextBodyReader | undefined = undefined
  #bodyDepth = 0
  /** The depth of the outermost open hidden shape or group; 0 when there is none. */
  #hiddenDepth = 0
  /** Whether that hidden shape or group has produced text. */
  #hiddenText = false

  constructor(part: string, ctx: SlideCtx, out: ResultBuilder, state: SlideState) {
    this.#part = part
    this.#ctx = ctx
    this.#out = out
    this.#state = state
    this.#sink = out
  }

  start(name: XmlName, attrs: XmlAttrs): void {
    const depth = ++this.#depth
    if (this.#skipDepth !== 0) return
    if (this.#body !== undefined) {
      this.#body.start(name, attrs)
      return
    }
    const p = name.ns === NS.p
    if (depth === 1) {
      if (!p || name.local !== 'sld') throw unexpectedRoot(name, this.#part)
      this.#startSlide(attrs)
    } else if (this.#treeDepth === 0) {
      // Above the shape tree: p:sld/p:cSld/p:spTree.
      if (p && depth === 2 && name.local === 'cSld') this.#cSldDepth = depth
      else if (p && depth === 3 && this.#cSldDepth !== 0 && name.local === 'spTree') this.#treeDepth = depth
      else this.#skipDepth = depth
    } else if (this.#nvDepth !== 0) {
      this.#startInNv(name, attrs, depth)
    } else if (this.#shape !== undefined) {
      this.#startInShape(name, depth)
    } else {
      this.#startInGroup(name, depth)
    }
  }

  end(name: XmlName): void {
    const depth = this.#depth--
    if (this.#skipDepth !== 0) {
      if (depth === this.#skipDepth) this.#skipDepth = 0
      return
    }
    if (this.#body !== undefined) {
      if (depth === this.#bodyDepth) this.#body = undefined
      else this.#body.end(name)
      return
    }
    if (depth === this.#nvDepth) this.#nvDepth = 0
    else if (depth === this.#shape?.depth) this.#endShape(this.#shape)
    else if (depth === this.#groups.at(-1)) this.#groups.pop()
    else if (depth === this.#treeDepth) this.#treeDepth = 0
    else if (depth === this.#cSldDepth) this.#cSldDepth = 0
    if (depth === this.#hiddenDepth) this.#endHidden()
  }

  text(text: string): void {
    if (this.#skipDepth === 0) this.#body?.text(text)
  }

  #startSlide(attrs: XmlAttrs): void {
    const show = attrs.get('show')?.trim()
    if (show === '0' || show === 'false') {
      this.#state.hidden = true
      if (!this.#ctx.include.hidden) this.#sink = createProbe()
    }
  }

  /** A direct child of the tree or of a group. */
  #startInGroup(name: XmlName, depth: number): void {
    if (name.ns === NS.p) {
      switch (name.local) {
        case 'sp':
          this.#shape = { depth, placeholder: undefined, role: 'textBox', texts: [] }
          return
        case 'grpSp':
          this.#groups.push(depth)
          return
        case 'nvGrpSpPr':
          // The tree's own properties hide nothing.
          if (this.#groups.length > 0) {
            this.#nvDepth = depth
            return
          }
          break
      }
    }
    this.#skipDepth = depth
  }

  /** Inside the `p:nvSpPr` or `p:nvGrpSpPr` of the open shape or group. */
  #startInNv(name: XmlName, attrs: XmlAttrs, depth: number): void {
    if (name.ns !== NS.p) return
    if (name.local === 'cNvPr' && depth === this.#nvDepth + 1) {
      if (isTrue(attrs.get('hidden')) && this.#hiddenDepth === 0) {
        // The shape or group that owns these properties.
        this.#hiddenDepth = this.#nvDepth - 1
        this.#hiddenText = false
      }
    } else if (name.local === 'ph' && depth === this.#nvDepth + 2 && this.#shape !== undefined) {
      // p:nvSpPr/p:nvPr/p:ph
      this.#shape.placeholder = attrs.get('type')?.trim() ?? 'obj'
    }
  }

  /** A direct child of the open `p:sp`. */
  #startInShape(name: XmlName, depth: number): void {
    const shape = this.#shape as OpenShape
    if (name.ns === NS.p && name.local === 'nvSpPr') {
      this.#nvDepth = depth
      return
    }
    if (name.ns === NS.p && name.local === 'txBody') {
      // The placeholder is known: p:nvSpPr comes first.
      shape.role = roleOf(shape.placeholder)
      if (shape.role !== 'none') {
        this.#body = new TextBodyReader((paragraph) => this.#paragraph(shape, paragraph))
        this.#bodyDepth = depth
        return
      }
    }
    this.#skipDepth = depth
  }

  #paragraph(shape: OpenShape, p: DmlParagraph): void {
    switch (shape.role) {
      case 'title':
      case 'footer':
        shape.texts.push(p.text)
        return
      case 'subTitle':
        this.#emit(paragraph(p, this.#source()))
        return
      case 'body':
        this.#emit(p.bullet === 'none' ? paragraph(p, this.#source()) : listItem(p, this.#source()))
        return
      case 'textBox':
        this.#emit(
          p.bullet === 'char' || p.bullet === 'autonum' ? listItem(p, this.#source()) : paragraph(p, this.#source()),
        )
        return
    }
  }

  #endShape(shape: OpenShape): void {
    this.#shape = undefined
    if (shape.role === 'title') {
      const text = shape.texts.join(' ')
      const result = this.#emit({ kind: 'heading', level: 1, text, path: [], source: this.#source() })
      if (result === 'added' && this.#state.title === undefined) this.#state.title = normalizeText(text)
    } else if (shape.role === 'footer' && (this.#hiddenDepth === 0 || this.#sink.includeHidden)) {
      const text = normalizeText(shape.texts.join('\n'))
      if (text !== '') this.#state.footers.push(text)
    }
  }

  /**
   * Adds `block` unless it is hidden and the sink does not include hidden content; notes whether hidden content
   * produced text. Returns the add result, undefined when the block was left out. Throws StopReading on 'stopped'.
   */
  #emit(block: TextBlock): AddResult | undefined {
    if (this.#hiddenDepth !== 0) {
      if (!this.#hiddenText && normalizeText(block.text) !== '') this.#hiddenText = true
      if (!this.#sink.includeHidden) return undefined
    }
    const result = this.#sink.add(block)
    if (result === 'stopped') {
      if (this.#sink !== this.#out) this.#state.probeFound = true
      throw new StopReading()
    }
    return result
  }

  /** The outermost hidden shape or group ends. */
  #endHidden(): void {
    if (this.#hiddenText && !this.#state.hidden) this.#sink.countHidden('shapes')
    this.#hiddenDepth = 0
    this.#hiddenText = false
  }

  #source(): Source {
    return { format: 'pptx', slide: this.#ctx.slide, hidden: this.#state.hidden, part: 'slide' }
  }
}

function paragraph(p: DmlParagraph, source: Source): TextBlock {
  return { kind: 'paragraph', text: p.text, path: [], source }
}

function listItem(p: DmlParagraph, source: Source): TextBlock {
  return { kind: 'list-item', level: p.level, ordered: p.bullet === 'autonum', text: p.text, path: [], source }
}
