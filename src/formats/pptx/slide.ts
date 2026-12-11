import type { ResolvedOptions, Source, WarningKind } from '../../api/types'
import {
  type AddResult,
  type BlockSink,
  cellHasText,
  createProbe,
  type ResultBuilder,
  StopReading,
  type TextBlock,
} from '../../core/result'
import type { OpcPackage } from '../../opc/package'
import { normalizeText } from '../../text/normalize'
import { NS } from '../../xml/namespaces'
import { unexpectedRoot, type XmlAttrs, type XmlHandler, type XmlName } from '../../xml/parse'
import { isTrue } from '../../xml/xsd'
import { type DmlParagraph, TextBodyReader } from '../drawingml/text-body'
import { TableReader } from './table'

// One slide or notes slide part (spec §8.2, §8.6): its shapes in shape-tree order become blocks as soon as they are
// read.

/** What a slide is read with. */
export interface SlideCtx {
  /** The slide's 1-based position in `p:sldIdLst` (spec §7.2). */
  readonly slide: number
  readonly include: ResolvedOptions['include']
  /** Per extraction: the keys (see partKey) of the parts read so far: slides, notes, SmartArt data and drawings. */
  readonly seen: Set<string>
  /** Per extraction: the keys (see partKey) of the notes slides read into a probe for an excluded hidden slide. */
  readonly probed: Set<string>
}

/** What readSlide learns while it reads; filled even when reading fails or stops, so the caller can read it. */
export interface SlideState {
  /** `p:sld@show` is '0' or 'false'. */
  hidden: boolean
  /** The normalized text of the first title added. */
  title: string | undefined
  /** The normalized, non-empty footer (`ftr`) texts; none are read when include.headersFooters is off. */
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
  await pkg.parse(part, new SlideReader(part, 'slide', ctx, out, state, pkg.ctx.limits.maxCells))
}

/**
 * Reads the notes slide `part` of the slide `ctx.slide` and adds a `paragraph` per `a:p` of its `body` placeholders
 * to `sink`, each as soon as it is read, with `part: 'notes'`, the slide's `hidden` and an empty `path` (spec §8.2;
 * the caller sets the slide's path once the slide and its notes are read). Nothing else of the notes slide is read:
 * not its other placeholders, text boxes, tables or graphic frames. Hidden shapes follow the slide's rules (see
 * SlideReader) by `sink.includeHidden`, so a probe sees them. Throws StopReading when `sink` stops, CORRUPT when the
 * root element is not `p:notes`, and the errors of `pkg.parse`.
 */
export async function readNotes(
  pkg: OpcPackage,
  part: string,
  ctx: SlideCtx,
  hidden: boolean,
  sink: BlockSink,
): Promise<void> {
  const state: SlideState = { hidden, title: undefined, footers: [], probeFound: false }
  await pkg.parse(part, new SlideReader(part, 'notes', ctx, sink, state, pkg.ctx.limits.maxCells))
}

/** The kind of part a SlideReader reads, which is also the `part` of the blocks it adds. */
type PartKind = 'slide' | 'notes'

/** How the paragraphs of a shape become blocks or slide state. */
type TextRole =
  | 'title' // one heading at the end of the shape, its paragraphs joined with ' '
  | 'paragraphs' // a paragraph per a:p: a subtitle, the body of a notes slide
  | 'body' // a list item per a:p, a paragraph with a:buNone
  | 'textBox' // a list item per a:p with a:buChar or a:buAutoNum, else a paragraph
  | 'footer' // its text goes to state.footers
  | 'none' // not read: date, slide number, a footer with include.headersFooters off; on a notes slide, all but the body

/**
 * The role of a shape's text on a part of `kind`: `placeholder` is its `p:ph@type` ('obj' when the type is absent),
 * undefined for none. `footers` is include.headersFooters: when it is off, a footer is not read either.
 */
function roleOf(kind: PartKind, placeholder: string | undefined, footers: boolean): TextRole {
  if (kind === 'notes') return placeholder === 'body' ? 'paragraphs' : 'none'
  switch (placeholder) {
    case 'title':
    case 'ctrTitle':
      return 'title'
    case 'subTitle':
      return 'paragraphs'
    case 'body':
    case 'obj':
      return 'body'
    case 'dt':
    case 'sldNum':
      return 'none'
    case 'ftr':
      return footers ? 'footer' : 'none'
    default:
      return 'textBox'
  }
}

/** The last path segment of a URI: what follows its last '/'. */
function lastSegment(uri: string | undefined): string | undefined {
  const s = uri?.trim()
  return s?.slice(s.lastIndexOf('/') + 1)
}

/**
 * The content a graphic frame holds that is reported as not extracted (UNSUPPORTED_CONTENT), by the last path segment
 * of its `a:graphicData@uri`; undefined for any other content.
 */
function unsupportedKind(segment: string | undefined): WarningKind | undefined {
  switch (segment) {
    case 'chart':
    case 'chartex':
      return 'chart'
    case 'ole':
      return 'ole'
    default:
      return undefined
  }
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
 * `p:sp` and the table of each `p:graphicFrame` whose `a:graphicData@uri` ends in the path segment `table` (a `table`
 * block, spec §7.1). A frame whose uri ends in `chart` or `chartex` (a chart) or `ole` (an OLE object) adds an
 * UNSUPPORTED_CONTENT warning for the part, unless it is hidden content the sink leaves out; a picture adds nothing.
 * Other shapes and everything outside the tree are skipped; a root other than `p:sld` throws CORRUPT. A state machine
 * over the element depth: it keeps the open shape or frame and the depths of the open groups, never recurses over
 * nesting.
 *
 * A notes slide (`kind` 'notes') is walked the same way from `p:notes/p:cSld/p:spTree` (a root other than `p:notes`
 * throws CORRUPT), but only the text bodies of its `body` placeholders are read (see roleOf); its graphic frames are
 * skipped.
 *
 * Hidden shapes (`p:cNvPr@hidden`; graphic frames too): what is added depends on the sink's includeHidden, not on the
 * options, so a probe sees them. A hidden shape, frame or group that produces text is counted once, when the
 * outermost hidden one ends, except on a hidden slide, where the slide is what is counted (spec §8.6). Date and
 * slide-number placeholders are never read, hidden or not (nor footers when include.headersFooters is off), and a
 * hidden footer is never counted.
 */
class SlideReader implements XmlHandler {
  readonly #part: string
  readonly #kind: PartKind
  readonly #ctx: SlideCtx
  readonly #state: SlideState
  /** limits.maxCells, which bounds what a TableReader keeps. */
  readonly #maxCells: number
  /** The sink given, or a probe once the root shows the slide is hidden and not included. */
  #sink: BlockSink
  /** Whether #sink is the probe of an excluded hidden slide (see SlideState.probeFound). */
  #probing = false
  /** The number of open elements. */
  #depth = 0
  /** The depth of the outermost open element whose subtree is skipped; 0 when there is none. */
  #skipDepth = 0
  /** The depths of the open `p:sld/p:cSld` and `p:sld/p:cSld/p:spTree`; 0 when not open. */
  #cSldDepth = 0
  #treeDepth = 0
  /** The depths of the open groups, innermost last. */
  readonly #groups: number[] = []
  /** The open `p:nvSpPr`, `p:nvGraphicFramePr` or `p:nvGrpSpPr` of the open shape, frame or group; 0 when none is. */
  #nvDepth = 0
  #shape: OpenShape | undefined = undefined
  /** The depth of the open `p:graphicFrame`; 0 when none is open. */
  #frameDepth = 0
  /** The reader of the text body or table being read, which gets the events inside its element, and its depth. */
  #inner: TextBodyReader | TableReader | undefined = undefined
  #innerDepth = 0
  /** The depth of the outermost open hidden shape, frame or group; 0 when there is none. */
  #hiddenDepth = 0
  /** Whether that hidden shape, frame or group has produced text. */
  #hiddenText = false

  constructor(part: string, kind: PartKind, ctx: SlideCtx, sink: BlockSink, state: SlideState, maxCells: number) {
    this.#part = part
    this.#kind = kind
    this.#ctx = ctx
    this.#state = state
    this.#maxCells = maxCells
    this.#sink = sink
  }

  start(name: XmlName, attrs: XmlAttrs): void {
    const depth = ++this.#depth
    if (this.#skipDepth !== 0) return
    if (this.#inner !== undefined) {
      this.#inner.start(name, attrs)
      return
    }
    const p = name.ns === NS.p
    if (depth === 1) {
      if (!p || name.local !== (this.#kind === 'slide' ? 'sld' : 'notes')) throw unexpectedRoot(name, this.#part)
      if (this.#kind === 'slide') this.#startSlide(attrs)
    } else if (this.#treeDepth === 0) {
      // Above the shape tree: p:sld/p:cSld/p:spTree (p:notes/p:cSld/p:spTree on a notes slide).
      if (p && depth === 2 && name.local === 'cSld') this.#cSldDepth = depth
      else if (p && depth === 3 && this.#cSldDepth !== 0 && name.local === 'spTree') this.#treeDepth = depth
      else this.#skipDepth = depth
    } else if (this.#nvDepth !== 0) {
      this.#startInNv(name, attrs, depth)
    } else if (this.#shape !== undefined) {
      this.#startInShape(name, depth)
    } else if (this.#frameDepth !== 0) {
      this.#startInFrame(name, attrs, depth)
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
    if (this.#inner !== undefined) {
      if (depth !== this.#innerDepth) this.#inner.end(name)
      else {
        const inner = this.#inner
        this.#inner = undefined
        if (inner instanceof TableReader) this.#endTable(inner)
      }
      return
    }
    if (depth === this.#nvDepth) this.#nvDepth = 0
    else if (depth === this.#shape?.depth) this.#endShape(this.#shape)
    else if (depth === this.#frameDepth) this.#frameDepth = 0
    else if (depth === this.#groups.at(-1)) this.#groups.pop()
    else if (depth === this.#treeDepth) this.#treeDepth = 0
    else if (depth === this.#cSldDepth) this.#cSldDepth = 0
    if (depth === this.#hiddenDepth) this.#endHidden()
  }

  text(text: string): void {
    if (this.#skipDepth === 0) this.#inner?.text(text)
  }

  #startSlide(attrs: XmlAttrs): void {
    const show = attrs.get('show')?.trim()
    if (show === '0' || show === 'false') {
      this.#state.hidden = true
      if (!this.#ctx.include.hidden) {
        this.#sink = createProbe()
        this.#probing = true
      }
    }
  }

  /** A direct child of the tree or of a group. */
  #startInGroup(name: XmlName, depth: number): void {
    if (name.ns === NS.p) {
      switch (name.local) {
        case 'sp':
          this.#shape = { depth, placeholder: undefined, role: 'textBox', texts: [] }
          return
        case 'graphicFrame':
          if (this.#kind === 'notes') break
          this.#frameDepth = depth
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

  /** Inside the `p:nvSpPr`, `p:nvGraphicFramePr` or `p:nvGrpSpPr` of the open shape, frame or group. */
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
      shape.role = roleOf(this.#kind, shape.placeholder, this.#ctx.include.headersFooters)
      if (shape.role !== 'none') {
        this.#inner = new TextBodyReader((paragraph) => this.#paragraph(shape, paragraph))
        this.#innerDepth = depth
        return
      }
    }
    this.#skipDepth = depth
  }

  /**
   * Inside the open `p:graphicFrame`: its `p:nvGraphicFramePr`, `a:graphic/a:graphicData`, and `a:tbl` when the
   * graphicData holds a table. A graphicData that holds a chart or an OLE object is reported (see #warnUnsupported).
   * Every other element is skipped, so the parent of each element seen here is known from its depth.
   */
  #startInFrame(name: XmlName, attrs: XmlAttrs, depth: number): void {
    const frame = this.#frameDepth
    if (name.ns === NS.p && name.local === 'nvGraphicFramePr' && depth === frame + 1) {
      this.#nvDepth = depth
      return
    }
    if (name.ns === NS.a) {
      if (name.local === 'graphic' && depth === frame + 1) return
      if (name.local === 'graphicData' && depth === frame + 2) {
        const segment = lastSegment(attrs.get('uri'))
        if (segment === 'table') return
        const kind = unsupportedKind(segment)
        if (kind !== undefined) this.#warnUnsupported(kind)
      } else if (name.local === 'tbl' && depth === frame + 3) {
        this.#inner = new TableReader(this.#maxCells)
        this.#innerDepth = depth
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
      case 'paragraphs':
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

  /** See #admit. */
  #emit(block: TextBlock): AddResult | undefined {
    return this.#admit(
      () => normalizeText(block.text) !== '',
      () => this.#sink.add(block),
    )
  }

  /** The table ends: its rows become a `table` block (see #admit). */
  #endTable(reader: TableReader): void {
    const rows = reader.rows()
    this.#admit(
      () => rows.some((row) => row.some(cellHasText)),
      () => this.#sink.addTable({ rows, path: [], source: this.#source() }),
    )
  }

  /**
   * Adds a block with `add` unless it is hidden and the sink does not include hidden content; notes whether hidden
   * content produced text (`producesText`). Returns the add result, undefined when the block was left out. Throws
   * StopReading on 'stopped'.
   */
  #admit(producesText: () => boolean, add: () => AddResult): AddResult | undefined {
    if (this.#hiddenDepth !== 0) {
      if (!this.#hiddenText && producesText()) this.#hiddenText = true
      if (!this.#sink.includeHidden) return undefined
    }
    const result = add()
    if (result === 'stopped') {
      if (this.#probing) this.#state.probeFound = true
      throw new StopReading()
    }
    return result
  }

  /**
   * A frame of content that is not extracted: one UNSUPPORTED_CONTENT warning per part and kind, counted. Hidden
   * content the sink leaves out is not reported, and a probe reports nothing.
   */
  #warnUnsupported(kind: WarningKind): void {
    if (this.#hiddenDepth === 0 || this.#sink.includeHidden) this.#sink.warnUnsupported(this.#part, kind)
  }

  /** The outermost hidden shape, frame or group ends. */
  #endHidden(): void {
    if (this.#hiddenText && !this.#state.hidden) this.#sink.countHidden('shapes')
    this.#hiddenDepth = 0
    this.#hiddenText = false
  }

  #source(): Source {
    return { format: 'pptx', slide: this.#ctx.slide, hidden: this.#state.hidden, part: this.#kind }
  }
}

function paragraph(p: DmlParagraph, source: Source): TextBlock {
  return { kind: 'paragraph', text: p.text, path: [], source }
}

function listItem(p: DmlParagraph, source: Source): TextBlock {
  return { kind: 'list-item', level: p.level, ordered: p.bullet === 'autonum', text: p.text, path: [], source }
}
