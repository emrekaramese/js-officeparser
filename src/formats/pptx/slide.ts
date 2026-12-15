import type { Limits, ResolvedOptions, Source, WarningKind } from '../../api/types'
import {
  type AddResult,
  type BlockSink,
  type BuilderSlot,
  cellHasText,
  createProbe,
  type ResultBuilder,
  StopReading,
  type TextBlock,
} from '../../core/result'
import type { OpcPackage } from '../../opc/package'
import { normalizeText, TextBuffer, tableLine } from '../../text/normalize'
import { NS } from '../../xml/namespaces'
import { unexpectedRoot, type XmlAttrs, type XmlHandler, type XmlName } from '../../xml/parse'
import { unwrapUnknown } from '../../xml/unwrap'
import { isTrue } from '../../xml/xsd'
import { lastSegment, unsupportedKind } from '../drawingml/graphic'
import { readSmartArt } from '../drawingml/smartart'
import { type DmlParagraph, TextBodyReader } from '../drawingml/text-body'
import { TableReader } from './table'

// One slide or notes slide part (spec §8.2, §8.6): its shapes in shape-tree order become blocks as soon as they are
// read; the text of a SmartArt frame fills the frame's place once the slide is parsed.

/** What a slide is read with. */
export interface SlideCtx {
  /** The slide's 1-based position in `p:sldIdLst` (spec §7.2). */
  readonly slide: number
  readonly include: ResolvedOptions['include']
  /**
   * Per extraction: the keys (see partKey) of the parts read so far: slides, notes, SmartArt data and drawings. A part
   * the archive lacks, along with its rels part, is not held: no attempt reads it (see claim).
   */
  readonly seen: Set<string>
  /**
   * Per extraction: the keys (see partKey) of the parts read only to learn whether they have text: the notes slides
   * and SmartArt parts read into a probe for an excluded hidden slide, and the SmartArt parts of hidden frames that
   * are left out. Held as `seen` is (see claim).
   */
  readonly probed: Set<string>
}

/** Where a slide's footers go as they are read (see readPptx). */
export interface FooterSink {
  /**
   * `text` (normalized, not empty) is a footer in the outermost hidden shape or group `scope` (undefined when it is in
   * none) of a slide that is `hidden` or not.
   */
  see(text: string, scope: HiddenScope | undefined, hidden: boolean): void
}

/** A notes slide reads no footer. */
const NO_FOOTERS: FooterSink = { see() {} }

/** What readSlide learns while it reads; filled even when reading fails or stops, so the caller can read it. */
export interface SlideState {
  /** `p:sld@show` is '0' or 'false'. */
  hidden: boolean
  /** The normalized text of the first title added. */
  title: string | undefined
  /**
   * Gets the footer (`ftr`) texts, hidden ones included whatever the sink adds (the caller outputs and counts them,
   * see readPptx); none are read when include.headersFooters is off.
   */
  readonly footers: FooterSink
  /** On an excluded hidden slide: whether a block that produces text was found. */
  probeFound: boolean
}

/**
 * Reads the slide `part` and adds its blocks to `out`, each as soon as it is read, with an empty `path` (the caller
 * sets the slide's path once the slide is read). The text of its SmartArt frames is read once the slide is parsed and
 * fills the place each frame kept (see SlideReader.resolveSmartArt), also when the output stopped while the slide was
 * parsed: those places precede the cut (spec §9). A hidden slide that is not included is read into a probe instead,
 * which stops at the first block that produces text (`state.probeFound`). Throws StopReading when the output (or the
 * probe) stops, CORRUPT when the root element is not `p:sld`, and the errors of `pkg.parse`. The part is read through
 * unwrapUnknown: an element of a namespace the reader does not know is read as if only its content were there (D02).
 */
export async function readSlide(
  pkg: OpcPackage,
  part: string,
  ctx: SlideCtx,
  out: ResultBuilder,
  state: SlideState,
): Promise<void> {
  const reader = new SlideReader(part, 'slide', ctx, out, state, pkg.ctx.limits)
  try {
    await pkg.parse(part, unwrapUnknown(reader))
  } catch (err) {
    // A probe's stop is the answer it looked for. The output's stop leaves the frames read so far to resolve; then
    // resolveSmartArt throws StopReading again.
    if (!(err instanceof StopReading) || state.probeFound) throw err
  }
  await reader.resolveSmartArt(pkg, out)
}

/**
 * Reads the notes slide `part` of the slide `ctx.slide` and adds a `paragraph` per `a:p` of its `body` placeholders
 * to `sink`, each as soon as it is read, with `part: 'notes'`, the slide's `hidden` and an empty `path` (spec §8.2;
 * the caller sets the slide's path once the slide and its notes are read). Nothing else of the notes slide is read:
 * not its other placeholders, text boxes, tables or graphic frames. Hidden shapes follow the slide's rules (see
 * SlideReader) by `sink.includeHidden`, so a probe sees them. Throws StopReading when `sink` stops, CORRUPT when the
 * root element is not `p:notes`, and the errors of `pkg.parse`. The part is read through unwrapUnknown: an element of
 * a namespace the reader does not know is read as if only its content were there (D02).
 */
export async function readNotes(
  pkg: OpcPackage,
  part: string,
  ctx: SlideCtx,
  hidden: boolean,
  sink: BlockSink,
): Promise<void> {
  const state: SlideState = { hidden, title: undefined, footers: NO_FOOTERS, probeFound: false }
  await pkg.parse(part, unwrapUnknown(new SlideReader(part, 'notes', ctx, sink, state, pkg.ctx.limits)))
}

/** The kind of part a SlideReader reads, which is also the `part` of the blocks it adds. */
type PartKind = 'slide' | 'notes'

/** How the paragraphs of a shape become blocks or slide state. */
type TextRole =
  | 'title' // one heading at the end of the shape, its paragraphs joined with ' ', one line (see #endShape)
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

/** The outermost open hidden shape, frame or group (spec §8.6: nested hidden content is counted once, there). */
export interface HiddenScope {
  readonly depth: number
  /** Whether it has produced text; set by a SmartArt frame in it too, once the slide is parsed. */
  text: boolean
}

/** A SmartArt frame (`dgm:relIds`), whose text is read once the slide is parsed (see SlideReader.resolveSmartArt). */
interface SmartArtFrame {
  /** `dgm:relIds@r:dm`: the relationship of the slide to the diagram's data part. */
  readonly dataRelId: string
  /** The frame's place in the sink; undefined for a hidden frame the sink leaves out. */
  readonly slot: BuilderSlot | undefined
  /** The outermost hidden shape, frame or group the frame is in (or is); undefined when it is not hidden. */
  readonly hidden: HiddenScope | undefined
}

/** The open `p:sp`. */
interface OpenShape {
  readonly depth: number
  /** Its `p:ph@type`; undefined when it is no placeholder. */
  placeholder: string | undefined
  role: TextRole
  /**
   * The paragraph texts of a title or a footer, joined (with ' ' or '\n') until the shape ends; held like a paragraph's
   * own text (see TextBuffer), so a title or footer no output can show is not held whole either.
   */
  joined: TextBuffer | undefined
}

/**
 * Walks `p:sld/p:cSld/p:spTree` in document order (z-order), into `p:grpSp` groups, and reads the text body of each
 * `p:sp` and the table of each `p:graphicFrame` whose `a:graphicData@uri` ends in the path segment `table` (a `table`
 * block, spec §7.1). A frame whose uri ends in `diagram` (SmartArt) keeps a place in the sink for the diagram's text,
 * read once the slide is parsed (see resolveSmartArt). A frame whose uri ends in `chart` or `chartex` (a chart) or
 * `ole` (an OLE object) adds an UNSUPPORTED_CONTENT warning for the part, unless it is hidden content the sink leaves
 * out; so does each `p:pic` of a slide (not of a notes slide), of kind `image`: pictures are counted, and the warning
 * is given only when the result has no text (ResultBuilder). Other shapes and everything outside the tree are skipped;
 * a root other than `p:sld` throws CORRUPT. A state machine over the element depth: it keeps the open shape or frame
 * and the depths of the open groups, never recurses over nesting.
 *
 * A notes slide (`kind` 'notes') is walked the same way from `p:notes/p:cSld/p:spTree` (a root other than `p:notes`
 * throws CORRUPT), but only the text bodies of its `body` placeholders are read (see roleOf); its graphic frames are
 * skipped.
 *
 * Hidden shapes (`p:cNvPr@hidden`; graphic frames too): what is added depends on the sink's includeHidden, not on the
 * options, so a probe sees them. A hidden shape, frame or group that produces text is counted once, when the
 * outermost hidden one ends, or, when only its SmartArt text shows it has text, once that text is read; never on a
 * hidden slide, where the slide is what is counted (spec §8.6). Date and slide-number placeholders are never read,
 * hidden or not (nor footers when include.headersFooters is off). Footers, hidden or not, go to the slide state with
 * their hidden scope: the caller outputs and counts them once the deck is read (see readPptx).
 */
class SlideReader implements XmlHandler {
  readonly #part: string
  readonly #kind: PartKind
  readonly #ctx: SlideCtx
  readonly #state: SlideState
  /** limits.maxCells, which bounds what a TableReader keeps, and limits.maxOutputChars, which bounds the text held. */
  readonly #maxCells: number
  readonly #maxChars: number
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
  /** What the open frame's `a:graphicData` holds, when it is read: a table or a SmartArt diagram. */
  #frameContent: 'table' | 'diagram' | undefined = undefined
  /** The reader of the text body or table being read, which gets the events inside its element, and its depth. */
  #inner: TextBodyReader | TableReader | undefined = undefined
  #innerDepth = 0
  /** The outermost open hidden shape, frame or group; undefined when there is none. */
  #hidden: HiddenScope | undefined = undefined
  /** The SmartArt frames of the slide, in document order. */
  readonly #smartArt: SmartArtFrame[] = []

  constructor(part: string, kind: PartKind, ctx: SlideCtx, sink: BlockSink, state: SlideState, limits: Limits) {
    this.#part = part
    this.#kind = kind
    this.#ctx = ctx
    this.#state = state
    this.#maxCells = limits.maxCells
    this.#maxChars = limits.maxOutputChars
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
    if (depth === this.#hidden?.depth) this.#endHidden(this.#hidden)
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
          this.#shape = { depth, placeholder: undefined, role: 'textBox', joined: undefined }
          return
        case 'graphicFrame':
          if (this.#kind === 'notes') break
          this.#frameDepth = depth
          this.#frameContent = undefined
          return
        case 'grpSp':
          this.#groups.push(depth)
          return
        case 'pic':
          // Its subtree holds no text: it is counted and skipped.
          if (this.#kind === 'slide') this.#warnUnsupported('image')
          break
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
      // The shape, frame or group that owns these properties.
      if (isTrue(attrs.get('hidden')) && this.#hidden === undefined)
        this.#hidden = { depth: this.#nvDepth - 1, text: false }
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
        this.#inner = new TextBodyReader((paragraph) => this.#paragraph(shape, paragraph), this.#maxChars, 'block')
        this.#innerDepth = depth
        return
      }
    }
    this.#skipDepth = depth
  }

  /**
   * Inside the open `p:graphicFrame`: its `p:nvGraphicFramePr`, `a:graphic/a:graphicData`, and `a:tbl` when the
   * graphicData holds a table or `dgm:relIds` when it holds a SmartArt diagram. A graphicData that holds a chart or an
   * OLE object is reported (see #warnUnsupported). Every other element is skipped, so the parent of each element seen
   * here is known from its depth.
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
        if (segment === 'table' || segment === 'diagram') {
          this.#frameContent = segment
          return
        }
        const kind = unsupportedKind(segment)
        if (kind !== undefined) this.#warnUnsupported(kind)
      } else if (name.local === 'tbl' && depth === frame + 3 && this.#frameContent === 'table') {
        this.#inner = new TableReader(this.#maxCells, this.#maxChars)
        this.#innerDepth = depth
        return
      }
    } else if (name.ns === NS.dgm && name.local === 'relIds' && depth === frame + 3) {
      if (this.#frameContent === 'diagram') this.#addSmartArt(attrs.get('dm', NS.r))
    }
    this.#skipDepth = depth
  }

  /**
   * A SmartArt frame: its place is kept now (sink.placeholder) and filled once the slide is parsed. A hidden frame the
   * sink leaves out keeps no place; its text is still read then, to count it (spec §8.6).
   */
  #addSmartArt(dataRelId: string | undefined): void {
    if (dataRelId === undefined) return
    const hidden = this.#hidden
    const slot = hidden !== undefined && !this.#sink.includeHidden ? undefined : this.#sink.placeholder()
    this.#smartArt.push({ dataRelId, slot, hidden })
  }

  /**
   * Reads the text of each SmartArt frame of the slide (readSmartArt) once the slide is parsed, in document order, and
   * fills the frame's place with a `paragraph` per paragraph (spec §8.2): the text comes where the frame is, among the
   * shapes. A read whose text is not output (a probe's, a left-out hidden frame's) does not claim the parts it reads
   * for the output (`ctx.probed`). Text of a hidden frame counts for the outermost hidden shape, frame or group it is
   * in, once (see the class).
   *
   * Once the output has stopped (while the slide was parsed, or by a fill that cut what followed its place), the
   * frames whose places still precede the cut are read and filled; a frame left out or whose place was cut reads
   * nothing (its place is filled as 'stopped'). Then it throws StopReading. A probe throws StopReading at its first
   * text.
   */
  async resolveSmartArt(pkg: OpcPackage, out: ResultBuilder): Promise<void> {
    const { seen, probed } = this.#ctx
    for (const frame of this.#smartArt) {
      const { slot } = frame
      // Once `out` has stopped the sink is `out` (a probe never stops it), so `slot` is one of its own.
      const read = !out.stopped || (slot !== undefined && !out.isCut(slot))
      const probe = this.#probing || slot === undefined
      const texts = read
        ? await readSmartArt(pkg, this.#part, frame.dataRelId, out, seen, probe ? probed : undefined)
        : []
      if (slot !== undefined) {
        // Each block its own source: a result's blocks share no object a consumer could change.
        const blocks = texts.map((text): TextBlock => ({ kind: 'paragraph', text, path: [], source: this.#source() }))
        // The output's 'stopped' may leave later places before the cut: they are still filled.
        if (this.#sink.fill(slot, blocks) === 'stopped' && this.#probing) this.#stop()
      }
      const scope = frame.hidden
      if (scope !== undefined && !scope.text && texts.length > 0) {
        // Its container has ended without text of its own: this text is what makes it count.
        scope.text = true
        if (!this.#state.hidden) this.#sink.countHidden('shapes')
      }
    }
    if (out.stopped) this.#stop()
  }

  #paragraph(shape: OpenShape, p: DmlParagraph): void {
    switch (shape.role) {
      case 'title':
      case 'footer':
        if (shape.joined === undefined) shape.joined = new TextBuffer(this.#maxChars, 'block')
        else shape.joined.append(shape.role === 'title' ? ' ' : '\n')
        shape.joined.append(p.text)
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
    const text = shape.joined?.take() ?? ''
    if (shape.role === 'title') {
      // One line (XP-21): its paragraphs are joined with ' ', and each line break becomes a space too.
      const title = tableLine([text])
      const result = this.#emit({ kind: 'heading', level: 1, text: title, path: [], source: this.#source() })
      if (result === 'added' && this.#state.title === undefined) this.#state.title = title
    } else if (shape.role === 'footer') {
      const footer = normalizeText(text)
      if (footer !== '') this.#state.footers.see(footer, this.#hidden, this.#state.hidden)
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
    const hidden = this.#hidden
    if (hidden !== undefined) {
      if (!hidden.text && producesText()) hidden.text = true
      if (!this.#sink.includeHidden) return undefined
    }
    const result = add()
    if (result === 'stopped') this.#stop()
    return result
  }

  /** The sink stopped: on a probe, that is the text it looked for (`state.probeFound`). */
  #stop(): never {
    if (this.#probing) this.#state.probeFound = true
    throw new StopReading()
  }

  /**
   * A frame of content that is not extracted: one UNSUPPORTED_CONTENT warning per part and kind, counted. Hidden
   * content the sink leaves out is not reported, and a probe reports nothing.
   */
  #warnUnsupported(kind: WarningKind): void {
    if (this.#hidden === undefined || this.#sink.includeHidden) this.#sink.warnUnsupported(this.#part, kind)
  }

  /**
   * The outermost hidden shape, frame or group ends. One without text of its own may still be counted once its
   * SmartArt text is read (see resolveSmartArt).
   */
  #endHidden(scope: HiddenScope): void {
    if (scope.text && !this.#state.hidden) this.#sink.countHidden('shapes')
    this.#hidden = undefined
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
