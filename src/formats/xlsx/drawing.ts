import type { WarningKind } from '../../api/types'
import { claim, readRelsOrSkip, readSecondary } from '../../core/part-policy'
import { type OutputLimit, type ResultBuilder, StopReading } from '../../core/result'
import { detach } from '../../core/strings'
import type { OpcPackage } from '../../opc/package'
import { normalizeText } from '../../text/normalize'
import { isKnownNs, NS } from '../../xml/namespaces'
import { unexpectedRoot, type XmlAttrs, type XmlHandler, type XmlName } from '../../xml/parse'
import { isTrue } from '../../xml/xsd'
import { lastSegment, unsupportedKind } from '../drawingml/graphic'
import { readSmartArt } from '../drawingml/smartart'
import { type DmlParagraph, TextBodyReader } from '../drawingml/text-body'
import type { SheetBuilder } from '../sheet/builder'
import type { ParaKind } from '../wordproc/builder'

// The drawing of one worksheet (spec §8.4, §8.6; XLSX-12, -13, -35, -36): its text boxes, groups and SmartArt
// diagrams become drawing blocks of the sheet, after its table; its charts are reported.

/** What a sheet's drawing is read with. */
export interface DrawingCtx {
  readonly pkg: OpcPackage
  readonly out: ResultBuilder
  /** The sheet's builder, whose end() has been called: its drawing blocks are added at once (SheetBuilder.drawing). */
  readonly sb: SheetBuilder
  /** The sheet is hidden, whether include.hidden includes it or not. */
  readonly sheetHidden: boolean
  /** The keys of the parts read into the output and of those read only to count (see claim), as readXlsx holds them. */
  readonly seen: Set<string>
  readonly probed: Set<string>
}

const PARAGRAPH: ParaKind = { kind: 'paragraph' }

/**
 * The DrawingML 2010 namespace of `a14:compatExt`. Not a known namespace (see readDrawing): the parser gives an element
 * of it this URI as its `ns`. It has no Strict OOXML URI.
 */
const A14 = 'http://schemas.microsoft.com/office/drawing/2010/main'

/** The anchors of a shape, group or frame: the children of `xdr:wsDr` that are read. */
const ANCHORS: ReadonlySet<string> = new Set(['twoCellAnchor', 'oneCellAnchor', 'absoluteAnchor'])

/** Items between two ticks of the scheduler (which check the signal and may yield) as the drawing's items are added. */
const CHECK_EVERY = 1024

/**
 * The outermost open hidden shape, frame or group (`xdr:cNvPr@hidden`; spec §8.6: nested hidden content is counted
 * once, there).
 */
interface Scope {
  readonly depth: number
  /** Text of it that is left out was found while parsing: a `hidden` item counts it. */
  marked: boolean
  /** It has been counted, by its first item that gives text. */
  counted: boolean
}

/** What the parse of a drawing collects, in document order; nothing is added to the output while it parses. */
type Item =
  /** A text kept for the output (normalized, not empty, detached), in the hidden scope it is in. */
  | { readonly type: 'text'; readonly kind: ParaKind; readonly text: string; readonly scope: Scope | undefined }
  /** `count` hidden scopes with text that is left out: each counts once. */
  | { readonly type: 'hidden'; count: number }
  /** A SmartArt frame: `dgm:relIds@r:dm`, the hidden scope it is in and whether its text is left out. */
  | { readonly type: 'smartArt'; readonly relId: string; readonly scope: Scope | undefined; readonly excluded: boolean }
  /** `count` frames of a content that is not extracted, at the place of the first. */
  | WarnItem

/** The frames of one kind of content that is not extracted: all of a drawing's are counted in one item. */
interface WarnItem {
  readonly type: 'warn'
  readonly kind: WarningKind
  count: number
}

/**
 * Reads the drawing of the worksheet part `sheetPart`, whose drawing element names the relationship `relId` (XLSX's
 * `x:drawing@r:id`, XLSB's BrtDrawing), after the sheet's end() (XLSX-12): its blocks follow the table (see
 * readDrawing). Both SheetLoops call it, readXlsx's and readXlsb's, so that the two formats read a sheet's drawing alike.
 * Nothing is read without a `relId`. The relationship is looked up in the sheet's rels part (readRelsOrSkip: one that
 * cannot be read is PART_SKIPPED, the table stays; none is found once the output has stopped) and followed only when
 * it is internal and of kind `drawing`; otherwise the sheet has no drawing, without a warning. A drawing part read
 * before is not read again (claim): an excluded hidden sheet's read (`ctx.sheetHidden` without include.hidden) is a
 * probe (`ctx.probed`), which keeps later probes, not a later read into the output (`ctx.seen`), from reading it.
 * Rejects like readDrawing.
 */
export async function readSheetDrawing(sheetPart: string, relId: string | undefined, ctx: DrawingCtx): Promise<void> {
  if (relId === undefined) return
  const { pkg, out, seen, probed } = ctx
  const rel = (await readRelsOrSkip(pkg, out, sheetPart)).get(relId)
  if (rel?.kind !== 'drawing') return
  const excluded = ctx.sheetHidden && !out.includeHidden
  if (!claim(pkg, rel.target, seen, excluded ? probed : undefined)) return
  await readDrawing(rel.target, ctx)
}

/**
 * Reads the drawing part `part` of the sheet `ctx.sb` (XLSX-12): the parse collects the drawing's items and adds
 * nothing, so a drawing that cannot be read (whose root is not `xdr:wsDr` included) leaves nothing behind: it is
 * skipped with PART_SKIPPED (readSecondary). Once it is parsed the items are added in document order: a text as a
 * drawing block (SheetBuilder.drawing), a SmartArt frame's text (readSmartArt) as a paragraph per text, a frame of a
 * chart (chart, chartex), an OLE object or a picture as an UNSUPPORTED_CONTENT warning on `part` (XLSX-13), all the
 * frames of a kind counted at the place of its first.
 *
 * Hidden content (XLSX-36): a shape, frame or group is hidden by its `xdr:cNvPr@hidden` (isTrue), and so is all it
 * holds, except an `xdr:sp` whose `xdr:cNvPr` has an `a:extLst/a:ext/a14:compatExt`: it stands in for a legacy (VML)
 * form control, which Office shows, so its own `hidden` is ignored (spec §8.6) and its label is read as any text; a
 * hidden group around it still hides it. DrawingML 2010 (`a14`) is not a namespace the parser knows (an `mc:Ignorable`
 * that names it skips the `a14:compatExt`; only an `a14:m` equation is never skipped), so the element is matched by
 * its namespace URI (A14). Text is left out when the sheet or the shape is hidden and include.hidden is off; then
 * only whether a hidden scope has text is kept, and a left-out chart is not reported. The outermost hidden scope is
 * counted once, as its first item that gives text is added (a SmartArt frame's once its text is read), never on a
 * hidden sheet, where the sheet is what is counted. An excluded hidden sheet's parse stops at its first text,
 * which is given to the sheet builder alone, to count the sheet; with none, its SmartArt frames are read, as a probe
 * (`ctx.probed`), until one has text. A SmartArt frame whose text is left out is read as a probe too, and not at all
 * once its scope is known to have text.
 *
 * What is held is bounded by the output limits (spec §5.2, §9): once the texts kept would pass maxOutputChars, or
 * number more than maxBlocks, the parse stops (nothing after them could be output); the items before are added, and
 * when the output has not stopped by then it is stopped at that limit, so that no text is lost without a warning.
 * Rejects with StopReading once the output stops (SheetBuilder.drawing), and like readSecondary and readSmartArt.
 */
export async function readDrawing(part: string, ctx: DrawingCtx): Promise<void> {
  const { pkg, out, sb, seen, probed } = ctx
  const reader = new DrawingReader(part, ctx)
  if (!(await readSecondary(out, part, () => pkg.parse(part, reader)))) return
  const excludedSheet = ctx.sheetHidden && !out.includeHidden
  const count = (scope: Scope | undefined): void => {
    if (scope === undefined || scope.counted) return
    scope.counted = true
    if (!ctx.sheetHidden) out.countHidden('shapes')
  }
  let steps = 0
  for (const item of reader.items) {
    if (++steps % CHECK_EVERY === 0) await pkg.ctx.scheduler.tick()
    switch (item.type) {
      case 'text':
        count(item.scope)
        sb.drawing(item.kind, item.text)
        break
      case 'hidden':
        out.countHidden('shapes', item.count)
        break
      case 'warn':
        out.warnUnsupported(part, item.kind, item.count)
        break
      case 'smartArt': {
        const { scope, excluded } = item
        // Its text would not be output, and its scope counts anyway.
        if (excluded && scope !== undefined && (scope.marked || scope.counted)) break
        const texts = await readSmartArt(pkg, part, item.relId, out, seen, excluded ? probed : undefined)
        if (texts.length === 0) break
        count(scope)
        if (excludedSheet) {
          // The sheet is counted with its first text; nothing more of it is read.
          sb.drawing(PARAGRAPH, texts[0] as string)
          return
        }
        if (!excluded) for (const text of texts) sb.drawing(PARAGRAPH, text)
      }
    }
  }
  const cut = reader.cut
  if (cut !== undefined && !out.stopped) {
    out.stop(cut)
    throw new StopReading()
  }
}

/**
 * Parses a drawing part (`xdr:wsDr`) into items (see Item): the shapes of each anchor (`xdr:twoCellAnchor`,
 * `xdr:oneCellAnchor`, `xdr:absoluteAnchor`) in document order, into `xdr:grpSp` groups. An `xdr:sp`'s text body goes
 * to a TextBodyReader: a paragraph with a character or auto-numbered bullet is a list item (its level, ordered for
 * auto-numbering), any other a paragraph, as in a PPTX text box. An `xdr:graphicFrame` is read by the last path
 * segment of its `a:graphicData@uri` (lastSegment): `diagram` makes its `dgm:relIds@r:dm` a SmartArt item, a chart,
 * chartex or OLE object (unsupportedKind) a warning, anything else (a picture, a table, a slicer) nothing. An
 * `xdr:pic` is a warning of kind `image`: pictures are counted, and the warning is given only when the result has no
 * text (ResultBuilder). Connectors and every other element are skipped; the parser has chosen the branch of each
 * mc:AlternateContent (the Fallback of a chartex or slicer frame is never read). A root other than `xdr:wsDr` throws
 * CORRUPT. A state machine over the element depth: it keeps the open anchor, shape or frame and the depths of the open
 * groups, and never recurses over nesting. An element of a namespace the reader does not know (isKnownNs; the empty
 * namespace included) is read through below the root, as unwrapUnknown reads slides (D02): its children are read as its
 * parent's, in a text body too. Not inside the xdr:cNvPr of a hidden xdr:sp, where an a14:compatExt is looked for where
 * it is written.
 */
class DrawingReader implements XmlHandler {
  /** The items, in document order. */
  readonly items: Item[] = []
  /**
   * The warn item of each kind: the frames of a kind are counted in its first one, so the items do not grow with the
   * frames (pictures alternating with charts, or with hidden shapes).
   */
  readonly #warnItems = new Map<WarningKind, WarnItem>()
  /** The limit that stopped the texts kept (see readDrawing); undefined while none has. */
  cut: OutputLimit | undefined = undefined
  readonly #part: string
  /** include.hidden is off, and the sheet is hidden while it is: hidden text is left out, and all of the sheet's. */
  readonly #exclude: boolean
  readonly #excludedSheet: boolean
  /** limits.maxOutputChars and limits.maxBlocks: the bounds on the texts kept. */
  readonly #maxChars: number
  readonly #maxBlocks: number
  /** The texts kept, and their length. */
  #kept = 0
  #chars = 0
  #depth = 0
  /** The depth of the outermost open element whose subtree is skipped; 0 when there is none. */
  #skipDepth = 0
  /** The depth of the open anchor; 0 when none is open. */
  #anchorDepth = 0
  /** The depths of the open groups, innermost last. */
  readonly #groups: number[] = []
  /** The depth of the open `xdr:nvSpPr`, `xdr:nvGraphicFramePr` or `xdr:nvGrpSpPr`; 0 when none is open. */
  #nvDepth = 0
  /** The depths of the open `xdr:sp` and `xdr:graphicFrame`; 0 when none is open. */
  #shapeDepth = 0
  #frameDepth = 0
  /** The open frame's `a:graphicData` holds a SmartArt diagram. */
  #diagram = false
  /** The reader of the open text body, which gets the events inside it, and its depth. */
  #inner: TextBodyReader | undefined = undefined
  #innerDepth = 0
  /** The outermost open hidden shape, frame or group; undefined when there is none. */
  #hidden: Scope | undefined = undefined
  /** The depth of the open `xdr:cNvPr` of a hidden `xdr:sp`, which may name a legacy form control; 0 when none is. */
  #cNvPrDepth = 0
  /**
   * The #depth at which each open element read through (D02) was met, innermost last: such an element is not counted
   * in #depth, so its children are read as children of its parent.
   */
  readonly #through: number[] = []
  /** That `xdr:cNvPr` has an `a:extLst/a:ext/a14:compatExt`: the shape stands in for a legacy form control. */
  #standIn = false

  constructor(part: string, ctx: DrawingCtx) {
    const { out } = ctx
    this.#part = part
    this.#exclude = !out.includeHidden
    this.#excludedSheet = ctx.sheetHidden && this.#exclude
    this.#maxChars = out.limits.maxOutputChars
    this.#maxBlocks = out.limits.maxBlocks
  }

  start(name: XmlName, attrs: XmlAttrs): void {
    // D02: below the root, an element of a namespace the reader does not know is read through, as unwrapUnknown reads
    // slides; not inside the xdr:cNvPr of a hidden shape, where an a14:compatExt is looked for where it is written.
    if (this.#depth > 0 && this.#cNvPrDepth === 0 && !isKnownNs(name.ns)) {
      this.#through.push(this.#depth)
      return
    }
    const depth = ++this.#depth
    if (this.#skipDepth !== 0) return
    if (this.#inner !== undefined) {
      this.#inner.start(name, attrs)
      return
    }
    if (depth === 1) {
      if (name.ns !== NS.xdr || name.local !== 'wsDr') throw unexpectedRoot(name, this.#part)
    } else if (this.#anchorDepth === 0) {
      if (name.ns === NS.xdr && ANCHORS.has(name.local)) this.#anchorDepth = depth
      else this.#skipDepth = depth
    } else if (this.#nvDepth !== 0) {
      this.#startInNv(name, attrs, depth)
    } else if (this.#shapeDepth !== 0) {
      this.#startInShape(name, depth)
    } else if (this.#frameDepth !== 0) {
      this.#startInFrame(name, attrs, depth)
    } else {
      this.#startInContainer(name, depth)
    }
  }

  end(name: XmlName): void {
    if (this.#through.at(-1) === this.#depth) {
      this.#through.pop()
      return
    }
    const depth = this.#depth--
    if (this.#skipDepth !== 0) {
      if (depth === this.#skipDepth) this.#skipDepth = 0
      return
    }
    if (this.#inner !== undefined) {
      if (depth !== this.#innerDepth) this.#inner.end(name)
      else this.#inner = undefined
      return
    }
    if (depth === this.#cNvPrDepth) {
      this.#cNvPrDepth = 0
      if (!this.#standIn) this.#hidden = { depth: this.#nvDepth - 1, marked: false, counted: false }
    } else if (depth === this.#nvDepth) this.#nvDepth = 0
    else if (depth === this.#shapeDepth) this.#shapeDepth = 0
    else if (depth === this.#frameDepth) this.#frameDepth = 0
    else if (depth === this.#groups.at(-1)) this.#groups.pop()
    else if (depth === this.#anchorDepth) this.#anchorDepth = 0
    if (depth === this.#hidden?.depth) this.#hidden = undefined
  }

  text(text: string): void {
    if (this.#skipDepth === 0) this.#inner?.text(text)
  }

  /** A direct child of the open anchor or of the innermost open group. */
  #startInContainer(name: XmlName, depth: number): void {
    if (name.ns === NS.xdr) {
      switch (name.local) {
        case 'sp':
          this.#shapeDepth = depth
          return
        case 'graphicFrame':
          this.#frameDepth = depth
          this.#diagram = false
          return
        case 'grpSp':
          this.#groups.push(depth)
          return
        case 'pic':
          // Its subtree holds no text: it is counted and skipped.
          this.#warn('image')
          break
        case 'nvGrpSpPr':
          // An anchor has no properties of its own: only a group's hide it.
          if (this.#groups.length > 0) {
            this.#nvDepth = depth
            return
          }
          break
      }
    }
    this.#skipDepth = depth
  }

  /**
   * Inside the `xdr:nvSpPr`, `xdr:nvGraphicFramePr` or `xdr:nvGrpSpPr` of the open shape, frame or group. Its
   * `xdr:cNvPr` (a direct child: deeper ones are skipped) with a true `hidden` opens a hidden scope there, unless one
   * is open; a shape's is read first, and opens it at its end, unless it names a legacy form control (#startInCNvPr).
   */
  #startInNv(name: XmlName, attrs: XmlAttrs, depth: number): void {
    if (this.#cNvPrDepth !== 0) {
      this.#startInCNvPr(name, depth)
      return
    }
    if (name.ns === NS.xdr && name.local === 'cNvPr' && isTrue(attrs.get('hidden')) && this.#hidden === undefined) {
      const owner = this.#nvDepth - 1
      if (owner === this.#shapeDepth) {
        this.#cNvPrDepth = depth
        this.#standIn = false
        return
      }
      this.#hidden = { depth: owner, marked: false, counted: false }
    }
    this.#skipDepth = depth
  }

  /** Inside the open `xdr:cNvPr` of a hidden shape: only an `a:extLst/a:ext/a14:compatExt` is looked for. */
  #startInCNvPr(name: XmlName, depth: number): void {
    const level = depth - this.#cNvPrDepth
    if (name.ns === NS.a && ((level === 1 && name.local === 'extLst') || (level === 2 && name.local === 'ext'))) return
    if (level === 3 && name.ns === A14 && name.local === 'compatExt') this.#standIn = true
    this.#skipDepth = depth
  }

  /** A direct child of the open `xdr:sp`. */
  #startInShape(name: XmlName, depth: number): void {
    if (name.ns === NS.xdr) {
      if (name.local === 'nvSpPr') {
        this.#nvDepth = depth
        return
      }
      if (name.local === 'txBody') {
        this.#inner = new TextBodyReader((p) => this.#paragraph(p), this.#maxChars, 'block')
        this.#innerDepth = depth
        return
      }
    }
    this.#skipDepth = depth
  }

  /**
   * Inside the open `xdr:graphicFrame`: its `xdr:nvGraphicFramePr`, `a:graphic/a:graphicData`, and `dgm:relIds` when
   * the graphicData holds a SmartArt diagram. Every other element is skipped, so the parent of each element seen here
   * is known from its depth.
   */
  #startInFrame(name: XmlName, attrs: XmlAttrs, depth: number): void {
    const frame = this.#frameDepth
    if (name.ns === NS.xdr && name.local === 'nvGraphicFramePr' && depth === frame + 1) {
      this.#nvDepth = depth
      return
    }
    if (name.ns === NS.a) {
      if (name.local === 'graphic' && depth === frame + 1) return
      if (name.local === 'graphicData' && depth === frame + 2) {
        const segment = lastSegment(attrs.get('uri'))
        if (segment === 'diagram') {
          this.#diagram = true
          return
        }
        const kind = unsupportedKind(segment)
        if (kind !== undefined) this.#warn(kind)
      }
    } else if (name.ns === NS.dgm && name.local === 'relIds' && depth === frame + 3 && this.#diagram) {
      const relId = attrs.get('dm', NS.r)
      if (relId !== undefined) this.#smartArt(detach(relId))
    }
    this.#skipDepth = depth
  }

  /**
   * A paragraph of a text body: kept as a text item, or, when it is left out, noted for its hidden scope. On an
   * excluded hidden sheet the first text is the only item kept, and the parse stops (it counts the sheet). Past the
   * bound on the texts kept the parse stops too (see readDrawing).
   */
  #paragraph(p: DmlParagraph): void {
    const text = normalizeText(p.text)
    if (text === '') return
    const items = this.items
    if (this.#excludedSheet) {
      // Its SmartArt frames need not be read.
      items.length = 0
      items.push({ type: 'text', kind: PARAGRAPH, text: detach(text), scope: undefined })
      throw new StopReading()
    }
    const scope = this.#hidden
    if (scope !== undefined && this.#exclude) {
      if (scope.marked) return
      scope.marked = true
      const last = items.at(-1)
      if (last?.type === 'hidden') last.count++
      else items.push({ type: 'hidden', count: 1 })
      return
    }
    const chars = this.#chars + text.length
    if (this.#kept >= this.#maxBlocks) this.cut = 'maxBlocks'
    else if (chars > this.#maxChars) this.cut = 'maxOutputChars'
    if (this.cut !== undefined) throw new StopReading()
    this.#kept++
    this.#chars = chars
    const kind: ParaKind =
      p.bullet === 'char' || p.bullet === 'autonum'
        ? { kind: 'list-item', level: p.level, ordered: p.bullet === 'autonum' }
        : PARAGRAPH
    items.push({ type: 'text', kind, text: detach(text), scope })
  }

  /** A SmartArt frame (`dgm:relIds@r:dm` = `relId`): read once the drawing is parsed. */
  #smartArt(relId: string): void {
    const scope = this.#hidden
    const excluded = this.#excludedSheet || (scope !== undefined && this.#exclude)
    this.items.push({ type: 'smartArt', relId, scope, excluded })
  }

  /**
   * A frame of content that is not extracted: reported unless it is hidden content that is left out, counted in the
   * first warn item of its kind (#warnItems).
   */
  #warn(kind: WarningKind): void {
    if (this.#excludedSheet || (this.#hidden !== undefined && this.#exclude)) return
    const known = this.#warnItems.get(kind)
    if (known !== undefined) {
      known.count++
      return
    }
    const item: WarnItem = { type: 'warn', kind, count: 1 }
    this.#warnItems.set(kind, item)
    this.items.push(item)
  }
}
