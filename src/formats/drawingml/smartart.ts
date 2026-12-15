import { HELD, type HeldBudget } from '../../core/budget'
import { claim, type PartOutput, readRelsOrSkip, readSecondary } from '../../core/part-policy'
import type { Scheduler } from '../../core/scheduler'
import type { OpcPackage } from '../../opc/package'
import type { Relationship } from '../../opc/rels'
import { normalizeText } from '../../text/normalize'
import { NS } from '../../xml/namespaces'
import { unexpectedRoot, type XmlAttrs, type XmlHandler, type XmlName } from '../../xml/parse'
import { unwrapUnknown } from '../../xml/unwrap'
import { type DmlParagraph, TextBodyReader } from './text-body'

// The text of a SmartArt diagram (spec §8.2), from its cached drawing or else from its data model. Shared by the
// formats whose drawings hold diagrams.

/** Point types whose text is not taken: transitions and presentation points. */
const TEXTLESS_POINTS: ReadonlySet<string> = new Set(['parTrans', 'sibTrans', 'pres'])

/** Steps of the data-model walk between two ticks of the scheduler (which check the signal and may yield). */
const CHECK_EVERY = 1024

const INTEGER = /^[+-]?\d+$/

/** readSecondary's `afterStop`: readSmartArt reads its parts even once the output has stopped (see readSmartArt). */
const AFTER_STOP = true

/**
 * The text of the SmartArt diagram whose data part is the target of the relationship `dataRelId` of `hostPart`: the
 * normalized, non-empty paragraph texts, in the order they are shown. They are returned, not added: the caller
 * places them (spec §8.2). The parts are read even once the output has stopped: the caller reads only for a place
 * that precedes the cut (see ResultBuilder.fill), or before the stop.
 *
 * - The relationship is looked up in the rels part of `hostPart` (readRelsOrSkip: one that cannot be read is
 *   PART_SKIPPED). It is followed only when it is internal and of kind `diagramData`; otherwise the result is [],
 *   without a warning.
 * - The data part is read in one pass: its points, its `parOf` connections and its `dsp:dataModelExt@relId`.
 * - When that relId names an internal `diagramDrawing` relationship of `hostPart` whose target part is in the package,
 *   the diagram's cached drawing is read: the paragraphs of each `dsp:sp/dsp:txBody`, in document order (the visual
 *   order). Otherwise (no such relationship, or its part is missing) the text comes from the data model, without a
 *   warning (see DataModelReader.texts).
 * - A data part that cannot be read, or whose root element is not `dgm:dataModel`, is PART_SKIPPED (readSecondary)
 *   and the result is []. A drawing part that cannot be read, or whose root element is not `dsp:drawing`, is
 *   PART_SKIPPED and the text comes from the data model: none of the drawing's text is used. Other errors (limits,
 *   aborts) are passed on: a data model larger than maxHeldBytes fails the document with LIMIT_EXCEEDED.
 * - The data model's points and connections are charged to maxHeldBytes while it is read and given back once the
 *   diagram is done, whichever way: the model lives for one diagram. The texts returned are not charged.
 * - Each part is read once (spec §9). `seen` holds the keys (see partKey) of the parts read so far: a data part in it
 *   gives [], a drawing part in it is not read again (the data model is read instead), and the parts read are added
 *   (see claim: not a part the archive lacks along with its rels part, which no attempt can read, so each attempt at
 *   it gives [] and its one warning, given at the first, is not repeated). With `probed`, the read is a probe: its
 *   text will not be output, it only tells whether there is any (spec §8.6). A probe treats the parts in `seen` or in
 *   `probed` as read and adds the parts it reads to `probed` only, so a later read whose text is output still reads
 *   them.
 * - It yields and checks the signal first (Scheduler.tick), whatever it then reads.
 *
 * Both parts are read through unwrapUnknown (D02).
 */
export async function readSmartArt(
  pkg: OpcPackage,
  hostPart: string,
  dataRelId: string,
  out: PartOutput,
  seen: Set<string>,
  probed?: Set<string>,
): Promise<string[]> {
  // Callers read one diagram per frame or relationship, and many may name one part: one the archive lacks is attempted
  // each time (see claim), and nothing else in their loops yields.
  await pkg.ctx.scheduler.tick()
  // Rels.EMPTY, where no Id is found, when the host part has no rels part or it cannot be read.
  const rels = await readRelsOrSkip(pkg, out, hostPart, AFTER_STOP)
  const data = followed(rels.get(dataRelId), 'diagramData')
  if (data === undefined || !claim(pkg, data.target, seen, probed)) return []
  const maxChars = pkg.ctx.limits.maxOutputChars
  const model = new DataModelReader(data.target, maxChars, pkg.ctx.held)
  try {
    if (!(await readSecondary(out, data.target, () => pkg.parse(data.target, unwrapUnknown(model), true), AFTER_STOP)))
      return []

    const drawingRelId = model.drawingRelId
    const drawing = drawingRelId === undefined ? undefined : followed(rels.get(drawingRelId), 'diagramDrawing')
    // A drawing whose part is not in the package is no drawing (spec §8.2): the data model is read, without a warning.
    if (drawing !== undefined && pkg.has(drawing.target) && claim(pkg, drawing.target, seen, probed)) {
      const reader = new DrawingReader(drawing.target, maxChars)
      // A drawing that cannot be read is PART_SKIPPED; its text is dropped and the data model's is read instead.
      if (
        await readSecondary(
          out,
          drawing.target,
          () => pkg.parse(drawing.target, unwrapUnknown(reader), true),
          AFTER_STOP,
        )
      )
        return reader.texts.list
    }
    return await model.texts(pkg.ctx.scheduler)
  } finally {
    pkg.ctx.held.release(model.heldBytes)
  }
}

/** `rel` when it is of `kind` (it is internal: Rels.get finds only the relationships followed); undefined otherwise. */
function followed(rel: Relationship | undefined, kind: Relationship['kind']): Relationship | undefined {
  return rel?.kind === kind ? rel : undefined
}

/**
 * Normalized, non-empty paragraph texts that become consecutive blocks, in order: those of a drawing, or of one point
 * of a data model. They are kept as far as an output could show them (spec §5.2, §9): once the texts kept, joined as
 * blocks, are longer than the output limit `max`, the block of the last one can never be placed, nor any after it (see
 * ResultBuilder.fill), so no more are kept.
 */
class Texts {
  readonly list: string[] = []
  readonly #max: number
  /** The length of the texts kept, joined with the '\n\n' between blocks. */
  #chars = 0

  constructor(max: number) {
    this.#max = max
  }

  /** Keeps the normalized text of `p` unless it is empty or no more texts are kept. */
  add(p: DmlParagraph): void {
    if (this.#chars > this.#max) return
    const text = normalizeText(p.text)
    if (text === '') return
    this.#chars += (this.list.length > 0 ? 2 : 0) + text.length
    this.list.push(text)
  }
}

/** A `parOf` connection: the child `dgm:cxn@destId` and its `srcOrd`, undefined when that is not an integer. */
interface Child {
  readonly id: string
  readonly order: number | undefined
}

/** Valid `srcOrd`s first, ascending; then the others. The sort is stable, so ties keep document order. */
function byOrder(a: Child, b: Child): number {
  if (a.order === undefined) return b.order === undefined ? 0 : 1
  if (b.order === undefined) return -1
  return a.order < b.order ? -1 : a.order > b.order ? 1 : 0
}

/** `srcOrd` as a decimal integer (surrounding whitespace ignored); undefined when it is absent or not one. */
function parseOrder(value: string | undefined): number | undefined {
  const s = value?.trim()
  return s !== undefined && INTEGER.test(s) ? Number(s) : undefined
}

/**
 * Reads a SmartArt data part (`dgm:dataModel`) in one pass: the paragraph texts of each point (`dgm:ptLst/dgm:pt`,
 * by `modelId`; the first point wins for an id), the `parOf` connections (`dgm:cxnLst/dgm:cxn`, `type` default
 * `parOf`), and `dgm:extLst/a:ext/dsp:dataModelExt@relId`. A root other than `dgm:dataModel` throws CORRUPT. Its
 * points and connections are charged to maxHeldBytes; its texts are bounded by the size of the part. Each point
 * (HELD.diagramPoint) and connection (HELD.diagramConnection) is charged before it is stored, LIMIT_EXCEEDED past the
 * limit; `heldBytes` is what the reader charged, for its caller to give back once the diagram is done.
 */
class DataModelReader implements XmlHandler {
  /** `dsp:dataModelExt@relId`: the relationship of the host part to the diagram's cached drawing. */
  drawingRelId: string | undefined = undefined
  readonly #part: string
  /** limits.maxOutputChars: the bound on the text held (see Texts, TextBuffer). */
  readonly #maxChars: number
  /**
   * The normalized, non-empty paragraph texts of each point by `modelId`; undefined for a point without a `dgm:t`
   * whose text is taken (transitions, presentation points and points without text).
   */
  readonly #points = new Map<string, Texts | undefined>()
  /** The `modelId` of the first `doc` point. */
  #root: string | undefined = undefined
  /** The `parOf` connections by `srcId`, in document order. */
  readonly #children = new Map<string, Child[]>()
  /** The number of open elements. */
  #depth = 0
  /** The depth of the outermost open element whose subtree is skipped; 0 when there is none. */
  #skipDepth = 0
  /** The local name of the open child of the root (`ptLst`, `cxnLst`, `extLst`); undefined when none is open. */
  #list: string | undefined = undefined
  /** The open point whose text is taken, and its texts once its first `dgm:t` is open; undefined when none is open. */
  #point: { readonly id: string; texts: Texts | undefined } | undefined = undefined
  /** The reader of the open `dgm:t` of that point. */
  #text: TextBodyReader | undefined = undefined
  #textDepth = 0
  readonly #held: HeldBudget
  #heldBytes = 0

  constructor(part: string, maxChars: number, held: HeldBudget) {
    this.#part = part
    this.#maxChars = maxChars
    this.#held = held
  }

  /** What this reader charged to maxHeldBytes. */
  get heldBytes(): number {
    return this.#heldBytes
  }

  #charge(bytes: number): void {
    this.#held.charge(this.#part, bytes)
    this.#heldBytes += bytes
  }

  start(name: XmlName, attrs: XmlAttrs): void {
    const depth = ++this.#depth
    if (this.#skipDepth !== 0) return
    if (this.#text !== undefined) {
      this.#text.start(name, attrs)
      return
    }
    const dgm = name.ns === NS.dgm
    if (depth === 1) {
      if (!dgm || name.local !== 'dataModel') throw unexpectedRoot(name, this.#part)
      return
    }
    if (depth === 2) {
      if (dgm && (name.local === 'ptLst' || name.local === 'cxnLst' || name.local === 'extLst')) {
        this.#list = name.local
        return
      }
    } else if (depth === 3) {
      if (dgm && this.#list === 'ptLst' && name.local === 'pt') {
        // A point whose text is not taken is skipped whole.
        this.#startPoint(attrs)
        if (this.#point !== undefined) return
      } else if (dgm && this.#list === 'cxnLst' && name.local === 'cxn') this.#connection(attrs)
      else if (this.#list === 'extLst' && name.ns === NS.a && name.local === 'ext') return
    } else if (depth === 4) {
      if (dgm && name.local === 't' && this.#point !== undefined) {
        const p = this.#point
        if (p.texts === undefined) {
          p.texts = new Texts(this.#maxChars)
          this.#points.set(p.id, p.texts)
        }
        const texts = p.texts
        this.#text = new TextBodyReader((para) => texts.add(para), this.#maxChars, 'block')
        this.#textDepth = depth
        return
      }
      if (this.#list === 'extLst' && name.ns === NS.dsp && name.local === 'dataModelExt')
        this.drawingRelId ??= attrs.get('relId')
    }
    this.#skipDepth = depth
  }

  end(name: XmlName): void {
    const depth = this.#depth--
    if (this.#skipDepth !== 0) {
      if (depth === this.#skipDepth) this.#skipDepth = 0
      return
    }
    if (this.#text !== undefined) {
      if (depth === this.#textDepth) this.#text = undefined
      else this.#text.end(name)
      return
    }
    if (depth === 3) this.#point = undefined
    else if (depth === 2) this.#list = undefined
  }

  text(text: string): void {
    if (this.#skipDepth === 0) this.#text?.text(text)
  }

  /**
   * The text of the diagram from the data model: a depth-first walk from the first `doc` point, the children of
   * each point in the order of their `parOf` connections (see byOrder), taking the texts of each point. The walk is
   * iterative and visits each point once: a point with two parents is read where it is first reached, and a cycle
   * ends. Connections to or from an unknown `modelId` are ignored. Every CHECK_EVERY steps the walk ticks the
   * scheduler, which checks the signal and yields to the event loop when its time slice is over, so a timer-based
   * abort (AbortSignal.timeout) can fire during a long walk (spec §5.2).
   */
  async texts(scheduler: Scheduler): Promise<string[]> {
    const texts: string[] = []
    if (this.#root === undefined) return texts
    const visited = new Set<string>()
    const stack = [this.#root]
    let steps = 0
    while (stack.length > 0) {
      if (++steps % CHECK_EVERY === 0) await scheduler.tick()
      const id = stack.pop() as string
      if (!this.#points.has(id) || visited.has(id)) continue
      visited.add(id)
      // A point without texts adds none, but its children are walked.
      const point = this.#points.get(id)
      if (point !== undefined) for (const text of point.list) texts.push(text)
      // Each point is visited once, so its children are sorted at most once.
      const children = this.#children.get(id)?.sort(byOrder)
      if (children !== undefined) for (let i = children.length - 1; i >= 0; i--) stack.push((children[i] as Child).id)
    }
    return texts
  }

  /**
   * A `dgm:pt`: charged and kept unless its `modelId` was taken; its texts are taken unless its type has none (they
   * are kept once its first `dgm:t` opens).
   */
  #startPoint(attrs: XmlAttrs): void {
    const id = attrs.get('modelId')
    if (id === undefined || this.#points.has(id)) return
    const type = attrs.get('type')?.trim() ?? 'node'
    this.#charge(HELD.diagramPoint)
    if (type === 'doc') this.#root ??= id
    this.#points.set(id, undefined)
    if (!TEXTLESS_POINTS.has(type)) this.#point = { id, texts: undefined }
  }

  /** A `dgm:cxn`: kept when it is a `parOf` connection with both ends. */
  #connection(attrs: XmlAttrs): void {
    if ((attrs.get('type')?.trim() ?? 'parOf') !== 'parOf') return
    const src = attrs.get('srcId')
    const dest = attrs.get('destId')
    if (src === undefined || dest === undefined) return
    this.#charge(HELD.diagramConnection)
    const child: Child = { id: dest, order: parseOrder(attrs.get('srcOrd')) }
    const children = this.#children.get(src)
    if (children === undefined) this.#children.set(src, [child])
    else children.push(child)
  }
}

/**
 * Reads the cached drawing of a SmartArt diagram (`dsp:drawing`): the normalized, non-empty paragraph texts of each
 * `dsp:sp/dsp:txBody`, in document order, groups included. A root other than `dsp:drawing` throws CORRUPT.
 */
class DrawingReader implements XmlHandler {
  readonly texts: Texts
  readonly #part: string
  readonly #maxChars: number
  #depth = 0
  #skipDepth = 0
  /** The depth of the open `dsp:sp`; 0 when none is open. Only its `dsp:txBody` is read, the rest of it is skipped. */
  #shapeDepth = 0
  #text: TextBodyReader | undefined = undefined
  #textDepth = 0

  constructor(part: string, maxChars: number) {
    this.#part = part
    this.#maxChars = maxChars
    this.texts = new Texts(maxChars)
  }

  start(name: XmlName, attrs: XmlAttrs): void {
    const depth = ++this.#depth
    if (this.#skipDepth !== 0) return
    if (this.#text !== undefined) {
      this.#text.start(name, attrs)
      return
    }
    const dsp = name.ns === NS.dsp
    if (depth === 1) {
      if (!dsp || name.local !== 'drawing') throw unexpectedRoot(name, this.#part)
    } else if (this.#shapeDepth !== 0) {
      if (dsp && name.local === 'txBody') {
        this.#text = new TextBodyReader((p) => this.texts.add(p), this.#maxChars, 'block')
        this.#textDepth = depth
      } else this.#skipDepth = depth
    } else if (dsp && name.local === 'sp') this.#shapeDepth = depth
  }

  end(name: XmlName): void {
    const depth = this.#depth--
    if (this.#skipDepth !== 0) {
      if (depth === this.#skipDepth) this.#skipDepth = 0
      return
    }
    if (this.#text !== undefined) {
      if (depth === this.#textDepth) this.#text = undefined
      else this.#text.end(name)
      return
    }
    if (depth === this.#shapeDepth) this.#shapeDepth = 0
  }

  text(text: string): void {
    if (this.#skipDepth === 0) this.#text?.text(text)
  }
}
