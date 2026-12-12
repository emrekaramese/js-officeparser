import { DocError } from '../../api/errors'
import type { Scheduler } from '../../core/scheduler'
import { detach } from '../../core/strings'
import type { OpcPackage } from '../../opc/package'
import { NS } from '../../xml/namespaces'
import { unexpectedRoot, type XmlAttrs, type XmlHandler, type XmlName } from '../../xml/parse'
import { isOn } from '../../xml/xsd'

/** A numbering reference: a `w:numPr`'s `w:numId` and `w:ilvl`, or what a style chain gives of them. */
export interface NumRef {
  /** `w:numId@w:val` as written. */
  readonly numId: string | undefined
  /** `w:ilvl@w:val` as an integer, any value (see numberingLevel); undefined when no `w:ilvl` with a value is there. */
  readonly ilvl: number | undefined
}

/** What a style gives through its chain: the style, then its `basedOn` ancestors, cycle-safe (see readStyles). */
export interface ResolvedStyle {
  /** The first outline level of the chain (0–9; see outlineLevel). */
  readonly outline: number | undefined
  /** The heading level of the nearest built-in name of the chain (see builtInLevel). */
  readonly builtIn: number | undefined
  /** The nearest `numId` and the nearest `ilvl` of the chain, each on its own; undefined when it has neither. */
  readonly numbering: NumRef | undefined
  /** The number of styles in the chain. */
  readonly length: number
}

/** The outline level of body text: a paragraph that has it is not a heading. */
const BODY_TEXT = 9

const INTEGER = /^[+-]?\d+$/

const HEADING_NAME = /^heading ([1-9])$/i

const TITLE_NAME = /^title$/i

/** Steps of the chain walk between two ticks of the scheduler (which check the signal and may yield). */
const CHECK_EVERY = 1024

/** A decimal integer (xsd:integer, surrounding white space ignored); undefined when absent or not one. */
export function integer(value: string | undefined): number | undefined {
  const s = value?.trim()
  return s !== undefined && INTEGER.test(s) ? Number(s) : undefined
}

/**
 * A `w:ilvl@w:val`, in a paragraph or a style: the integer as written (see integer), any value, and 0 when the value
 * is not an integer (DOCX-11: an ilvl that is not a number is 0); undefined when there is no value, so the `w:ilvl`
 * counts as not written. Numbering.listKind clamps the level to 0–8.
 */
export function numberingLevel(value: string | undefined): number | undefined {
  return value === undefined ? undefined : (integer(value) ?? 0)
}

/**
 * A `w:outlineLvl@w:val`: 0–8 is a heading level less one, 9 body text. Any other value, or one that is not an
 * integer, counts as not written: undefined.
 */
export function outlineLevel(value: string | undefined): number | undefined {
  const n = integer(value)
  return n !== undefined && n >= 0 && n <= BODY_TEXT ? n : undefined
}

/**
 * The heading level of a built-in style name: `heading N` (N 1–9) gives N, `Title` 1; ASCII case and surrounding
 * white space are ignored. Any other name gives undefined.
 */
function builtInLevel(name: string | undefined): number | undefined {
  if (name === undefined) return undefined
  const s = name.trim()
  const heading = HEADING_NAME.exec(s)
  if (heading !== null) return Number(heading[1])
  return TITLE_NAME.test(s) ? 1 : undefined
}

/**
 * The styles of a Word document (spec §8.3), with each chain resolved once (see readStyles). Style ids are only map
 * keys; no decision depends on them.
 */
export class StyleSheet {
  /** No styles: a document without a styles part, or whose styles part was skipped. */
  static readonly EMPTY: StyleSheet = new StyleSheet(new Map(), undefined, new Map())

  readonly #paragraphs: ReadonlyMap<string, ResolvedStyle>
  readonly #defaultParagraph: ResolvedStyle | undefined
  readonly #numbering: ReadonlyMap<string, ResolvedStyle>

  /** The resolved chains of the paragraph styles by id, of the default paragraph style, of the numbering styles. */
  constructor(
    paragraphs: ReadonlyMap<string, ResolvedStyle>,
    defaultParagraph: ResolvedStyle | undefined,
    numbering: ReadonlyMap<string, ResolvedStyle>,
  ) {
    this.#paragraphs = paragraphs
    this.#defaultParagraph = defaultParagraph
    this.#numbering = numbering
  }

  /**
   * The heading level (1–9) of a paragraph of style `pStyle` whose own `w:outlineLvl` is `own` (see outlineLevel),
   * or undefined for a paragraph that is not a heading (DOCX-08, DOCX-09). An own level of 0–8 gives own + 1 and 9
   * gives undefined; otherwise the first outline level of the paragraph's chain decides by the same rule (the chain
   * of `pStyle`, or of the default paragraph style when `pStyle` is absent or unknown), and without one the nearest
   * built-in name of the chain (`heading N` → N, `Title` → 1).
   */
  headingLevel(pStyle: string | undefined, own: number | undefined): number | undefined {
    const chain = this.#paragraph(pStyle)
    const outline = own !== undefined && Number.isInteger(own) && own >= 0 && own <= BODY_TEXT ? own : chain?.outline
    if (outline !== undefined) return outline === BODY_TEXT ? undefined : outline + 1
    return chain?.builtIn
  }

  /**
   * The numbering the chain of a paragraph of style `pStyle` gives it (the chain as for headingLevel): its nearest
   * `numId` and its nearest `ilvl`, each on its own, as every paragraph property is inherited on its own (the `ilvl`
   * need not come from the style that gives the `numId`); undefined when it has neither.
   */
  paragraphNumbering(pStyle: string | undefined): NumRef | undefined {
    return this.#paragraph(pStyle)?.numbering
  }

  /** The numbering the numbering style `styleId` gives through its chain, as for paragraphNumbering. */
  styleNumbering(styleId: string): NumRef | undefined {
    return this.#numbering.get(styleId)?.numbering
  }

  #paragraph(pStyle: string | undefined): ResolvedStyle | undefined {
    return (pStyle === undefined ? undefined : this.#paragraphs.get(pStyle)) ?? this.#defaultParagraph
  }
}

/**
 * Reads the styles part `part` of a Word document (spec §8.3): the `w:style` elements of type `paragraph` (also when
 * `w:type` is absent) and `numbering`, each with its `w:name`, `w:basedOn`, `w:pPr/w:outlineLvl` and
 * `w:pPr/w:numPr` (`w:ilvl`, `w:numId`). A style without `w:styleId` is left out, as is a second style of a type and
 * id. Of each property the first valid one counts (an outline level outside 0–9 is not valid, see outlineLevel; a
 * `w:ilvl` or `w:numId` is valid when it has a value, see numberingLevel). The default paragraph style is the last
 * paragraph style whose `w:default` is on (isOn).
 *
 * Each style's chain is resolved once, when the part has been read: the style, then its `basedOn` style of the same
 * type, and so on, until a style without `basedOn` or with an unknown one, or one already in the chain (a cycle ends
 * silently). A chain of more than `maxXmlDepth` styles throws DocError LIMIT_EXCEEDED (`maxXmlDepth`, `part`),
 * whether a paragraph uses it or not.
 *
 * Throws the errors of OpcPackage.parse, and CORRUPT (unexpectedRoot) when the root element is not `w:styles`: the
 * caller reads the part as one that may be skipped (readSecondary).
 */
export async function readStyles(pkg: OpcPackage, part: string): Promise<StyleSheet> {
  const reader = new StylesReader(part)
  await pkg.parse(part, reader)
  const { limits, scheduler } = pkg.ctx
  const paragraphs = await resolveChains(reader.paragraphs, limits.maxXmlDepth, part, scheduler)
  const numbering = await resolveChains(reader.numbering, limits.maxXmlDepth, part, scheduler)
  const byDefault = reader.defaultParagraph
  return new StyleSheet(paragraphs, byDefault === undefined ? undefined : paragraphs.get(byDefault.id), numbering)
}

/** A style as it is read, before its chain is resolved. */
interface Style {
  readonly id: string
  name: string | undefined
  basedOn: string | undefined
  outline: number | undefined
  numId: string | undefined
  ilvl: number | undefined
}

/** Collects the styles of a styles part (see readStyles). */
class StylesReader implements XmlHandler {
  readonly paragraphs: Map<string, Style> = new Map()
  readonly numbering: Map<string, Style> = new Map()
  /** The last paragraph style whose `w:default` is on. */
  defaultParagraph: Style | undefined
  readonly #part: string
  #depth = 0
  /** The open `w:style` (depth 2) that is read; undefined when there is none. */
  #style: Style | undefined
  /** Whether the `w:pPr` of #style (depth 3) is open. */
  #pPr = false
  /** Whether the `w:numPr` of that `w:pPr` (depth 4) is open. */
  #numPr = false

  constructor(part: string) {
    this.#part = part
  }

  start(name: XmlName, attrs: XmlAttrs): void {
    const depth = ++this.#depth
    if (depth === 1) {
      if (name.ns !== NS.w || name.local !== 'styles') throw unexpectedRoot(name, this.#part)
      return
    }
    if (name.ns !== NS.w) return
    if (depth === 2) {
      if (name.local === 'style') this.#startStyle(attrs)
      return
    }
    const style = this.#style
    if (style === undefined) return
    const val = attrs.get('val', NS.w)
    if (depth === 3) {
      if (name.local === 'name') style.name ??= val
      else if (name.local === 'basedOn') style.basedOn ??= val
      else if (name.local === 'pPr') this.#pPr = true
    } else if (depth === 4 && this.#pPr) {
      if (name.local === 'outlineLvl') style.outline ??= outlineLevel(val)
      else if (name.local === 'numPr') this.#numPr = true
    } else if (depth === 5 && this.#numPr) {
      if (name.local === 'numId') style.numId ??= val === undefined ? undefined : detach(val)
      else if (name.local === 'ilvl') style.ilvl ??= numberingLevel(val)
    }
  }

  end(): void {
    const depth = this.#depth--
    if (depth === 2) this.#style = undefined
    else if (depth === 3) this.#pPr = false
    else if (depth === 4) this.#numPr = false
  }

  text(): void {}

  #startStyle(attrs: XmlAttrs): void {
    const type = attrs.get('type', NS.w) ?? 'paragraph'
    const styles = type === 'paragraph' ? this.paragraphs : type === 'numbering' ? this.numbering : undefined
    const id = attrs.get('styleId', NS.w)
    if (styles === undefined || id === undefined || styles.has(id)) return
    const style: Style = {
      id: detach(id),
      name: undefined,
      basedOn: undefined,
      outline: undefined,
      numId: undefined,
      ilvl: undefined,
    }
    styles.set(style.id, style)
    this.#style = style
    const mark = attrs.get('default', NS.w)
    if (styles === this.paragraphs && mark !== undefined && isOn(mark)) this.defaultParagraph = style
  }
}

/** The chain of `style` whose rest (the chain of its `basedOn` style) resolved to `rest`, of `length` styles. */
function extend(style: Style, rest: ResolvedStyle | undefined, length: number): ResolvedStyle {
  const own = style.numId !== undefined || style.ilvl !== undefined
  return {
    outline: style.outline ?? rest?.outline,
    builtIn: builtInLevel(style.name) ?? rest?.builtIn,
    numbering: own
      ? { numId: style.numId ?? rest?.numbering?.numId, ilvl: style.ilvl ?? rest?.numbering?.ilvl }
      : rest?.numbering,
    length,
  }
}

/**
 * Resolves the chain of every style of `styles` (see readStyles), each style once: a walk goes up from a style until
 * a resolved one, the end of the chain or a cycle, then resolves the styles it passed from the top down. Every
 * CHECK_EVERY steps it ticks the scheduler.
 */
async function resolveChains(
  styles: ReadonlyMap<string, Style>,
  maxDepth: number,
  part: string,
  scheduler: Scheduler,
): Promise<Map<string, ResolvedStyle>> {
  const tooLong = (): DocError =>
    new DocError('LIMIT_EXCEEDED', `Style chains are longer than maxXmlDepth (${maxDepth})`, {
      limit: 'maxXmlDepth',
      part,
    })
  const resolved = new Map<string, ResolvedStyle>()
  /** The styles of the walk that are not resolved yet, from where it started up, and their indexes. */
  const path: Style[] = []
  const onPath = new Map<string, number>()
  let steps = 0
  for (const start of styles.values()) {
    path.length = 0
    onPath.clear()
    let next: Style | undefined = start
    let rest: ResolvedStyle | undefined
    let cycle = -1
    while (next !== undefined) {
      if (++steps % CHECK_EVERY === 0) await scheduler.tick()
      rest = resolved.get(next.id)
      if (rest !== undefined) break
      const at = onPath.get(next.id)
      if (at !== undefined) {
        cycle = at
        break
      }
      // `next` is another style of the chain of path[0]: with it, that chain would be too long.
      if (path.length === maxDepth) throw tooLong()
      onPath.set(next.id, path.length)
      path.push(next)
      next = next.basedOn === undefined ? undefined : styles.get(next.basedOn)
    }
    let end = path.length
    if (cycle !== -1) {
      // The chain of a style of the cycle is the cycle from that style on. Going round it twice from the end gives
      // each style the whole cycle after it, so the first value found is the one its own chain gives.
      const members = path.length - cycle
      for (let k = 2 * members - 1; k >= 0; k--) {
        rest = extend(path[cycle + (k % members)] as Style, rest, members)
        if (k < members) resolved.set((path[cycle + k] as Style).id, rest)
      }
      end = cycle
    }
    for (let i = end - 1; i >= 0; i--) {
      const length = 1 + (rest?.length ?? 0)
      if (length > maxDepth) throw tooLong()
      rest = extend(path[i] as Style, rest, length)
      resolved.set((path[i] as Style).id, rest)
    }
  }
  return resolved
}
