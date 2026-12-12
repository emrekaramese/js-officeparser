import { DocError } from '../../api/errors'
import { detach } from '../../core/strings'
import type { OpcPackage } from '../../opc/package'
import { NS } from '../../xml/namespaces'
import { unexpectedRoot, type XmlAttrs, type XmlHandler, type XmlName } from '../../xml/parse'
import { integer, type NumRef, type StyleSheet } from './styles'

/** What a numbered paragraph is: its list level (0–8) and whether its numbers count (not bullets). */
export interface ListKind {
  readonly level: number
  readonly ordered: boolean
}

/** A `w:lvl` as read: its `w:numFmt@w:val` as `bullet`, `none` or `numbered` (any other value), undefined without. */
export interface Level {
  readonly format: 'bullet' | 'none' | 'numbered' | undefined
}

/** A `w:abstractNum` as read: its `w:numStyleLink@w:val` and its levels by `w:lvl@w:ilvl`. */
export interface AbstractNum {
  readonly link: string | undefined
  readonly levels: ReadonlyMap<number, Level>
}

/** A `w:num` as read: its `w:abstractNumId@w:val` and the `w:lvl` of its `w:lvlOverride`s by `w:lvlOverride@w:ilvl`. */
export interface Num {
  readonly abstractNumId: number | undefined
  readonly overrides: ReadonlyMap<number, Level>
}

/** The highest list level. */
const MAX_LEVEL = 8

/**
 * The numbering definitions of a Word document (spec §8.3; see readNumbering). Ids are integers (see integer) used
 * only as map keys.
 */
export class Numbering {
  /** No definitions: a document without a numbering part, or whose numbering part was skipped. */
  static readonly EMPTY: Numbering = new Numbering(new Map(), new Map(), 0, '')

  readonly #nums: ReadonlyMap<number, Num>
  readonly #abstracts: ReadonlyMap<number, AbstractNum>
  readonly #maxDepth: number
  readonly #part: string

  /** The `w:num`s by `numId` and `w:abstractNum`s by `abstractNumId`, the bound on link chains and the part's name. */
  constructor(
    nums: ReadonlyMap<number, Num>,
    abstracts: ReadonlyMap<number, AbstractNum>,
    maxDepth: number,
    part: string,
  ) {
    this.#nums = nums
    this.#abstracts = abstracts
    this.#maxDepth = maxDepth
    this.#part = part
  }

  /**
   * The list kind of a paragraph whose numbering is `ref` (DOCX-10…DOCX-12), or undefined when it is not a list item.
   *
   * - `ref.numId` names a `w:num` (see #num); none, or numId 0, gives undefined.
   * - Its `w:abstractNumId` names a `w:abstractNum`; when that one has a `w:numStyleLink`, the `numId` that
   *   `styles.styleNumbering` gives the linked numbering style is followed to its `w:abstractNum`, and so on (see
   *   #definition). An abstract numbering that is missing, a link that does not resolve or a cycle gives undefined.
   * - The level is `ref.ilvl` (an integer; absent is 0) clamped to 0–8. Its `w:numFmt` comes from the `w:lvl` of the
   *   paragraph's own `w:num`'s `w:lvlOverride` of that level, then from the abstract numbering's `w:lvl` of that
   *   level. Neither `w:lvl` gives undefined; a level without `w:numFmt` is `decimal`.
   * - `bullet` gives an unordered item, `none` undefined, any other format an ordered one.
   *
   * Throws DocError LIMIT_EXCEEDED (`maxXmlDepth`) when the link chain is longer than maxXmlDepth.
   */
  listKind(ref: NumRef, styles: StyleSheet): ListKind | undefined {
    const num = this.#num(ref.numId)
    if (num === undefined) return undefined
    const abstract = this.#definition(num, styles)
    if (abstract === undefined) return undefined
    const level = Math.min(Math.max(ref.ilvl ?? 0, 0), MAX_LEVEL)
    const override = num.overrides.get(level)
    const own = abstract.levels.get(level)
    if (override === undefined && own === undefined) return undefined
    const format = override?.format ?? own?.format ?? 'numbered'
    return format === 'none' ? undefined : { level, ordered: format === 'numbered' }
  }

  /** The `w:num` that `numId` names, compared as an integer; numId 0 (numbering removed) names none. */
  #num(numId: string | undefined): Num | undefined {
    const id = integer(numId)
    return id === undefined || id === 0 ? undefined : this.#nums.get(id)
  }

  /**
   * The abstract numbering that defines `num`'s levels: its own, or where its `w:numStyleLink` chain ends. The chain
   * holds each abstract numbering it reaches once: reaching one again is a cycle (undefined). One that would hold more
   * than maxXmlDepth throws LIMIT_EXCEEDED.
   */
  #definition(num: Num, styles: StyleSheet): AbstractNum | undefined {
    const chain = new Set<number>()
    let id = num.abstractNumId
    for (;;) {
      const abstract = id === undefined ? undefined : this.#abstracts.get(id)
      if (id === undefined || abstract === undefined || chain.has(id)) return undefined
      if (chain.size === this.#maxDepth)
        throw new DocError('LIMIT_EXCEEDED', `Numbering style links are longer than maxXmlDepth (${this.#maxDepth})`, {
          limit: 'maxXmlDepth',
          part: this.#part,
        })
      chain.add(id)
      if (abstract.link === undefined) return abstract
      id = this.#num(styles.styleNumbering(abstract.link)?.numId)?.abstractNumId
    }
  }
}

/**
 * Reads the numbering part `part` of a Word document (spec §8.3): each `w:abstractNum` with its `w:numStyleLink` and
 * its `w:lvl`s' `w:numFmt`, each `w:num` with its `w:abstractNumId` and its `w:lvlOverride`s' `w:lvl/w:numFmt`.
 * `numId`, `abstractNumId` and `ilvl` are integers (see integer); an element whose id is not one is left out. Of an
 * id, the first `w:num`, the first `w:abstractNum` and in each the first `w:lvl` of a level count; of each property
 * the first valid one (an integer `w:abstractNumId`, a `w:numStyleLink` or `w:numFmt` with a value). The `w:ilvl` of
 * a `w:lvl` in a `w:lvlOverride` is not read: the override's own decides.
 *
 * Throws the errors of OpcPackage.parse, and CORRUPT (unexpectedRoot) when the root element is not `w:numbering`: the
 * caller reads the part as one that may be skipped (readSecondary).
 */
export async function readNumbering(pkg: OpcPackage, part: string): Promise<Numbering> {
  const reader = new NumberingReader(part)
  await pkg.parse(part, reader)
  return new Numbering(reader.nums, reader.abstracts, pkg.ctx.limits.maxXmlDepth, part)
}

/** A level while it is read. */
interface OpenLevel {
  format: Level['format']
}

/** Collects the definitions of a numbering part (see readNumbering). */
class NumberingReader implements XmlHandler {
  readonly nums: Map<number, Num> = new Map()
  readonly abstracts: Map<number, AbstractNum> = new Map()
  readonly #part: string
  #depth = 0
  /** The open `w:abstractNum` (depth 2) that is read, its link and levels; undefined when there is none. */
  #abstract: { link: string | undefined; readonly levels: Map<number, Level> } | undefined
  /** The open `w:num` (depth 2) that is read, its abstractNumId and overrides; undefined when there is none. */
  #num: { abstractNumId: number | undefined; readonly overrides: Map<number, Level> } | undefined
  /** The level of the open `w:lvlOverride` (depth 3) of #num; undefined when there is none or it has no level. */
  #overrideLevel: number | undefined
  /** The open `w:lvl` that is read; undefined when there is none. */
  #level: OpenLevel | undefined
  /** The depth of #level. */
  #levelDepth = 0

  constructor(part: string) {
    this.#part = part
  }

  start(name: XmlName, attrs: XmlAttrs): void {
    const depth = ++this.#depth
    if (depth === 1) {
      if (name.ns !== NS.w || name.local !== 'numbering') throw unexpectedRoot(name, this.#part)
      return
    }
    if (name.ns !== NS.w) return
    const local = name.local
    if (depth === 2) {
      if (local === 'abstractNum') this.#startAbstract(integer(attrs.get('abstractNumId', NS.w)))
      else if (local === 'num') this.#startNum(integer(attrs.get('numId', NS.w)))
    } else if (depth === 3) {
      const abstract = this.#abstract
      const num = this.#num
      if (abstract !== undefined) {
        if (local === 'numStyleLink') {
          const val = attrs.get('val', NS.w)
          abstract.link ??= val === undefined ? undefined : detach(val)
        } else if (local === 'lvl') this.#startLevel(abstract.levels, integer(attrs.get('ilvl', NS.w)), depth)
      } else if (num !== undefined) {
        if (local === 'abstractNumId') num.abstractNumId ??= integer(attrs.get('val', NS.w))
        else if (local === 'lvlOverride') this.#overrideLevel = integer(attrs.get('ilvl', NS.w))
      }
    } else if (depth === 4 && local === 'lvl' && this.#num !== undefined && this.#overrideLevel !== undefined) {
      this.#startLevel(this.#num.overrides, this.#overrideLevel, depth)
    } else if (depth === this.#levelDepth + 1 && local === 'numFmt' && this.#level !== undefined) {
      const val = attrs.get('val', NS.w)
      if (val !== undefined) this.#level.format ??= val === 'bullet' || val === 'none' ? val : 'numbered'
    }
  }

  end(): void {
    const depth = this.#depth--
    if (depth === this.#levelDepth) {
      this.#level = undefined
      this.#levelDepth = 0
    }
    if (depth === 2) {
      this.#abstract = undefined
      this.#num = undefined
    } else if (depth === 3) this.#overrideLevel = undefined
  }

  text(): void {}

  #startAbstract(id: number | undefined): void {
    if (id === undefined || this.abstracts.has(id)) return
    this.#abstract = { link: undefined, levels: new Map() }
    this.abstracts.set(id, this.#abstract)
  }

  #startNum(id: number | undefined): void {
    if (id === undefined || this.nums.has(id)) return
    this.#num = { abstractNumId: undefined, overrides: new Map() }
    this.nums.set(id, this.#num)
  }

  /** A `w:lvl` of level `ilvl` at `depth`, read into `levels` unless that level is already there. */
  #startLevel(levels: Map<number, Level>, ilvl: number | undefined, depth: number): void {
    if (ilvl === undefined || levels.has(ilvl)) return
    const level: OpenLevel = { format: undefined }
    levels.set(ilvl, level)
    this.#level = level
    this.#levelDepth = depth
  }
}
