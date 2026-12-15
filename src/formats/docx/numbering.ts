import { DocError } from '../../api/errors'
import { HELD, type HeldBudget } from '../../core/budget'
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
 * What the `w:numStyleLink` chain of an abstract numbering resolves to (see Numbering.#definition): the abstract
 * numbering it ends at (undefined for a link that does not resolve, or a cycle) and the number of abstract numberings
 * it holds; or 'too long' for a chain of more than maxXmlDepth.
 */
type ChainEnd = { readonly end: AbstractNum | undefined; readonly length: number } | 'too long'

/**
 * An id of the numbering part (`numId`, `abstractNumId`, `ilvl` of a definition): an integer (see integer) that is
 * safe, so two different ids never meet as one number; undefined otherwise, and the value is not an id.
 */
export function numberingId(value: string | undefined): number | undefined {
  const n = integer(value)
  return n !== undefined && Number.isSafeInteger(n) ? n : undefined
}

/**
 * The numbering definitions of a Word document (spec §8.3; see readNumbering). Ids are safe integers (see numberingId)
 * used only as map keys.
 */
export class Numbering {
  /** No definitions: a document without a numbering part, or whose numbering part was skipped. */
  static readonly EMPTY: Numbering = new Numbering(new Map(), new Map(), 0, '')

  readonly #nums: ReadonlyMap<number, Num>
  readonly #abstracts: ReadonlyMap<number, AbstractNum>
  readonly #maxDepth: number
  readonly #part: string
  /** What the chain of each abstract numbering resolved to so far, by abstractNumId, for the style sheet #endsOf. */
  readonly #ends: Map<number, ChainEnd> = new Map()
  /** The style sheet the chains in #ends were resolved with: the links go through its numbering styles. */
  #endsOf: StyleSheet | undefined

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
   * Throws DocError LIMIT_EXCEEDED (`maxXmlDepth`) when the link chain is longer than maxXmlDepth, on every call that
   * meets it.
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

  /** The `w:num` that `numId` names, compared as an id (see numberingId); numId 0 (numbering removed) names none. */
  #num(numId: string | undefined): Num | undefined {
    const id = numberingId(numId)
    return id === undefined || id === 0 ? undefined : this.#nums.get(id)
  }

  /**
   * The abstract numbering that defines `num`'s levels: its own, or where its `w:numStyleLink` chain ends. The chain
   * of an abstract numbering is itself, then the chain of the one its link leads to; it holds each abstract numbering
   * once, so reaching one again is a cycle (undefined). One that holds more than maxXmlDepth throws LIMIT_EXCEEDED.
   *
   * Each chain is resolved once for a style sheet (see #resolve) and kept in #ends: a paragraph costs a few lookups,
   * however long its chain, and a document's chains cost one step per abstract numbering in all. A call with another
   * style sheet starts over.
   */
  #definition(num: Num, styles: StyleSheet): AbstractNum | undefined {
    if (styles !== this.#endsOf) {
      this.#ends.clear()
      this.#endsOf = styles
    }
    const start = num.abstractNumId
    if (start === undefined || !this.#abstracts.has(start)) return undefined
    const chain = this.#ends.get(start) ?? this.#resolve(start, styles)
    if (chain === 'too long')
      throw new DocError('LIMIT_EXCEEDED', `Numbering style links are longer than maxXmlDepth (${this.#maxDepth})`, {
        limit: 'maxXmlDepth',
        part: this.#part,
      })
    return chain.end
  }

  /**
   * Resolves the chain of the abstract numbering `start` and keeps it in #ends, with the chain of every abstract
   * numbering the walk passes (the method of resolveChains in styles.ts): the walk follows the links from `start`
   * until an abstract numbering without a link, a link that does not resolve, one whose chain is known, or one already
   * on the walk (a cycle), then resolves the ones it passed from the last back. When the walk would pass more than
   * maxXmlDepth, only `start` is kept, as too long.
   */
  #resolve(start: number, styles: StyleSheet): ChainEnd {
    const path: number[] = []
    const onPath = new Map<number, number>()
    let next: number | undefined = start
    /** The chain after the walk's last abstract numbering; undefined when that one ends the chain. */
    let rest: ChainEnd | undefined
    let cycle = -1
    while (next !== undefined) {
      const known = this.#ends.get(next)
      if (known !== undefined) {
        rest = known
        break
      }
      const at = onPath.get(next)
      if (at !== undefined) {
        cycle = at
        break
      }
      if (path.length === this.#maxDepth) {
        this.#ends.set(start, 'too long')
        return 'too long'
      }
      onPath.set(next, path.length)
      path.push(next)
      const link: string | undefined = (this.#abstracts.get(next) as AbstractNum).link
      const linked: number | undefined =
        link === undefined ? undefined : this.#num(styles.styleNumbering(link)?.numId)?.abstractNumId
      next = linked !== undefined && this.#abstracts.has(linked) ? linked : undefined
    }
    let last = path.length
    if (cycle !== -1) {
      // Each abstract numbering of a cycle holds the whole cycle, then meets itself again.
      rest = { end: undefined, length: path.length - cycle }
      for (let i = cycle; i < path.length; i++) this.#ends.set(path[i] as number, rest)
      last = cycle
    }
    for (let i = last - 1; i >= 0; i--) {
      const id = path[i] as number
      let chain: ChainEnd
      if (rest === undefined) {
        // The walk's last one, and nothing after it: the end when it has no link, else a link that does not resolve.
        const abstract = this.#abstracts.get(id) as AbstractNum
        chain = { end: abstract.link === undefined ? abstract : undefined, length: 1 }
      } else if (rest === 'too long' || rest.length === this.#maxDepth) chain = 'too long'
      else chain = { end: rest.end, length: rest.length + 1 }
      this.#ends.set(id, chain)
      rest = chain
    }
    return this.#ends.get(start) as ChainEnd
  }
}

/**
 * Reads the numbering part `part` of a Word document (spec §8.3): each `w:abstractNum` with its `w:numStyleLink` and
 * its `w:lvl`s' `w:numFmt`, each `w:num` with its `w:abstractNumId` and its `w:lvlOverride`s' `w:lvl/w:numFmt`.
 * `numId`, `abstractNumId` and `ilvl` are safe integers (see numberingId); an element whose id is not one is left
 * out. Of an id, the first `w:num`, the first `w:abstractNum` and in each the first `w:lvl` of a level count; of each
 * property the first valid one (an id `w:abstractNumId`, a `w:numStyleLink` or `w:numFmt` with a value). The `w:ilvl`
 * of a `w:lvl` in a `w:lvlOverride` is not read: the override's own decides.
 *
 * Each definition kept (`w:num` or `w:abstractNum`, HELD.wordNum) and each level kept (HELD.wordLevel) is charged to
 * maxHeldBytes before it is stored: LIMIT_EXCEEDED past the limit. The definitions are held for the document; when
 * the part fails with any other error, what it charged is given back.
 *
 * Throws the errors of OpcPackage.parse, and CORRUPT (unexpectedRoot) when the root element is not `w:numbering`: the
 * caller reads the part as one that may be skipped (readSecondary).
 */
export async function readNumbering(pkg: OpcPackage, part: string): Promise<Numbering> {
  const held = pkg.ctx.held
  const reader = new NumberingReader(part, held)
  try {
    await pkg.parse(part, reader, true)
  } catch (err) {
    if (!(err instanceof DocError && err.code === 'LIMIT_EXCEEDED')) held.release(reader.heldBytes)
    throw err
  }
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
  readonly #held: HeldBudget
  #heldBytes = 0

  constructor(part: string, held: HeldBudget) {
    this.#part = part
    this.#held = held
  }

  /** What this reader charged to maxHeldBytes. */
  get heldBytes(): number {
    return this.#heldBytes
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
      if (local === 'abstractNum') this.#startAbstract(numberingId(attrs.get('abstractNumId', NS.w)))
      else if (local === 'num') this.#startNum(numberingId(attrs.get('numId', NS.w)))
    } else if (depth === 3) {
      const abstract = this.#abstract
      const num = this.#num
      if (abstract !== undefined) {
        if (local === 'numStyleLink') {
          const val = attrs.get('val', NS.w)
          abstract.link ??= val === undefined ? undefined : detach(val)
        } else if (local === 'lvl') this.#startLevel(abstract.levels, numberingId(attrs.get('ilvl', NS.w)), depth)
      } else if (num !== undefined) {
        if (local === 'abstractNumId') num.abstractNumId ??= numberingId(attrs.get('val', NS.w))
        else if (local === 'lvlOverride') this.#overrideLevel = numberingId(attrs.get('ilvl', NS.w))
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

  #charge(bytes: number): void {
    this.#held.charge(this.#part, bytes)
    this.#heldBytes += bytes
  }

  #startAbstract(id: number | undefined): void {
    if (id === undefined || this.abstracts.has(id)) return
    this.#charge(HELD.wordNum)
    this.#abstract = { link: undefined, levels: new Map() }
    this.abstracts.set(id, this.#abstract)
  }

  #startNum(id: number | undefined): void {
    if (id === undefined || this.nums.has(id)) return
    this.#charge(HELD.wordNum)
    this.#num = { abstractNumId: undefined, overrides: new Map() }
    this.nums.set(id, this.#num)
  }

  /** A `w:lvl` of level `ilvl` at `depth`, read into `levels` unless that level is already there. */
  #startLevel(levels: Map<number, Level>, ilvl: number | undefined, depth: number): void {
    if (ilvl === undefined || levels.has(ilvl)) return
    this.#charge(HELD.wordLevel)
    const level: OpenLevel = { format: undefined }
    levels.set(ilvl, level)
    this.#level = level
    this.#levelDepth = depth
  }
}
