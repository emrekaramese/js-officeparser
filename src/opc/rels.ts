import { detach, StringJoiner } from '../core/strings'
import { NS } from '../xml/namespaces'
import type { XmlAttrs, XmlHandler, XmlName } from '../xml/parse'
import { resolveTarget, resolveTargetUndecoded } from './part-name'

/**
 * The relationship kinds the readers follow (the last path segment of the type URI, see relKind), in both spellings
 * where Transitional and Strict differ: from the package (main part, core and extended properties), a presentation
 * (slides), a slide (notes), a Word main part (styles, numbering, notes, comments, headers and footers) and any story
 * part, slide or notes slide (SmartArt, altChunks). A relationship of another kind, or an external one, is never
 * followed: only its Id is kept (see Rels).
 */
const FOLLOWED = [
  'officeDocument',
  'core-properties',
  'coreProperties',
  'extended-properties',
  'extendedProperties',
  'slide',
  'notesSlide',
  'styles',
  'numbering',
  'footnotes',
  'endnotes',
  'comments',
  'header',
  'footer',
  'aFChunk',
  'diagramData',
  'diagramDrawing',
] as const

/** A kind of relationship that is followed (see FOLLOWED). */
export type RelKind = (typeof FOLLOWED)[number]

/** The code of each followed kind in a Rels: its index in FOLLOWED plus one; 0 is a relationship that is not followed. */
const CODES: ReadonlyMap<string, number> = new Map(FOLLOWED.map((kind, i) => [kind, i + 1]))

/** A relationship that is followed: internal (no TargetMode="External"), of a kind in FOLLOWED. */
export interface Relationship {
  readonly id: string
  readonly kind: RelKind
  /**
   * A part name (see resolveTarget), or its undecoded form (see resolveTargetUndecoded) when only that names an entry
   * of the archive.
   */
  readonly target: string
}

/** The last path segment of a relationship type URI. */
export function relKind(type: string): string {
  return type.slice(type.lastIndexOf('/') + 1)
}

/**
 * The relationships of a part (or of the package), as the package keeps them for the whole extraction: so that what is
 * held follows what the readers use, not the length of the rels part (spec §5.2), each relationship keeps its Id and,
 * when it is followed (see FOLLOWED), its kind and its target as written. The texts are one string and the rest one
 * Int32Array, about the characters of those Ids and targets and 12 bytes per relationship. A target is resolved
 * against the source part when it is asked for, the same way each time (see targetAt). The Id of a relationship that
 * is not followed is kept because it still hides a later relationship with that Id from a lookup (see indexOf).
 */
export class Rels {
  /** No relationships: a part without a rels part, or one whose rels part was skipped. */
  static readonly EMPTY: Rels = new Rels('', new Int32Array(0), '', () => false)
  readonly #text: string
  /** Per relationship, in document order: the end of its Id in #text, the end of its target, its kind's code. */
  readonly #entries: Int32Array
  readonly #source: string
  readonly #has: (part: string) => boolean
  /** The relationships' indexes sorted by Id, then by index; made at the first lookup by Id. */
  #order: Int32Array | undefined

  /** See RelsReader.rels. */
  constructor(text: string, entries: Int32Array, source: string, has: (part: string) => boolean) {
    this.#text = text
    this.#entries = entries
    this.#source = source
    this.#has = has
  }

  /** The number of relationships, followed or not: an index is below it. */
  get length(): number {
    return this.#entries.length / 3
  }

  /**
   * The index of the first relationship whose Id is `id`, when it is followed; -1 when there is none, or when that
   * first one is not followed (it is external or of another kind: a later one with the Id is never found).
   */
  indexOf(id: string): number {
    this.#order ??= this.#sort()
    const order = this.#order
    // The first position whose Id is not before `id`: of the relationships with that Id, the first.
    let lo = 0
    let hi = order.length
    while (lo < hi) {
      const mid = (lo + hi) >>> 1
      if (this.#compare(order[mid] as number, id) < 0) lo = mid + 1
      else hi = mid
    }
    const i = order[lo]
    return i !== undefined && this.#compare(i, id) === 0 && this.kindAt(i) !== undefined ? i : -1
  }

  /** The kind of the relationship at `index`; undefined when it is not followed, or there is none. */
  kindAt(index: number): RelKind | undefined {
    const code = this.#entries[3 * index + 2]
    return code ? FOLLOWED[code - 1] : undefined
  }

  /**
   * The target of the followed relationship at `index`, resolved against the source part: the decoded part name of the
   * target as written (resolveTarget), unless the archive has no such entry but has one under the undecoded name, as
   * some producers (System.IO.Packaging) store URI-escaped item names such as `ppt/notes%201.xml`.
   */
  targetAt(index: number): string {
    const e = this.#entries
    // A copy: a slice of #text would keep it alive after the extraction, as the subject of the last regular expression.
    const target = detach(this.#text.slice(e[3 * index], e[3 * index + 1]))
    const decoded = resolveTarget(this.#source, target)
    if (this.#has(decoded)) return decoded
    const undecoded = resolveTargetUndecoded(this.#source, target)
    return undecoded !== decoded && this.#has(undecoded) ? undecoded : decoded
  }

  /** The relationship whose Id is `id` (see indexOf); undefined when there is none or it is not followed. */
  get(id: string): Relationship | undefined {
    const i = this.indexOf(id)
    return i === -1 ? undefined : this.#at(i)
  }

  /** The followed relationships of `kinds`, in document order. */
  *of(...kinds: RelKind[]): Generator<Relationship> {
    for (let i = 0; i < this.length; i++) {
      const kind = this.kindAt(i)
      if (kind !== undefined && kinds.includes(kind)) yield this.#at(i)
    }
  }

  /** The first followed relationship of `kinds`; undefined when there is none. */
  first(...kinds: RelKind[]): Relationship | undefined {
    for (const rel of this.of(...kinds)) return rel
    return undefined
  }

  #at(index: number): Relationship {
    return { id: this.#id(index), kind: this.kindAt(index) as RelKind, target: this.targetAt(index) }
  }

  #id(index: number): string {
    return this.#text.slice(this.#start(index), this.#entries[3 * index])
  }

  /** Where the Id of the relationship at `index` starts in #text: where the one before it ends. */
  #start(index: number): number {
    return index === 0 ? 0 : (this.#entries[3 * index - 2] as number)
  }

  /** Compares the Id of the relationship at `index` with `id`, by UTF-16 code units as `<` does. */
  #compare(index: number, id: string): number {
    return compareRange(this.#text, this.#start(index), this.#entries[3 * index] as number, id, 0, id.length)
  }

  #sort(): Int32Array {
    const text = this.#text
    const end = this.#entries
    const order = new Int32Array(this.length).map((_, i) => i)
    return order.sort(
      (a, b) =>
        compareRange(text, this.#start(a), end[3 * a] as number, text, this.#start(b), end[3 * b] as number) || a - b,
    )
  }
}

/** Compares `a` from `aStart` to `aEnd` with `b` from `bStart` to `bEnd`, by UTF-16 code units as `<` does. */
function compareRange(a: string, aStart: number, aEnd: number, b: string, bStart: number, bEnd: number): number {
  const n = Math.min(aEnd - aStart, bEnd - bStart)
  for (let k = 0; k < n; k++) {
    const d = a.charCodeAt(aStart + k) - b.charCodeAt(bStart + k)
    if (d !== 0) return d
  }
  return aEnd - aStart - (bEnd - bStart)
}

/**
 * Collects the relationships of a rels part in document order (see Rels). A Relationship without a Type or a Target
 * is left out; a missing Id reads as ''.
 */
export class RelsReader implements XmlHandler {
  readonly #text = new StringJoiner()
  /** See Rels: three numbers per relationship, the first #length of them used. */
  #entries = new Int32Array(24)
  #length = 0

  start(name: XmlName, attrs: XmlAttrs): void {
    if (name.ns !== NS.pr || name.local !== 'Relationship') return
    const type = attrs.get('Type')
    const target = attrs.get('Target')
    if (type === undefined || target === undefined) return
    const code = attrs.get('TargetMode') === 'External' ? 0 : (CODES.get(relKind(type)) ?? 0)
    const text = this.#text
    text.append(attrs.get('Id') ?? '')
    const idEnd = text.length
    if (code !== 0) text.append(target)
    if (this.#length === this.#entries.length) {
      const grown = new Int32Array(2 * this.#length)
      grown.set(this.#entries)
      this.#entries = grown
    }
    const e = this.#entries
    e[this.#length++] = idEnd
    e[this.#length++] = text.length
    e[this.#length++] = code
  }

  end(): void {}

  text(): void {}

  /**
   * The relationships read, whose internal targets resolve against the part name `sourcePart`; `has` tells whether
   * the archive has an entry of a name (see Rels.targetAt).
   */
  rels(sourcePart: string, has: (part: string) => boolean): Rels {
    return new Rels(this.#text.take(), this.#entries.slice(0, this.#length), sourcePart, has)
  }
}
