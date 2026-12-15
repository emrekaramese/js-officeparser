import { Int32List } from '../core/int32-list'
import { detach, hash, StringJoiner } from '../core/strings'
import { NS } from '../xml/namespaces'
import type { XmlAttrs, XmlHandler, XmlName } from '../xml/parse'
import { MAX_PART_NAME_CHARS, resolveTarget, resolveTargetUndecoded } from './part-name'

/**
 * The relationship kinds the readers follow (the last path segment of the type URI, see relKind), in both spellings
 * where Transitional and Strict differ: from the package (main part, core and extended properties), a presentation
 * (slides), a slide (notes), a Word main part (styles, numbering, notes, comments, headers and footers, settings), a
 * workbook (worksheets, chart, dialog and macro sheets, shared strings, styles), a worksheet (its drawing) and any
 * story part, slide, notes slide or drawing (SmartArt, altChunks). A relationship of another kind, or an external one,
 * is never followed: only its Id is kept (see Rels).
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
  'worksheet',
  'chartsheet',
  'dialogsheet',
  'xlMacrosheet',
  'xlIntlMacrosheet',
  'sharedStrings',
  'drawing',
  'settings',
] as const

/** A kind of relationship that is followed (see FOLLOWED). */
export type RelKind = (typeof FOLLOWED)[number]

/** The code of each followed kind in a Rels: its index in FOLLOWED plus one; 0 is a relationship that is not followed. */
const CODES: ReadonlyMap<string, number> = new Map(FOLLOWED.map((kind, i) => [kind, i + 1]))

/** A relationship that is followed: internal (no TargetMode="External"), of a kind in FOLLOWED. */
/**
 * What tells a Rels whether the archive has an entry of a name: the package itself, never a closure made for one
 * package. Optimized code may keep a function it called; a shared method keeps nothing, while a closure would keep its
 * package, with every part and rels text it holds, until other code replaces it.
 */
export interface PartLookup {
  has(part: string): boolean
}

const NO_PARTS: PartLookup = { has: () => false }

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
 * when it is followed (see FOLLOWED), its kind and its target as written. The texts are one string, about one byte
 * per character (two for all of them once one is not Latin-1), and the rest two Int32Arrays: 12 bytes per relationship
 * and 4 for the index by Id (see idKey). A target is resolved against the source part when it is asked for, the same
 * way each time, and one asked for a second time is kept, within about twice the text (see targetAt). The Id of a
 * relationship that is not followed is kept because it still hides a later relationship with that Id from a lookup
 * (see indexOf).
 */
export class Rels {
  /** No relationships: a part without a rels part, or one whose rels part was skipped. */
  static readonly EMPTY: Rels = new Rels('', new Int32Array(0), '', NO_PARTS, new Int32Array(0))
  readonly #text: string
  /** Per relationship, in document order: the end of its Id in #text, the end of its target, its kind's code. */
  readonly #entries: Int32Array
  readonly #source: string
  readonly #parts: PartLookup
  /** The relationships' indexes sorted by Id, then by index (see sortById). */
  readonly #order: Int32Array
  /** 1 at the index of each relationship whose target was asked for (see targetAt); made when the first one is. */
  #asked: Uint8Array | undefined = undefined
  /** The resolved targets kept, by index (see targetAt), and their length in all. */
  readonly #kept = new Map<number, string>()
  #keptChars = 0

  /** See RelsReader.rels. */
  constructor(text: string, entries: Int32Array, source: string, parts: PartLookup, order: Int32Array) {
    this.#text = text
    this.#entries = entries
    this.#source = source
    this.#parts = parts
    this.#order = order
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
    const i = this.#order[this.idKey(id)] ?? -1
    return this.kindAt(i) === undefined ? -1 : i
  }

  /**
   * A number that names the Id `id`, the same for every relationship with that Id, followed or not: the position of
   * the first of them in the Id order, below `length`; -1 when no relationship has the Id. A binary search, about
   * log2(length) comparisons: each starts after the characters `id` shares with both Ids around the range left, as
   * every Id between them shares those too (they are sorted), so a prefix the Ids share is not read again at every
   * step.
   */
  idKey(id: string): number {
    const text = this.#text
    const e = this.#entries
    const order = this.#order
    // The first position whose Id is not before `id`: of the relationships with that Id, the first. loShared and
    // hiShared: the characters `id` shares with the Ids at lo - 1 and at hi.
    let lo = 0
    let hi = order.length
    let loShared = 0
    let hiShared = 0
    while (lo < hi) {
      const mid = (lo + hi) >>> 1
      const i = order[mid] as number
      const start = idStart(e, i)
      const length = (e[3 * i] as number) - start
      let p = Math.min(loShared, hiShared)
      while (p < length && p < id.length && text.charCodeAt(start + p) === id.charCodeAt(p)) p++
      if (p === id.length || (p < length && text.charCodeAt(start + p) > id.charCodeAt(p))) {
        hi = mid
        hiShared = p
      } else {
        lo = mid + 1
        loShared = p
      }
    }
    // The Id at hi (= lo) shares hiShared characters with `id`: all of them, and as many as it has, when it is `id`.
    const i = order[hi]
    return i !== undefined && hiShared === id.length && (e[3 * i] as number) - idStart(e, i) === id.length ? hi : -1
  }

  /** The kind of the relationship at `index`; undefined when it is not followed, or there is none. */
  kindAt(index: number): RelKind | undefined {
    const code = this.#entries[3 * index + 2]
    return code ? FOLLOWED[code - 1] : undefined
  }

  /** The Id of the relationship at `index`, which is below `length`. */
  idAt(index: number): string {
    return this.#text.slice(idStart(this.#entries, index), this.#entries[3 * index])
  }

  /**
   * The target of the relationship at `index`, which must be followed (kindAt gives its kind; the others keep no
   * target), resolved against the source part: the decoded part name of the target as written (resolveTarget), unless
   * the archive has no such entry but has one under the undecoded name, as some producers (System.IO.Packaging) store
   * URI-escaped item names such as `ppt/notes%201.xml`.
   *
   * A document may name one relationship as often as it likes (the sheets of a workbook, the frames of a slide), so a
   * target is not resolved again at each ask (spec §9): one asked for a second time is kept, and given as it is from
   * then on. One asked for once is not kept: the relationships a document names once each, however many, hold nothing
   * more (spec §5.2). Nor is one kept once the targets kept would pass twice the text and KEPT_SLACK characters, as the
   * name of a short target in a long folder is far longer than the target; it is then resolved at each ask.
   */
  targetAt(index: number): string {
    if (this.kindAt(index) === undefined) throw new RangeError(`No followed relationship at ${index}`)
    const kept = this.#kept.get(index)
    if (kept !== undefined) return kept
    const e = this.#entries
    // A copy: a slice of #text would keep it alive after the extraction, as the subject of the last regular expression.
    const target = detach(this.#text.slice(e[3 * index], e[3 * index + 1]))
    const part = this.#resolve(target)
    this.#asked ??= new Uint8Array(this.length)
    if (this.#asked[index] === 0) this.#asked[index] = 1
    else if (this.#keptChars + part.length <= 2 * this.#text.length + KEPT_SLACK) {
      // A copy: a name resolved to one piece of the target would be a slice of it and keep all of it alive.
      this.#kept.set(index, detach(part))
      this.#keptChars += part.length
    }
    return part
  }

  /** The part the target `target`, as written, names from the source part (see targetAt). */
  #resolve(target: string): string {
    const decoded = resolveTarget(this.#source, target)
    if (this.#parts.has(decoded)) return decoded
    const undecoded = resolveTargetUndecoded(this.#source, target)
    return undecoded !== decoded && this.#parts.has(undecoded) ? undecoded : decoded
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
    return { id: this.idAt(index), kind: this.kindAt(index) as RelKind, target: this.targetAt(index) }
  }
}

/**
 * The resolved targets a Rels keeps may be this many characters longer, in all, than twice the text it holds: a part
 * name longer than its target as written (the folder of the source part comes before it) is kept too, a few of them.
 */
const KEPT_SLACK = 4096

/**
 * What a Rels keeps of a followed target longer than MAX_PART_NAME_CHARS: its first MAX_PART_NAME_CHARS characters,
 * '…', then its length and a hash of all of it, so two long targets that differ anywhere stay different (as
 * ResultBuilder.skipPart tells long names apart). Only an archive crafted to hold an entry of that very name has such
 * a part: the relationship leads to a part that is not found, and what is held and done for it does not grow with
 * what the document writes (spec §5.2, §9).
 */
function standIn(target: string): string {
  // A copy: the slice would keep the whole attribute value alive.
  return detach(`${target.slice(0, MAX_PART_NAME_CHARS)}…${target.length}:${hash(target)}`)
}

/** An escape in a Target, `%` and two hex digits: one byte of the name it is written for. */
const ESCAPE = /%[0-9A-Fa-f]{2}/g

/**
 * Whether the Target `target`, as written, is longer than MAX_PART_NAME_CHARS, each escape (`%XX`) counting as one
 * character: a name of non-Latin letters is written with an escape for each of their bytes, six or nine characters
 * for a letter, and stays within the bound as long as its bytes do. A Target of more than three times the bound is
 * past it however it is written, so no more than that is ever scanned.
 */
function pastBound(target: string): boolean {
  if (target.length <= MAX_PART_NAME_CHARS) return false
  if (target.length > 3 * MAX_PART_NAME_CHARS) return true
  const escapes = target.match(ESCAPE)?.length ?? 0
  return target.length - 2 * escapes > MAX_PART_NAME_CHARS
}

/** Where the Id of the relationship at `index` of `entries` (see Rels) starts in the text: where the one before ends. */
function idStart(entries: Int32Array, index: number): number {
  return index === 0 ? 0 : (entries[3 * index - 2] as number)
}

/** Compares the parts of `text` from `aStart` to `aEnd` and from `bStart` to `bEnd`, by UTF-16 code units as `<` does. */
function compareRange(text: string, aStart: number, aEnd: number, bStart: number, bEnd: number): number {
  const n = Math.min(aEnd - aStart, bEnd - bStart)
  for (let k = 0; k < n; k++) {
    const d = text.charCodeAt(aStart + k) - text.charCodeAt(bStart + k)
    if (d !== 0) return d
  }
  return aEnd - aStart - (bEnd - bStart)
}

/** About how many characters sortById compares between two calls of its `tick`. */
const SORT_SLICE = 65_536

/**
 * The indexes of the relationships of `entries` (see Rels), whose Ids are in `text`, sorted by Id, then by index: a
 * bottom-up merge sort, which is stable, so the relationships of one Id stay in document order. A comparison costs up
 * to the length of the shorter Id, so Ids that share a long prefix make the sort slow (about n·log2(n) times that
 * length): `tick` is awaited each time some SORT_SLICE characters may have been compared (see merge), so the signal is
 * checked and the reading yields however long the Ids are (spec §5.2).
 */
async function sortById(text: string, entries: Int32Array, tick: () => Promise<void>): Promise<Int32Array> {
  const n = entries.length / 3
  let from = new Int32Array(n).map((_, i) => i)
  let to = new Int32Array(n)
  // Where merge is: the next of each run, the next place in `to`; and the characters compared since the last tick.
  const at = new Int32Array(4)
  for (let width = 1; width < n; width *= 2) {
    for (let lo = 0; lo < n; lo += 2 * width) {
      const mid = Math.min(lo + width, n)
      at[0] = lo
      at[1] = mid
      at[2] = lo
      while (!merge(text, entries, from, to, mid, Math.min(lo + 2 * width, n), at)) {
        at[3] = 0
        await tick()
      }
    }
    ;[from, to] = [to, from]
  }
  return from
}

/**
 * Merges the sorted runs of `from` that end at `mid` and at `hi` into `to`, from where `at` says (see sortById): true
 * once they are merged; false, with `at` updated, once SORT_SLICE characters were compared since the last tick. Ties
 * take the left run: the earlier index, as the runs hold indexes in order.
 */
function merge(
  text: string,
  entries: Int32Array,
  from: Int32Array,
  to: Int32Array,
  mid: number,
  hi: number,
  at: Int32Array,
): boolean {
  let [i, j, k, work] = at as unknown as [number, number, number, number]
  while (i < mid && j < hi) {
    if (work >= SORT_SLICE) {
      at.set([i, j, k, work])
      return false
    }
    const a = from[i] as number
    const b = from[j] as number
    const aStart = idStart(entries, a)
    const bStart = idStart(entries, b)
    const aEnd = entries[3 * a] as number
    const bEnd = entries[3 * b] as number
    work += Math.min(aEnd - aStart, bEnd - bStart) + 1
    if (compareRange(text, aStart, aEnd, bStart, bEnd) <= 0) {
      to[k++] = a
      i++
    } else {
      to[k++] = b
      j++
    }
  }
  to.set(from.subarray(i, mid), k)
  to.set(from.subarray(j, hi), k + mid - i)
  at[3] = work
  return true
}

/**
 * Collects the relationships of a rels part in document order (see Rels). A Relationship without a Type or a Target
 * is left out; a missing Id reads as ''. A followed target longer than MAX_PART_NAME_CHARS (see pastBound) is kept as
 * its stand-in (see standIn).
 */
export class RelsReader implements XmlHandler {
  readonly #text = new StringJoiner()
  /** See Rels: three numbers per relationship. */
  readonly #entries = new Int32List()

  start(name: XmlName, attrs: XmlAttrs): void {
    if (name.ns !== NS.pr || name.local !== 'Relationship') return
    const type = attrs.get('Type')
    const target = attrs.get('Target')
    if (type === undefined || target === undefined) return
    const code = attrs.get('TargetMode') === 'External' ? 0 : (CODES.get(relKind(type)) ?? 0)
    const text = this.#text
    text.append(attrs.get('Id') ?? '')
    this.#entries.push(text.length)
    if (code !== 0) text.append(pastBound(target) ? standIn(target) : target)
    this.#entries.push(text.length)
    this.#entries.push(code)
  }

  end(): void {}

  text(): void {}

  /**
   * The relationships read, whose internal targets resolve against the part name `sourcePart`; `parts` tells whether
   * the archive has an entry of a name (see Rels.targetAt, PartLookup). Sorting them by Id awaits `tick` now and then (sortById).
   */
  async rels(sourcePart: string, parts: PartLookup, tick: () => Promise<void>): Promise<Rels> {
    const text = this.#text.take()
    const entries = this.#entries.toArray()
    return new Rels(text, entries, sourcePart, parts, await sortById(text, entries, tick))
  }
}
