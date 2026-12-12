import { DocError } from '../../api/errors'
import type { Limits, Source } from '../../api/types'
import { ByteBudget } from '../../core/budget'
import type { Ctx } from '../../core/context'
import { readRelsOrSkip, readSecondary } from '../../core/part-policy'
import { createProbe, type ResultBuilder } from '../../core/result'
import type { FormatReader } from '../../core/run'
import type { OpcPackage } from '../../opc/package'
import { partKey, relsPartFor } from '../../opc/part-name'
import { Rels } from '../../opc/rels'
import { NS } from '../../xml/namespaces'
import { parseXml, unexpectedRoot, type XmlAttrs, type XmlHandler, type XmlName } from '../../xml/parse'
import { clip } from '../../xml/tokenizer'
import type { ZipEntry } from '../../zip/archive'
import { inflateEntry } from '../../zip/inflate'
import { type FooterSink, type HiddenScope, readNotes, readSlide, type SlideCtx, type SlideState } from './slide'

/**
 * Reads a presentation (spec §8.2): the slides in `p:sldIdLst` order, each numbered by its 1-based position in that
 * list. The presentation part `mainPart` and its rels part are the main part: when either cannot be read (the rels
 * part is missing while slides are listed, say), or the presentation's root element is not `p:presentation`, the
 * document is CORRUPT. A slide that cannot be read, or whose root element is not `p:sld`, is skipped with
 * PART_SKIPPED (spec §5.3).
 *
 * A `p:sldId` is followed only through an internal relationship of kind `slide`; any other is skipped with a
 * PART_SKIPPED warning on the presentation's rels part. A slide part referenced again is not read again (spec §9).
 * Either way the slide keeps its number. Only the references that act are held (see readSlideRefs), so a long list
 * that leads nowhere holds no more than a short one (spec §5.2).
 *
 * Each slide's notes (include.notes) come right after its blocks, even when the slide part was skipped, and share
 * its path (see readSlideNotes). A slide whose blocks or notes add a block is a unit (`stats.slides`). The footers
 * (include.headersFooters) of the slides that are not excluded, those of hidden shapes only with include.hidden, come
 * after the last slide (see Footers). Every footer of hidden content is seen for the hidden counts all the same: its
 * hidden slide or outermost hidden shape counts when no visible footer has its text (spec §8.6). The footers of a
 * slide that cannot be read are dropped with its content.
 */
export const readPptx: FormatReader = async (pkg, mainPart, out) => {
  const relsPart = relsPartFor(mainPart)
  const refs = await readSlideRefs(pkg, mainPart, relsPart)
  const { opts, scheduler, limits } = pkg.ctx
  const { include } = opts
  const seen = new Set<string>()
  const probed = new Set<string>()
  const footers = new Footers(limits, include.hidden)
  for (const ref of refs) {
    if (out.stopped) break
    // A reference that leads nowhere, or to a part read already, reads no part, so nothing else would yield or check
    // the signal (a long list was checked as it was parsed).
    await scheduler.tick()
    const part = ref.part
    if (part === undefined) {
      out.skipPart(relsPart, ref.reason)
      continue
    }
    const key = partKey(part)
    if (seen.has(key)) continue
    seen.add(key)

    const ctx: SlideCtx = { slide: ref.slide, include, seen, probed }
    const m = out.mark()
    const state: SlideState = { hidden: false, title: undefined, footers, probeFound: false }
    const ok = await readSecondary(out, part, () => readSlide(pkg, part, ctx, out, state))
    if (!ok) {
      // Rolled-back content gives no path and no footer.
      state.title = undefined
      footers.drop()
    }
    const excluded = state.hidden && !include.hidden
    // An excluded slide whose own probe found text is counted already: its notes cannot change that.
    const notesFound =
      include.notes && !(excluded && state.probeFound) && (await readSlideNotes(pkg, part, ctx, state.hidden, out))
    let counted = false
    if (excluded) {
      // An excluded hidden slide was read into probes: it adds nothing and is counted when it would add text.
      counted = state.probeFound || notesFound
    } else {
      out.setPathSince(m, state.title === undefined ? [] : [state.title])
      if (out.hasBlocksSince(m)) {
        out.countUnit()
        counted = state.hidden
      }
    }
    if (counted) out.countHidden('slides')
    footers.endSlide(ctx.slide, state.hidden, counted, out)
  }
  footers.output(out)
}

/**
 * Reads the notes of the slide `slidePart` (spec §8.2): the notes slide of its first internal relationship of kind
 * `notesSlide`, looked up in the slide's rels part (readRelsOrSkip: a rels part that cannot be read is PART_SKIPPED
 * and the slide has no notes). A notes slide read before (`ctx.seen`) is not read again; one that cannot be read is
 * PART_SKIPPED. Nothing is read once the output has stopped. The notes of a `hidden` slide that is not included
 * (ctx.include.hidden) are read into a probe, which does not claim the notes slide: a later slide that shares it
 * still reads it. A notes slide is probed once (`ctx.probed`): a later probe of it finds no text. Resolves to whether
 * the probe found text (always false when the slide is not excluded).
 */
async function readSlideNotes(
  pkg: OpcPackage,
  slidePart: string,
  ctx: SlideCtx,
  hidden: boolean,
  out: ResultBuilder,
): Promise<boolean> {
  if (out.stopped) return false
  const rel = (await readRelsOrSkip(pkg, out, slidePart)).first('notesSlide')
  if (rel === undefined) return false
  const part = rel.target
  const key = partKey(part)
  if (ctx.seen.has(key)) return false
  const excluded = hidden && !ctx.include.hidden
  // Only a read into the output claims the part (spec §9: processed once); a probe adds nothing, so it only keeps
  // later probes from reading the part again (and the slide counts of spec §8.6 from depending on include.hidden).
  if (excluded) {
    if (ctx.probed.has(key)) return false
    ctx.probed.add(key)
  } else ctx.seen.add(key)
  const probe = excluded ? createProbe() : undefined
  await readSecondary(out, part, () => readNotes(pkg, part, ctx, hidden, probe ?? out))
  return probe?.found === true
}

/**
 * A hidden container that footers were seen in (spec §8.6), counted once: a hidden slide ('slides'), or the outermost
 * hidden shape or group of a visible slide ('shapes').
 */
interface FooterOwner {
  readonly kind: 'slides' | 'shapes'
  /** Whether it is counted: for these footers, or for the other text it holds. */
  counted: boolean
}

/**
 * The deck's footers (spec §8.2): each distinct normalized footer text once, in the order first seen, with the slide
 * it was first seen on, output as `paragraph` blocks after the last slide.
 *
 * They are held until then, so what is held is bounded by the output limits (spec §5.2, §9): once the texts held
 * could not all be output (more than maxBlocks of them, or longer than maxOutputChars joined with '\n\n'), the text
 * that crossed the limit is the last one kept. Its add is sure to stop the output (or fail it in error mode) if the
 * output gets that far, so the result is the same as with every text kept.
 *
 * The footers of hidden content are counted the same way whatever include.hidden is (spec §8.6): the owner of one (see
 * FooterOwner) counts once the last slide is read, unless a visible footer has its text, for then include.hidden adds
 * nothing. What that holds is bounded alike: the visible texts up to the output limits (past them the output is cut,
 * so the counts are incomplete anyway), and the owners waiting for the end up to maxBlocks entries and maxOutputChars
 * characters; past that an owner counts at once, even if a visible footer has its text later.
 *
 * A slide's footers are seen as it is read (FooterSink) but take effect once it is read (endSlide), when whether its
 * owners are counted is known, or not at all when it cannot be read (drop). Until then the slide holds what they would
 * add to the above, bounded the same way with what is held already, so that a slide holds no more than the deck could:
 * an owner whose footer would not fit among those waiting counts at once.
 */
class Footers implements FooterSink {
  readonly #limits: Limits
  /** include.hidden: the footers of hidden shapes are output too. */
  readonly #include: boolean
  /** Footer text → the source of its block. */
  readonly #first = new Map<string, Source>()
  /** The length of the texts held joined with '\n\n'. */
  #chars = 0
  /** Whether the texts held already cross an output limit. */
  #full = false
  /** The footer texts of visible content, and their length. */
  readonly #visible = new Set<string>()
  #visibleChars = 0
  /** Each footer text of hidden content that no visible footer has had yet, with its owners not counted yet. */
  readonly #pending = new Map<string, FooterOwner[]>()
  /** The texts and owners in #pending, and the length of its texts. */
  #pendingEntries = 0
  #pendingChars = 0
  /** The slide being read. */
  #slide = slideFooters()

  constructor(limits: Limits, include: boolean) {
    this.#limits = limits
    this.#include = include
  }

  /** Sees `text` (normalized, not empty), a footer of the slide being read in hidden `scope`, if any (FooterSink). */
  see(text: string, scope: HiddenScope | undefined, hiddenSlide: boolean): void {
    const s = this.#slide
    const { maxBlocks, maxOutputChars } = this.#limits
    // To output: on a slide that is not excluded, those of hidden shapes only with include.hidden (see #add).
    if (this.#include || (scope === undefined && !hiddenSlide)) {
      if (!this.#full && !s.full && !this.#first.has(text) && !s.first.has(text)) {
        s.first.add(text)
        const size = this.#first.size + s.first.size
        s.chars += (size > 1 ? 2 : 0) + text.length
        s.full = size > maxBlocks || this.#chars + s.chars > maxOutputChars
      }
    }
    // Its owner: the slide when it is hidden, else its outermost hidden shape; none for visible content.
    const owner = hiddenSlide ? s.owner : scope
    if (owner !== s.last) {
      // The hidden shape before has ended. Counted for its text, it waits for nothing: what it added to `pending`
      // last of all is taken back.
      if (s.last?.text) {
        for (const text of s.added) {
          const owners = s.pending.get(text) as HiddenScope[]
          owners.pop()
          s.entries--
          if (owners.length > 0) continue
          s.pending.delete(text)
          // The text's own entry, unless it is the deck's.
          if (this.#waiting(text)) continue
          s.entries--
          s.pendingChars -= text.length
        }
      }
      s.last = owner
      s.added = []
    }
    if (owner === undefined) {
      // Visible: no owner waits for this text any longer, in the deck or on this slide.
      const owners = s.pending.get(text)
      const before = this.#waiting(text) ? this.#pending.get(text) : undefined
      if (owners !== undefined || before !== undefined) {
        s.pending.delete(text)
        if (before !== undefined) s.taken.add(text)
        s.entries -= 1 + (owners?.length ?? 0) + (before?.length ?? 0)
        s.pendingChars -= text.length
      }
      if (this.#visible.has(text) || s.visible.has(text)) return
      if (this.#visible.size + s.visible.size > maxBlocks) return
      if (this.#visibleChars + s.visibleChars > maxOutputChars) return
      s.visible.add(text)
      s.visibleChars += text.length
      return
    }
    // A shape counted for its text, or an owner counted at once, needs nothing more; nor does a text shown visible.
    if (owner.text || s.atOnce.has(owner) || this.#visible.has(text) || s.visible.has(text)) return
    const owners = s.pending.get(text)
    const waits = owners !== undefined || this.#waiting(text)
    const entries = s.entries + (waits ? 1 : 2)
    const chars = s.pendingChars + (waits ? 0 : text.length)
    if (this.#pendingEntries + entries > maxBlocks || this.#pendingChars + chars > maxOutputChars) {
      // Counted at once (see endSlide), it waits for nothing: it takes up no room.
      s.atOnce.add(owner)
      return
    }
    if (owners === undefined) s.pending.set(text, [owner])
    else owners.push(owner)
    s.added.push(text)
    s.entries = entries
    s.pendingChars = chars
  }

  /** Whether owners in the deck wait for `text`, unless a visible footer of the slide being read took it back. */
  #waiting(text: string): boolean {
    return this.#pending.has(text) && !this.#slide.taken.has(text)
  }

  /** The slide being read cannot be read: its footers are dropped. */
  drop(): void {
    this.#slide = slideFooters()
  }

  /**
   * The slide `slide` is read, `hidden` or not, and `counted` (for a hidden one) or not: its footers take effect (see
   * the class). Its hidden shapes are counted when they produced text, their SmartArt frames' included.
   */
  endSlide(slide: number, hidden: boolean, counted: boolean, out: ResultBuilder): void {
    const s = this.#slide
    this.#slide = slideFooters()
    for (const text of s.taken) {
      this.#pendingEntries -= 1 + (this.#pending.get(text) as FooterOwner[]).length
      this.#pendingChars -= text.length
      this.#pending.delete(text)
    }
    for (const text of s.visible) {
      this.#visible.add(text)
      this.#visibleChars += text.length
    }
    const owners = new Map<HiddenScope, FooterOwner>()
    const ownerOf = (scope: HiddenScope): FooterOwner => {
      let owner = owners.get(scope)
      if (owner === undefined) {
        owner = scope === s.owner ? { kind: 'slides', counted } : { kind: 'shapes', counted: scope.text }
        owners.set(scope, owner)
      }
      return owner
    }
    for (const [text, scopes] of s.pending) {
      // Each entry moves to the deck's as it is read, so that the slide's copy and the deck's are not both held; a new
      // text's owners start as an array of one (one built by push or filter has room for 17).
      s.pending.delete(text)
      let waiting = this.#pending.get(text)
      for (const scope of scopes) {
        const owner = ownerOf(scope)
        if (owner.counted) continue
        if (waiting === undefined) {
          waiting = [owner]
          this.#pending.set(text, waiting)
          this.#pendingEntries++
          this.#pendingChars += text.length
        } else waiting.push(owner)
        this.#pendingEntries++
      }
    }
    for (const scope of s.atOnce) count(ownerOf(scope), out)
    for (const text of s.first) {
      // Released as it is read, as above.
      s.first.delete(text)
      this.#add(text, slide, hidden)
    }
  }

  /** Adds `text` seen on slide `slide`, unless it was seen before or the list is full. */
  #add(text: string, slide: number, hidden: boolean): void {
    if (this.#full || this.#first.has(text)) return
    this.#chars += (this.#first.size > 0 ? 2 : 0) + text.length
    this.#first.set(text, { format: 'pptx', slide, hidden, part: 'footer' })
    this.#full = this.#first.size > this.#limits.maxBlocks || this.#chars > this.#limits.maxOutputChars
  }

  /**
   * Counts the owners of the footers of hidden content that no visible footer has (see the class), then adds the
   * footers to `out` in order, until it stops. Once the output has stopped before them, neither is done: no footer
   * would be output.
   */
  output(out: ResultBuilder): void {
    if (out.stopped) return
    for (const owners of this.#pending.values()) for (const owner of owners) count(owner, out)
    for (const [text, source] of this.#first) {
      if (out.add({ kind: 'paragraph', text, path: [], source }) === 'stopped') return
    }
  }
}

/** What the footers of the slide being read add to those of the deck (see Footers). */
interface SlideFooters {
  /** The owner of the footers of a hidden slide, which no shape is. */
  readonly owner: HiddenScope
  /** The texts to output that the deck does not have, in order; and their length joined, from the deck's. */
  readonly first: Set<string>
  chars: number
  full: boolean
  /** The visible texts the deck does not have, and their length. */
  readonly visible: Set<string>
  visibleChars: number
  /** The texts waiting in the deck that a visible footer takes back. */
  readonly taken: Set<string>
  /** The owners waiting for each text, as in the deck; then entries and characters added to the deck's (or taken). */
  readonly pending: Map<string, HiddenScope[]>
  entries: number
  pendingChars: number
  /** The owners to count at once. */
  readonly atOnce: Set<HiddenScope>
  /** The owner of the footer seen last, and the texts it added to `pending`, in order. */
  last: HiddenScope | undefined
  added: string[]
}

function slideFooters(): SlideFooters {
  return {
    owner: { depth: -1, text: false },
    first: new Set(),
    chars: 0,
    full: false,
    visible: new Set(),
    visibleChars: 0,
    taken: new Set(),
    pending: new Map(),
    entries: 0,
    pendingChars: 0,
    atOnce: new Set(),
    last: undefined,
    added: [],
  }
}

/** Counts `owner` once. */
function count(owner: FooterOwner, out: ResultBuilder): void {
  if (owner.counted) return
  owner.counted = true
  out.countHidden(owner.kind)
}

/** A `p:sldId` the slide loop acts on (see SlideList). */
interface SlideRef {
  /** Its 1-based position in `p:sldIdLst`, every `p:sldId` counted: the slide's number. */
  readonly slide: number
  /** The slide part it names; undefined when it leads nowhere. */
  readonly part: string | undefined
  /** Why it leads nowhere, for its PART_SKIPPED warning; '' when it names a part. */
  readonly reason: string
}

/** The most `r:id`s of `p:sldId`s, and the most characters of them in all, held as the presentation is parsed. */
const MAX_HELD_IDS = 1024
const MAX_HELD_CHARS = 65_536

/**
 * The `p:sldId`s of the presentation part `mainPart` that the slide loop acts on, in order (see SlideList). A root
 * element other than `p:presentation` is CORRUPT; so is a list of one `p:sldId` or more when the presentation has no
 * rels part `relsPart` (spec §5.3: no slide could be found).
 *
 * The presentation's relationships are read once the part is parsed, and only when an `r:id` is not empty (else no id
 * is looked up in them), so that a byte limit (spec §5.2) or a broken part fails in reading order: the presentation,
 * then its relationships. Until then the ids are held, but only while they are few and short (MAX_HELD_IDS,
 * MAX_HELD_CHARS), as in any real deck; past that none is held, and the part is parsed again once the relationships
 * are known (reparse), each id resolved as it is read. Either way what is held is bounded by the presentation's slide
 * relationships, not by the length of the list.
 */
async function readSlideRefs(pkg: OpcPackage, mainPart: string, relsPart: string): Promise<Iterable<SlideRef>> {
  const ids = new SlideIds()
  const spent = pkg.ctx.bytes.totalBytes
  await pkg.parse(mainPart, new SlideIdReader(mainPart, ids))
  if (ids.count > 0 && !pkg.has(relsPart))
    throw new DocError('CORRUPT', 'The presentation has no relationships part', { part: relsPart })
  const list = new SlideList(ids.named ? await pkg.rels(mainPart) : Rels.EMPTY)
  if (ids.held !== undefined) for (const id of ids.held) list.add(id)
  else await reparse(pkg, mainPart, new SlideIdReader(mainPart, list), spent)
  return list.refs()
}

/**
 * Parses `part` of `pkg` again with `handler`, as OpcPackage.parse does: the signal is checked as usual, but the
 * bytes are charged to a budget of their own that starts where the extraction's stood before the part was first parsed
 * (`spent`). The byte limits (spec §5.2) thus count the part once, and see it again as they first did: the same bytes
 * cannot cross them, and an `inflateRaw` option is called with the same arguments.
 */
async function reparse(pkg: OpcPackage, part: string, handler: XmlHandler, spent: number): Promise<void> {
  const entry = pkg.zip.get(part) as ZipEntry
  const ctx: Ctx = { ...pkg.ctx, bytes: new ByteBudget(pkg.ctx.limits, spent) }
  await parseXml(inflateEntry(pkg.zip, entry, ctx), handler, ctx, entry.name)
}

/** Where a SlideIdReader puts the `r:id` of each `p:sldId`, in order ('' when it has none). */
interface SlideIdSink {
  add(id: string): void
}

/**
 * The `r:id`s of a first parse of the presentation (see readSlideRefs): how many, whether one is not empty, and the
 * ids themselves (`held`) until there are more than MAX_HELD_IDS of them or MAX_HELD_CHARS characters, then none.
 */
class SlideIds implements SlideIdSink {
  count = 0
  named = false
  held: string[] | undefined = []
  #chars = 0

  add(id: string): void {
    this.count++
    if (id !== '') this.named = true
    if (this.held === undefined) return
    this.#chars += id.length
    if (this.held.length === MAX_HELD_IDS || this.#chars > MAX_HELD_CHARS) this.held = undefined
    else this.held.push(id)
  }
}

/**
 * The `p:sldId`s the slide loop acts on (`refs`), in order, each with its position in the list, given `rels` (the
 * presentation's relationships): each one whose `r:id` names a slide relationship (an internal one of kind `slide`;
 * of an Id written twice the first counts, as Rels.indexOf finds it, and the Id '' names none) that no earlier one
 * names, and the first one that leads nowhere (no `r:id`, or one that names no slide relationship). The others would
 * do nothing: a later reference through a relationship named before finds its part read (`seen`) by then, and a later
 * one that leads nowhere warns nothing, as ResultBuilder.skipPart names the presentation's rels part once. Two slide
 * relationships to one part both act: the loop finds the part read at the second (`seen`). So what is held is two
 * numbers per slide relationship of the presentation, however long the list is; a slide's part is resolved (see
 * Rels.targetAt) as the loop reaches it.
 */
class SlideList implements SlideIdSink {
  readonly #rels: Rels
  /** 1 at the index of each relationship acted on. */
  readonly #named: Uint8Array
  /** Two numbers per p:sldId acted on, in order: its position, and its relationship's index (-1: it leads nowhere). */
  #acts = new Int32Array(16)
  #length = 0
  #position = 0
  /** Why the p:sldId that leads nowhere does; '' until there is one. */
  #reason = ''

  constructor(rels: Rels) {
    this.#rels = rels
    this.#named = new Uint8Array(rels.length)
  }

  add(id: string): void {
    const slide = ++this.#position
    const index = id === '' ? -1 : this.#rels.indexOf(id)
    if (this.#rels.kindAt(index) !== 'slide') {
      if (this.#reason !== '') return
      this.#reason =
        id === '' ? 'A slide id has no relationship id' : `Relationship ${clip(id)} not found or not a slide`
      this.#push(slide, -1)
      return
    }
    if (this.#named[index] === 1) return
    this.#named[index] = 1
    this.#push(slide, index)
  }

  /** The p:sldIds acted on, in order. */
  *refs(): Generator<SlideRef> {
    for (let k = 0; k < this.#length; k += 2) {
      const slide = this.#acts[k] as number
      const index = this.#acts[k + 1] as number
      yield index === -1
        ? { slide, part: undefined, reason: this.#reason }
        : { slide, part: this.#rels.targetAt(index), reason: '' }
    }
  }

  #push(slide: number, index: number): void {
    if (this.#length === this.#acts.length) {
      const grown = new Int32Array(2 * this.#length)
      grown.set(this.#acts)
      this.#acts = grown
    }
    this.#acts[this.#length++] = slide
    this.#acts[this.#length++] = index
  }
}

/**
 * Gives `sink` the `r:id` of each `p:presentation/p:sldIdLst/p:sldId` of the presentation part, in order. A root
 * element other than `p:presentation` is CORRUPT.
 */
class SlideIdReader implements XmlHandler {
  readonly #part: string
  readonly #sink: SlideIdSink
  #depth = 0
  #inList = false

  constructor(part: string, sink: SlideIdSink) {
    this.#part = part
    this.#sink = sink
  }

  start(name: XmlName, attrs: XmlAttrs): void {
    const depth = ++this.#depth
    const p = name.ns === NS.p
    if (depth === 1) {
      if (!p || name.local !== 'presentation') throw unexpectedRoot(name, this.#part)
    } else if (depth === 2) this.#inList = p && name.local === 'sldIdLst'
    else if (depth === 3 && this.#inList && p && name.local === 'sldId') this.#sink.add(attrs.get('id', NS.r) ?? '')
  }

  end(): void {
    if (this.#depth-- === 2) this.#inList = false
  }

  text(): void {}
}
