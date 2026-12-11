import { DocError } from '../../api/errors'
import type { Limits, Source } from '../../api/types'
import { readRelsOrSkip, readSecondary, shownPart } from '../../core/part-policy'
import { createProbe, type ResultBuilder } from '../../core/result'
import type { FormatReader } from '../../core/run'
import type { OpcPackage } from '../../opc/package'
import { partKey, relsPartFor } from '../../opc/part-name'
import { NS } from '../../xml/namespaces'
import { unexpectedRoot, type XmlAttrs, type XmlHandler, type XmlName } from '../../xml/parse'
import { clip } from '../../xml/tokenizer'
import { type HiddenScope, readNotes, readSlide, type SlideCtx, type SlideState } from './slide'

/**
 * Reads a presentation (spec §8.2): the slides in `p:sldIdLst` order, each numbered by its 1-based position in that
 * list. The presentation part `mainPart` and its rels part are the main part: when either cannot be read (the rels
 * part is missing while slides are listed, say), or the presentation's root element is not `p:presentation`, the
 * document is CORRUPT. A slide that cannot be read, or whose root element is not `p:sld`, is skipped with
 * PART_SKIPPED (spec §5.3).
 *
 * A `p:sldId` is followed only through an internal relationship of kind `slide`; any other is skipped with a
 * PART_SKIPPED warning on the presentation's rels part. A slide part referenced again is not read again (spec §9).
 * Either way the slide keeps its number.
 *
 * Each slide's notes (include.notes) come right after its blocks, even when the slide part was skipped, and share
 * its path (see readSlideNotes). A slide whose blocks or notes add a block is a unit (`stats.slides`). The footers
 * (include.headersFooters) of the slides that are not excluded, those of hidden shapes only with include.hidden, come
 * after the last slide (see Footers). Every footer of hidden content is seen for the hidden counts all the same: its
 * hidden slide or outermost hidden shape counts when no visible footer has its text (spec §8.6).
 */
export const readPptx: FormatReader = async (pkg, mainPart, out) => {
  const ids = await readSlideIds(pkg, mainPart)
  const relsPart = relsPartFor(mainPart)
  // Without it no slide can be found: nothing of the deck can be read (spec §5.3).
  if (ids.length > 0 && !pkg.has(relsPart))
    throw new DocError('CORRUPT', 'The presentation has no relationships part', { part: relsPart })
  const { opts, scheduler, limits } = pkg.ctx
  const { include } = opts
  const seen = new Set<string>()
  const probed = new Set<string>()
  const footers = new Footers(limits)
  for (let i = 0; i < ids.length; i++) {
    if (out.stopped) break
    // A long list of ids that lead nowhere reads no part, so nothing else would yield or check the signal.
    await scheduler.tick()
    const id = ids[i] as string
    const rel = id === '' ? undefined : await pkg.rel(mainPart, id)
    if (rel === undefined || rel.external || rel.kind !== 'slide') {
      const reason =
        id === '' ? 'A slide id has no relationship id' : `Relationship ${clip(id)} not found or not a slide`
      out.skipPart(relsPart, reason)
      continue
    }
    const part = rel.target
    const key = partKey(part)
    if (seen.has(key)) continue
    seen.add(key)

    const ctx: SlideCtx = { slide: i + 1, include, seen, probed }
    const m = out.mark()
    const state: SlideState = { hidden: false, title: undefined, footers: [], probeFound: false }
    const ok = await readSecondary(out, shownPart(pkg, part), () => readSlide(pkg, part, ctx, out, state))
    if (!ok) {
      // Rolled-back content gives no path and no footer.
      state.title = undefined
      state.footers = []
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
    if (include.headersFooters)
      seeFooters(footers, state, ctx.slide, { excluded, counted, include: include.hidden }, out)
  }
  footers.output(out)
}

/**
 * Gives `footers` the footers of slide `slide` (see readPptx): to output, unless the slide is `excluded`, those of
 * hidden shapes only when hidden content is `include`d; and every one to see for the hidden counts, with its owner (the
 * slide when it is hidden, `counted` when it is counted already; else its outermost hidden shape, if any).
 */
function seeFooters(
  footers: Footers,
  state: SlideState,
  slide: number,
  how: { excluded: boolean; counted: boolean; include: boolean },
  out: ResultBuilder,
): void {
  const slideOwner: FooterOwner | undefined = state.hidden ? { kind: 'slides', counted: how.counted } : undefined
  const shapeOwners = new Map<HiddenScope, FooterOwner>()
  for (const { text, scope } of state.footers) {
    if (!how.excluded && (scope === undefined || how.include)) footers.add(text, slide, state.hidden)
    let owner = slideOwner
    if (owner === undefined && scope !== undefined) {
      owner = shapeOwners.get(scope)
      if (owner === undefined) {
        // A hidden shape that produced text was counted when it ended (see SlideReader).
        owner = { kind: 'shapes', counted: scope.text }
        shapeOwners.set(scope, owner)
      }
    }
    footers.see(text, owner, out)
  }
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
  const rels = await readRelsOrSkip(pkg, out, slidePart)
  const rel = rels.find((r) => !r.external && r.kind === 'notesSlide')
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
  await readSecondary(out, shownPart(pkg, part), () => readNotes(pkg, part, ctx, hidden, probe ?? out))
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
 */
class Footers {
  readonly #limits: Limits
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

  constructor(limits: Limits) {
    this.#limits = limits
  }

  /** Adds `text` (normalized, not empty) seen on slide `slide`, unless it was seen before or the list is full. */
  add(text: string, slide: number, hidden: boolean): void {
    if (this.#full || this.#first.has(text)) return
    this.#chars += (this.#first.size > 0 ? 2 : 0) + text.length
    this.#first.set(text, { format: 'pptx', slide, hidden, part: 'footer' })
    this.#full = this.#first.size > this.#limits.maxBlocks || this.#chars > this.#limits.maxOutputChars
  }

  /** Sees `text` (normalized, not empty), a footer of `owner`, or of visible content when undefined (see the class). */
  see(text: string, owner: FooterOwner | undefined, out: ResultBuilder): void {
    const { maxBlocks, maxOutputChars } = this.#limits
    if (owner === undefined) {
      const owners = this.#pending.get(text)
      if (owners !== undefined) {
        this.#pending.delete(text)
        this.#pendingEntries -= 1 + owners.length
        this.#pendingChars -= text.length
      }
      if (this.#visible.has(text) || this.#visible.size > maxBlocks || this.#visibleChars > maxOutputChars) return
      this.#visible.add(text)
      this.#visibleChars += text.length
      return
    }
    if (owner.counted || this.#visible.has(text)) return
    const owners = this.#pending.get(text)
    const entries = this.#pendingEntries + (owners === undefined ? 2 : 1)
    const chars = this.#pendingChars + (owners === undefined ? text.length : 0)
    if (entries > maxBlocks || chars > maxOutputChars) {
      // Counted now, it waits for nothing: it takes up no room.
      count(owner, out)
      return
    }
    if (owners === undefined) this.#pending.set(text, [owner])
    else owners.push(owner)
    this.#pendingEntries = entries
    this.#pendingChars = chars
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

/** Counts `owner` once. */
function count(owner: FooterOwner, out: ResultBuilder): void {
  if (owner.counted) return
  owner.counted = true
  out.countHidden(owner.kind)
}

/**
 * The `r:id` of each `p:presentation/p:sldIdLst/p:sldId` of the presentation part, in order ('' when absent). A root
 * element other than `p:presentation` is CORRUPT.
 */
async function readSlideIds(pkg: OpcPackage, mainPart: string): Promise<string[]> {
  const reader = new SlideIdReader(mainPart)
  await pkg.parse(mainPart, reader)
  return reader.ids
}

class SlideIdReader implements XmlHandler {
  readonly ids: string[] = []
  readonly #part: string
  #depth = 0
  #inList = false

  constructor(part: string) {
    this.#part = part
  }

  start(name: XmlName, attrs: XmlAttrs): void {
    const depth = ++this.#depth
    const p = name.ns === NS.p
    if (depth === 1) {
      if (!p || name.local !== 'presentation') throw unexpectedRoot(name, this.#part)
    } else if (depth === 2) this.#inList = p && name.local === 'sldIdLst'
    else if (depth === 3 && this.#inList && p && name.local === 'sldId') this.ids.push(attrs.get('id', NS.r) ?? '')
  }

  end(): void {
    if (this.#depth-- === 2) this.#inList = false
  }

  text(): void {}
}
