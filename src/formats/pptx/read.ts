import { readSecondary } from '../../core/part-policy'
import type { FormatReader } from '../../core/run'
import type { OpcPackage } from '../../opc/package'
import { partKey, relsPartFor } from '../../opc/part-name'
import { NS } from '../../xml/namespaces'
import { unexpectedRoot, type XmlAttrs, type XmlHandler, type XmlName } from '../../xml/parse'
import { readSlide, type SlideCtx, type SlideState } from './slide'

/**
 * Reads a presentation (spec §8.2): the slides in `p:sldIdLst` order, each numbered by its 1-based position in that
 * list. The presentation part `mainPart` and its rels part are the main part: when either cannot be read, or the
 * presentation's root element is not `p:presentation`, the document is CORRUPT. A slide that cannot be read, or whose
 * root element is not `p:sld`, is skipped with PART_SKIPPED (spec §5.3).
 *
 * A `p:sldId` is followed only through an internal relationship of kind `slide`; any other is skipped with a
 * PART_SKIPPED warning on the presentation's rels part. A slide part referenced again is not read again (spec §9).
 * Either way the slide keeps its number.
 */
export const readPptx: FormatReader = async (pkg, mainPart, out) => {
  const ids = await readSlideIds(pkg, mainPart)
  const { opts, scheduler } = pkg.ctx
  const { include } = opts
  const seen = new Set<string>()
  for (let i = 0; i < ids.length; i++) {
    if (out.stopped) break
    // A long list of ids that lead nowhere reads no part, so nothing else would yield or check the signal.
    await scheduler.tick()
    const id = ids[i] as string
    const rel = id === '' ? undefined : await pkg.rel(mainPart, id)
    if (rel === undefined || rel.external || rel.kind !== 'slide') {
      const reason = id === '' ? 'A slide id has no relationship id' : `Relationship ${id} not found or not a slide`
      out.skipPart(relsPartFor(mainPart), reason)
      continue
    }
    const part = rel.target
    const key = partKey(part)
    if (seen.has(key)) continue
    seen.add(key)

    const ctx: SlideCtx = { slide: i + 1, include, seen }
    const m = out.mark()
    const state: SlideState = { hidden: false, title: undefined, footers: [], probeFound: false }
    const ok = await readSecondary(out, part, () => readSlide(pkg, part, ctx, out, state))
    if (!ok) {
      // Rolled-back content gives no path and no footer.
      state.title = undefined
      state.footers = []
    }
    if (state.hidden && !include.hidden) {
      // An excluded hidden slide was read into a probe: it adds nothing and is counted when it would add text.
      if (state.probeFound) out.countHidden('slides')
    } else {
      out.setPathSince(m, state.title === undefined ? [] : [state.title])
      if (out.hasBlocksSince(m)) {
        out.countUnit()
        if (state.hidden) out.countHidden('slides')
      }
    }
  }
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
