import fc from 'fast-check'
import { DEFAULT_LIMITS } from '../../src/api/limits.ts'
import type { Block, ExtractOptions, Limits } from '../../src/index.ts'
import { extract } from '../../src/index.ts'
import { asSuccess } from '../helpers/common.ts'
import {
  buildPptx,
  type CellSpec,
  type Para,
  type PptxSpec,
  type SlideSpec,
  shape,
  slideXml,
  smartArtDeck,
} from '../helpers/pptx.ts'
import { check, FUZZ } from './_check.ts'

// Each property also calls detectFormat (see check): it must never fail either.

/**
 * Where the ZIP structure of `zip` lies (an archive of the zip helper: no archive comment, no ZIP64): `fields`, the
 * offsets of the fixed fields of every local file header (PK\x03\x04, 30 bytes), every central directory header
 * (PK\x01\x02, 46 bytes: method, sizes, name, extra and comment lengths, local header offset, …) and of the end of
 * central directory record (PK\x05\x06, 22 bytes); `data`, the compressed data range [start, end) of every entry.
 */
function zipLayout(zip: Uint8Array): { fields: number[]; data: [number, number][] } {
  const at = new DataView(zip.buffer, zip.byteOffset, zip.byteLength)
  const span = (start: number, length: number): number[] => Array.from({ length }, (_, i) => start + i)
  const eocd = zip.length - 22
  expect(at.getUint32(eocd, true)).toBe(0x06054b50)
  const fields = span(eocd, 22)
  const data: [number, number][] = []
  let header = at.getUint32(eocd + 16, true)
  for (let n = at.getUint16(eocd + 10, true); n > 0; n--) {
    const local = at.getUint32(header + 42, true)
    expect([at.getUint32(header, true), at.getUint32(local, true)]).toEqual([0x02014b50, 0x04034b50])
    const start = local + 30 + at.getUint16(local + 26, true) + at.getUint16(local + 28, true)
    fields.push(...span(header, 46), ...span(local, 30))
    data.push([start, start + at.getUint32(header + 20, true)])
    header += 46 + at.getUint16(header + 28, true) + at.getUint16(header + 30, true) + at.getUint16(header + 32, true)
  }
  return { fields, data }
}

// Weighs the intact archive and its structure, like cfb.fuzz.test.ts weighs the CFB header: most runs keep the whole
// file (readZip needs the end of central directory record at its end), and most flips hit a header field or the
// compressed data of an entry, so the runs get past the container into the package, the XML parser and the reader.
it('A4: never throws, hangs or escapes limits on mutated decks', async () => {
  const base = buildPptx({
    slides: [{ shapes: shape.title('T') + shape.body(['a', 'b']) + shape.table([['x', 'y']]) }],
  })
  const { fields, data } = zipLayout(base)
  // An entry first, then a byte of its data: every entry gets the same share, however small its data.
  const inData = fc.constantFrom(...data).chain(([start, end]) => fc.integer({ min: start, max: end - 1 }))
  const offset = fc.oneof(
    { weight: 3, arbitrary: fc.constantFrom(...fields) },
    { weight: 2, arbitrary: inData },
    { weight: 1, arbitrary: fc.nat(base.length - 1) },
  )
  await fc.assert(
    fc.asyncProperty(
      fc.array(fc.tuple(offset, fc.integer({ min: 0, max: 255 })), { minLength: 1, maxLength: 20 }),
      fc.oneof({ weight: 4, arbitrary: fc.constant(base.length) }, { weight: 1, arbitrary: fc.nat(base.length) }),
      async (flips, cut) => {
        const b = base.slice(0, Math.max(cut, 1))
        for (const [i, v] of flips) if (i < b.length) b[i] = v
        await check(b)
      },
    ),
    FUZZ,
  )
})

it('A4: never throws on mutated slide XML', async () => {
  const xml = slideXml(shape.title('T') + shape.body(['a']) + shape.table([['x']]))
  await fc.assert(
    fc.asyncProperty(fc.nat(xml.length), fc.string({ maxLength: 40 }), fc.nat(40), async (at, insert, del) => {
      const broken = xml.slice(0, at) + insert + xml.slice(at + del)
      await check(buildPptx({ slides: [{ shapes: '' }], extra: { 'ppt/slides/slide1.xml': broken } }))
    }),
    FUZZ,
  )
})

// ── Generated decks ──
// A deck is generated as a structure, then rendered to XML with a fresh token per text: 'v<n>' for visible content,
// 'h<n>' for hidden content (on a hidden slide, or in a hidden shape, group or frame), so a block's text tells which
// it is; SmartArt text is 'vS<n>' / 'hS<n>'. Footers are 'vF<k>' / 'hF<k>' with k in 0–1, so that they repeat. Date and slide-number placeholders and the
// text boxes of notes slides say 'dropped': they are never read.

/**
 * A paragraph or cell text: a token, a token and LONG (so that an output limit can fall inside one text), or text that
 * normalizes to nothing.
 */
type Fill = 'word' | 'long' | 'empty' | 'blank'

/** Words that are neither visible nor hidden tokens, joined by every kind of character normalization skips. */
const LONG = ' w\u00adx\u00a0\tyz\n'.repeat(24)

interface ParaGen {
  fill: Fill
  bullet: Para['bullet']
  lvl: number | undefined
}

interface CellGen {
  fill: Fill
  gridSpan: number | undefined
  rowSpan: number | undefined
  hMerge: boolean
  vMerge: boolean
}

type Leaf =
  | { kind: 'title' | 'body' | 'textBox'; hidden: boolean; paras: ParaGen[] }
  | { kind: 'ph'; type: 'subTitle' | 'ftr' | 'dt' | 'sldNum'; hidden: boolean; fill: Fill; variant: number }
  | { kind: 'table'; hidden: boolean; rows: CellGen[][]; gridCols: number | undefined }
  | { kind: 'smartArt'; hidden: boolean }

interface Group {
  kind: 'group'
  hidden: boolean
  items: Item[]
}

type Item = Leaf | Group

interface SlideGen {
  hidden: boolean
  items: Item[]
  /** The diagram of the slide's SmartArt frames: its points and whether a cached drawing is written. */
  smartArt: { points: Fill[]; drawing: boolean }
  notes: Array<{ hidden: boolean; paras: Fill[] }> | undefined
}

const fill = fc.constantFrom<Fill>('word', 'word', 'word', 'long', 'empty', 'blank')
const hidden = fc.constantFrom(false, false, true)
const rare = fc.constantFrom(false, false, false, false, true)

const para: fc.Arbitrary<ParaGen> = fc.record({
  fill,
  bullet: fc.constantFrom<Para['bullet']>(undefined, 'none', 'char', 'autonum'),
  lvl: fc.constantFrom(undefined, 0, 1, 2),
})

const cell: fc.Arbitrary<CellGen> = fc.record({
  fill,
  gridSpan: fc.constantFrom(undefined, undefined, undefined, 2, 3),
  rowSpan: fc.constantFrom(undefined, undefined, undefined, 2, 3),
  hMerge: rare,
  vMerge: rare,
})

const leaf: fc.Arbitrary<Leaf> = fc.oneof(
  {
    weight: 3,
    arbitrary: fc.record({
      kind: fc.constantFrom('title', 'body', 'textBox'),
      hidden,
      paras: fc.array(para, { maxLength: 3 }),
    }),
  },
  {
    weight: 2,
    arbitrary: fc.record({
      kind: fc.constant('ph'),
      type: fc.constantFrom('subTitle', 'ftr', 'dt', 'sldNum'),
      hidden,
      fill,
      variant: fc.nat(1),
    }),
  },
  {
    weight: 2,
    arbitrary: fc.record({
      kind: fc.constant('table'),
      hidden,
      rows: fc.array(fc.array(cell, { minLength: 1, maxLength: 4 }), { minLength: 1, maxLength: 4 }),
      gridCols: fc.constantFrom(undefined, 1, 2, 3, 4),
    }),
  },
  { weight: 1, arbitrary: fc.record({ kind: fc.constant('smartArt'), hidden }) },
)

const group = (items: fc.Arbitrary<Item>): fc.Arbitrary<Group> =>
  fc.record({ kind: fc.constant('group'), hidden, items: fc.array(items, { maxLength: 3 }) })

/** Shapes, tables, SmartArt frames and groups nested up to two deep. */
const item: fc.Arbitrary<Item> = fc.oneof(
  { weight: 4, arbitrary: leaf },
  { weight: 1, arbitrary: group(fc.oneof(leaf, group(leaf))) },
)

const slideGen: fc.Arbitrary<SlideGen> = fc.record({
  hidden,
  items: fc.array(item, { maxLength: 5 }),
  smartArt: fc.record({ points: fc.array(fill, { minLength: 1, maxLength: 3 }), drawing: fc.boolean() }),
  notes: fc.option(fc.array(fc.record({ hidden, paras: fc.array(fill, { maxLength: 2 }) }), { maxLength: 2 }), {
    nil: undefined,
  }),
})

const deckGen: fc.Arbitrary<SlideGen[]> = fc.array(slideGen, { minLength: 1, maxLength: 4 })

const HIDE = { hidden: '1' } as const

/**
 * Renders generated slides to a deck (see above). Each slide that has a SmartArt frame gets its own diagram parts
 * (`ppt/diagrams/data<slide>.xml`, …). Several frames of one slide show that slide's diagram; with `oneFrame`, only the
 * first is written, so a diagram's text is either visible or hidden content.
 */
class Renderer {
  readonly #oneFrame: boolean
  #tokens = 0

  constructor(oneFrame: boolean) {
    this.#oneFrame = oneFrame
  }

  deck(slides: readonly SlideGen[]): PptxSpec {
    const extra: Record<string, string> = {}
    return { slides: slides.map((s, i) => this.#slide(s, i + 1, extra)), extra }
  }

  #text(f: Fill, hide: boolean, infix = ''): string {
    if (f === 'empty') return ''
    if (f === 'blank') return ' \t '
    return `${hide ? 'h' : 'v'}${infix}${this.#tokens++}${f === 'long' ? LONG : ''}`
  }

  #slide(s: SlideGen, n: number, extra: Record<string, string>): SlideSpec {
    const frame: { hidden?: boolean } = {}
    const spec: SlideSpec = { shapes: this.#items(s.items, s.hidden, frame) }
    if (s.hidden) spec.show = '0'
    if (frame.hidden !== undefined) {
      const texts = s.smartArt.points.map((f) => this.#text(f, frame.hidden === true, 'S'))
      const diagram = smartArtDeck({
        data: [{ type: 'doc' }, ...texts.map((text) => ({ text }))],
        cxn: texts.map((_, k) => ({ src: 0, dest: k + 1, srcOrd: k })),
        ...(s.smartArt.drawing ? { drawing: texts } : {}),
        frames: 0,
      })
      const rename = (name: string) => name.replace(/1\.xml$/, `${n}.xml`)
      spec.rels = (diagram.slides[0]?.rels ?? []).map((r) => ({ ...r, target: rename(r.target) }))
      for (const [name, part] of Object.entries(diagram.extra ?? {})) extra[rename(name)] = part as string
    }
    if (s.notes !== undefined)
      spec.notes =
        s.notes
          .map((b) =>
            shape.body(
              b.paras.map((f) => this.#text(f, s.hidden || b.hidden)),
              b.hidden ? HIDE : {},
            ),
          )
          .join('') + shape.textBox(['dropped'])
    return spec
  }

  #items(items: readonly Item[], hide: boolean, frame: { hidden?: boolean }): string {
    return items.map((it) => this.#item(it, hide || it.hidden, frame)).join('')
  }

  #item(it: Item, hide: boolean, frame: { hidden?: boolean }): string {
    const o = it.hidden ? HIDE : {}
    switch (it.kind) {
      case 'group':
        return shape.group(this.#items(it.items, hide, frame), o)
      case 'title':
        return shape.title(
          it.paras.map((p) => this.#text(p.fill, hide)),
          o,
        )
      case 'body':
      case 'textBox':
        return shape[it.kind](
          it.paras.map((p) => this.#para(p, hide)),
          o,
        )
      case 'ph': {
        const word = it.fill === 'word' || it.fill === 'long'
        const long = it.fill === 'long' ? LONG : ''
        if (it.type === 'dt' || it.type === 'sldNum') return shape.ph(it.type, word ? 'dropped' : '', o)
        if (it.type === 'ftr') return shape.ph(it.type, word ? `${hide ? 'h' : 'v'}F${it.variant}${long}` : '', o)
        return shape.ph(it.type, this.#text(it.fill, hide), o)
      }
      case 'table': {
        const rows = it.rows.map((row) => row.map((c) => this.#cell(c, hide)))
        return shape.table(rows, it.gridCols === undefined ? o : { ...o, gridCols: it.gridCols })
      }
      case 'smartArt':
        if (frame.hidden !== undefined && this.#oneFrame) return ''
        frame.hidden ??= hide
        return shape.smartArt(o)
    }
  }

  #para(p: ParaGen, hide: boolean): Para {
    const out: Para = { text: this.#text(p.fill, hide) }
    if (p.bullet !== undefined) out.bullet = p.bullet
    if (p.lvl !== undefined) out.lvl = p.lvl
    return out
  }

  #cell(c: CellGen, hide: boolean): CellSpec {
    const out: CellSpec = { text: this.#text(c.fill, hide) }
    if (c.gridSpan !== undefined) out.gridSpan = c.gridSpan
    if (c.rowSpan !== undefined) out.rowSpan = c.rowSpan
    if (c.hMerge) out.hMerge = true
    if (c.vMerge) out.vMerge = true
    return out
  }
}

/** A block without its path (a title cut away or left out changes the path of the blocks before it). */
function withoutPath(block: Block): Omit<Block, 'path'> {
  const { path: _, ...rest } = block
  return rest
}

/** The cells a table block holds: its rows times its width. */
const cells = (block: Block): number =>
  block.kind === 'table' ? block.rows.length * block.rows.reduce((w, row) => Math.max(w, row.length), 0) : 0

// From Task 18 (spec §9): truncated output is the longest prefix in output order; here, that it is a prefix.
it('truncation keeps a prefix of the output, in output order, within the limits', async () => {
  const include = fc.record({ hidden: fc.boolean(), notes: fc.boolean(), headersFooters: fc.boolean() })
  // One or two output limits, each set to a share, in percent, of what the full output holds (over 100: not reached).
  const share = fc.record({
    key: fc.constantFrom('maxBlocks', 'maxOutputChars', 'maxCells'),
    percent: fc.noBias(fc.integer({ min: 0, max: 110 })),
  })
  await fc.assert(
    fc.asyncProperty(deckGen, include, fc.array(share, { minLength: 1, maxLength: 2 }), async (slides, inc, shares) => {
      const bytes = buildPptx(new Renderer(false).deck(slides))
      const opts: ExtractOptions = { include: inc }
      const full = asSuccess(await extract(bytes, opts))
      expect(full.warnings).toEqual([])
      const lim: Partial<Limits> = {}
      const held = {
        maxBlocks: full.blocks.length,
        maxOutputChars: full.text.length,
        maxCells: full.blocks.reduce((n, b) => n + cells(b), 0),
      }
      for (const { key, percent } of shares) lim[key] = Math.floor((percent / 100) * held[key])
      const cut = asSuccess(await extract(bytes, { ...opts, limits: lim }))
      const truncated = cut.warnings.filter((w) => w.code === 'OUTPUT_TRUNCATED')
      expect(cut.warnings).toEqual(truncated)
      if (truncated.length === 0) {
        expect(cut).toEqual(full)
        return
      }
      expect(truncated).toHaveLength(1)
      expect([cut.status, cut.hidden.complete]).toEqual(['partial', false])
      expect(full.text.startsWith(cut.text), `${JSON.stringify(cut.text)} / ${JSON.stringify(full.text)}`).toBe(true)

      // Within the limits.
      const max: Limits = { ...DEFAULT_LIMITS, ...lim }
      expect(cut.blocks.length).toBeLessThanOrEqual(max.maxBlocks)
      expect(cut.text.length).toBeLessThanOrEqual(max.maxOutputChars)
      expect(cut.blocks.reduce((n, b) => n + cells(b), 0)).toBeLessThanOrEqual(max.maxCells)

      // The blocks are a prefix of the full output's; the last one may be a table cut at a row.
      const n = cut.blocks.length
      for (let i = 0; i < n - 1; i++)
        expect(withoutPath(cut.blocks[i] as Block)).toEqual(withoutPath(full.blocks[i] as Block))
      const last = cut.blocks[n - 1]
      const whole = full.blocks[n - 1]
      if (last === undefined || whole === undefined) return
      if (last.kind === 'table' && whole.kind === 'table') {
        // No row past the cut (the internal row of text past maxCells, say) is ever output.
        expect(whole.rows.slice(0, last.rows.length)).toEqual(last.rows)
        expect(whole.text.startsWith(last.text)).toBe(true)
        expect([last.source, last.rows.length > 0]).toEqual([whole.source, true])
      } else expect(withoutPath(last)).toEqual(withoutPath(whole))
    }),
    FUZZ,
  )
})

// From Task 17 (spec §8.6): the hidden summary does not depend on include.hidden, and include.hidden adds the hidden
// content and nothing else. No notes or diagram part is shared between slides, and no output limit is hit.
it('include.hidden adds exactly the hidden content and leaves the hidden summary as it is', async () => {
  const isHidden = (b: Block): boolean => /\bh/.test(b.text)
  await fc.assert(
    fc.asyncProperty(deckGen, async (slides) => {
      const bytes = buildPptx(new Renderer(true).deck(slides))
      const off = asSuccess(await extract(bytes))
      const on = asSuccess(await extract(bytes, { include: { hidden: true } }))
      expect([off.warnings, on.warnings]).toEqual([[], []])
      expect(on.hidden).toEqual({ ...off.hidden, included: true })
      expect(off.hidden.complete).toBe(true)
      for (const b of on.blocks) {
        expect(isHidden(b) && /\bv/.test(b.text), b.text).toBe(false)
        expect(b.text).not.toContain('dropped')
      }
      expect(off.blocks.map(withoutPath)).toEqual(on.blocks.filter((b) => !isHidden(b)).map(withoutPath))
      // Hidden footers are output with hidden content but never counted.
      expect(off.hidden.found).toBe(on.blocks.some((b) => isHidden(b) && b.source.part !== 'footer'))
    }),
    FUZZ,
  )
})
