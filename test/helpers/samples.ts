import { inflateSync, unzipSync, zipSync } from 'fflate'
import { extract } from '../../src/index.ts'
import { buildDocx, w } from './docx.ts'
import { buildPptx, shape } from './pptx.ts'
import { buildXlsb, type XRow } from './xlsb.ts'
import { buildXlsx, type CellInput } from './xlsx.ts'

// Sample documents of every format the timing tests cover, without node:* imports so that they build in a browser and
// in workerd too. Each format plan adds its format to SAMPLE_FORMATS (roadmap v2 §6.9).

/** The formats sampleDocument, largeDocument and longDocument build. */
export const SAMPLE_FORMATS = ['docx', 'xlsx', 'pptx', 'xlsb'] as const
export type SampleFormat = (typeof SAMPLE_FORMATS)[number]

/** A document of `format` whose only text is `text`: a paragraph, the cell A1 of a sheet `S`, or a slide title. */
export function sampleDocument(format: SampleFormat, text: string): Uint8Array {
  switch (format) {
    case 'docx':
      return buildDocx({ body: w.para(text) })
    case 'xlsx':
      return buildXlsx({ sheets: [{ name: 'S', rows: [[text]] }] })
    case 'pptx':
      return buildPptx({ slides: [{ shapes: shape.title(text) }] })
    case 'xlsb':
      return buildXlsb({ sheets: [{ name: 'S', rows: [{ r: 1, cells: [{ c: 1, t: 'st', v: text }] }] }] })
  }
}

export interface LargeOptions {
  /** Repacks the archive with stored entries, in the same order. */
  readonly stored?: boolean
  /** The text of the i-th item (0-based); default `paragraph ${i} ğüşİ`. */
  readonly text?: (i: number) => string
  /** The columns of a sheet; default 4. */
  readonly cols?: number
}

/** How many paragraphs largeDocument puts on one slide. */
const PER_SLIDE = 200

/**
 * A document of `format` with `n` items of text: `n` paragraphs (docx); one sheet `S` of `Math.ceil(n / cols)` rows of
 * `cols` cells, filled row by row, the last row maybe short (xlsx: shared strings, xlsb: BrtCellSt); or
 * `Math.ceil(n / 200)` slides of one text box of 200 paragraphs (pptx).
 */
export function largeDocument(format: SampleFormat, n: number, o: LargeOptions = {}): Uint8Array {
  const text = (i: number): string => o.text?.(i) ?? `paragraph ${i} ğüşİ`
  const cols = o.cols ?? 4
  let bytes: Uint8Array
  switch (format) {
    case 'docx': {
      let body = ''
      for (let i = 0; i < n; i++) body += w.para(text(i))
      bytes = buildDocx({ body })
      break
    }
    case 'xlsx': {
      const rows: CellInput[][] = []
      for (let first = 0; first < n; first += cols)
        rows.push(Array.from({ length: Math.min(cols, n - first) }, (_, c) => text(first + c)))
      bytes = buildXlsx({ sheets: [{ name: 'S', rows }] })
      break
    }
    case 'xlsb': {
      const rows: XRow[] = []
      for (let first = 0; first < n; first += cols)
        rows.push({
          r: first / cols + 1,
          cells: Array.from({ length: Math.min(cols, n - first) }, (_, c) => ({
            c: c + 1,
            t: 'st' as const,
            v: text(first + c),
          })),
        })
      bytes = buildXlsb({ sheets: [{ name: 'S', rows }] })
      break
    }
    case 'pptx': {
      const slides = []
      for (let first = 0; first < n; first += PER_SLIDE)
        slides.push({
          shapes: shape.textBox(Array.from({ length: Math.min(PER_SLIDE, n - first) }, (_, k) => text(first + k))),
        })
      bytes = buildPptx({ slides })
      break
    }
  }
  return o.stored === true ? zipSync(unzipSync(bytes), { level: 0 }) : bytes
}

/** A synchronous options.inflateRaw: nothing in it waits for a macrotask. */
const inflateRaw = (c: Uint8Array, size: number): Uint8Array => inflateSync(c, { out: new Uint8Array(size + 1) })

/**
 * A stored largeDocument of `format` that takes more than `minMs` to read here (with a synchronous inflateRaw): `n`
 * starts at 2,000 and doubles, at most eight times, until it does. A fixed size could be read before the scheduler's
 * first 50 ms slice ends on a fast machine. Throws when the read is not `ok` or never takes that long.
 */
export async function longDocument(format: SampleFormat, minMs: number = 200): Promise<Uint8Array> {
  for (let n = 2000, k = 0; k <= 8; n *= 2, k++) {
    const doc = largeDocument(format, n, { stored: true })
    const started = performance.now()
    const r = await extract(doc, { inflateRaw })
    if (r.status !== 'ok') break
    if (performance.now() - started > minMs) return doc
  }
  throw new Error(`too fast to test: ${format}`)
}
