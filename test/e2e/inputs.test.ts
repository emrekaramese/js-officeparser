// Every accepted input kind through the public entry points (spec §6 Input, §5.1): a Blob is read lazily, range by
// range; a ReadableStream is buffered up to maxInputBytes; a Uint8Array over shared memory reads like any other; a
// transferred (detached) buffer is a wrong input. Each gives the result of the same bytes in a plain Uint8Array.
import { inflateSync } from 'fflate'
import type { Converter, ExtractResult } from '../../src/index.ts'
import { detectFormat, extract, extractText } from '../../src/index.ts'
import { extract as extractPptx, extractText as extractPptxText } from '../../src/pptx.ts'
import { storedDocx } from '../helpers/adversarial.ts'
import { asFailure, asSuccess, minimalDocx, split, streamOf } from '../helpers/common.ts'
import { docxFiles, w } from '../helpers/docx.ts'
import { buildPptx, shape } from '../helpers/pptx.ts'
import { largeDocument } from '../helpers/samples.ts'
import { buildXlsb } from '../helpers/xlsb.ts'
import { zip } from '../helpers/zip.ts'

/** `n` bytes that do not compress, the same on every run (xorshift32). */
function noise(n: number): Uint8Array {
  const out = new Uint8Array(n)
  let x = 2463534242
  for (let i = 0; i < n; i++) {
    x ^= x << 13
    x ^= x >>> 17
    x ^= x << 5
    out[i] = x & 0xff
  }
  return out
}

/** A deflated two-slide deck with 4 MiB of incompressible media, which reading never needs. */
const deck = buildPptx({
  slides: [
    { shapes: shape.title('Inputs') + shape.body(['from a Blob', 'from a stream']) },
    { shapes: shape.textBox(['çğ 日本語 👍🏽']), notes: shape.body(['notes']) },
  ],
  extra: { 'ppt/media/video1.bin': noise(4 << 20) },
})

let expected: ExtractResult
beforeAll(async () => {
  expected = await extract(deck)
  expect([expected.status, expected.text]).toEqual([
    'ok',
    'Inputs\n\nfrom a Blob\n\nfrom a stream\n\nçğ 日本語 👍🏽\n\nnotes',
  ])
})

/** A Blob of `bytes` that counts the bytes its slices cover; reading the whole Blob at once is not expected. */
function countingBlob(bytes: Uint8Array) {
  const blob = new Blob([bytes])
  const slice = Blob.prototype.slice
  const counter = { bytes: 0, reads: 0 }
  vi.spyOn(blob, 'slice').mockImplementation((start = 0, end = blob.size) => {
    counter.bytes += end - start
    counter.reads++
    return slice.call(blob, start, end)
  })
  const whole = [vi.spyOn(blob, 'arrayBuffer'), vi.spyOn(blob, 'stream'), vi.spyOn(blob, 'bytes')]
  return { blob, counter, readWhole: () => whole.some((spy) => spy.mock.calls.length > 0) }
}

/**
 * A ReadableStream of `bytes` delivered in chunks of `size` bytes, one per pull. `delivered()` tells how many bytes
 * it has handed out; `cancel` records its cancellations.
 */
function chunkedStream(bytes: Uint8Array, size: number) {
  let at = 0
  const cancel = vi.fn()
  const stream = new ReadableStream<Uint8Array>({
    pull(c) {
      if (at >= bytes.length) {
        c.close()
      } else {
        c.enqueue(bytes.slice(at, at + size))
        at += size
      }
    },
    cancel,
  })
  return { stream, cancel, delivered: () => Math.min(at, bytes.length) }
}

/** A stream is cancelled in a setImmediate after reading stops (see cancelQuietly in src/io/source.ts). */
const cancelled = () => new Promise((r) => setImmediate(r))

describe('a Blob is read lazily: only the byte ranges reading needs', () => {
  it('extract and extractText give the result of the same bytes', async () => {
    for (const read of [extract, extractPptx]) {
      const { blob, counter, readWhole } = countingBlob(deck)
      expect(await read(blob)).toEqual(expected)
      expect(readWhole()).toBe(false)
      expect(counter.reads).toBeGreaterThan(1)
      expect(counter.bytes).toBeLessThan(blob.size * 0.05)
    }
    for (const read of [extractText, extractPptxText]) {
      const { blob, counter } = countingBlob(deck)
      expect(await read(blob)).toBe(expected.text)
      expect(counter.bytes).toBeLessThan(blob.size * 0.05)
    }
  })
  it('detectFormat reads only what detection needs', async () => {
    const { blob, counter, readWhole } = countingBlob(deck)
    expect(await detectFormat(blob)).toBe('pptx')
    expect(readWhole()).toBe(false)
    expect(counter.bytes).toBeLessThan(blob.size * 0.05)
  })
})

describe('a ReadableStream is buffered, then read like the bytes', () => {
  it('a Blob stream and a stream of small chunks give the result of the same bytes', async () => {
    expect(await extract(new Blob([deck]).stream())).toEqual(expected)
    expect(await extractPptx(new Blob([deck]).stream())).toEqual(expected)
    expect(await extract(chunkedStream(deck, 7919).stream)).toEqual(expected)
    expect(await extractText(chunkedStream(deck, 1000).stream)).toBe(expected.text)
    expect(await extractPptxText(chunkedStream(deck, 65_536).stream)).toBe(expected.text)
  })
  it('a stream of exactly maxInputBytes is read; a longer one is LIMIT_EXCEEDED, read no further', async () => {
    const exact = chunkedStream(deck, 7919)
    expect(await extract(exact.stream, { limits: { maxInputBytes: deck.length } })).toEqual(expected)
    await cancelled()
    expect(exact.cancel).not.toHaveBeenCalled()

    // One byte too many: the last chunk crosses the limit.
    const over = chunkedStream(deck, 7919)
    expect(await extract(over.stream, { limits: { maxInputBytes: deck.length - 1 } })).toEqual({
      status: 'error',
      format: 'unknown',
      error: {
        code: 'LIMIT_EXCEEDED',
        limit: 'maxInputBytes',
        message: `The input is larger than maxInputBytes (${deck.length - 1} bytes)`,
      },
      text: '',
      blocks: [],
      metadata: {},
      warnings: [],
      version: expected.version,
    })

    // A quarter of the deck allowed: the stream is cancelled at the chunk that crosses the limit.
    const quarter = Math.floor(deck.length / 4)
    for (const read of [extract, extractPptx]) {
      const long = chunkedStream(deck, 7919)
      expect(await read(long.stream, { limits: { maxInputBytes: quarter } })).toMatchObject({
        status: 'error',
        format: 'unknown',
        error: { code: 'LIMIT_EXCEEDED', limit: 'maxInputBytes' },
      })
      await cancelled()
      expect(long.cancel).toHaveBeenCalledOnce()
      expect(long.delivered()).toBeLessThan(quarter + 2 * 7919)
    }
    const text = chunkedStream(deck, 7919)
    await expect(extractText(text.stream, { limits: { maxInputBytes: quarter } })).rejects.toMatchObject({
      name: 'ExtractError',
      code: 'LIMIT_EXCEEDED',
      limit: 'maxInputBytes',
      format: 'unknown',
    })
    await cancelled()
    expect(text.cancel).toHaveBeenCalledOnce()
  })
})

it.each([
  ['deflated', 6],
  ['stored', 0],
] as const)('a Uint8Array over a SharedArrayBuffer reads like the same bytes (%s deck)', async (_, level) => {
  const bytes = buildPptx({ slides: [{ shapes: shape.title('Hello SAB') + shape.body(['shared']) }], level })
  const shared = new Uint8Array(new SharedArrayBuffer(bytes.length + 10)).subarray(5, 5 + bytes.length)
  shared.set(bytes)
  const plain = await extract(bytes)
  expect([plain.status, plain.text]).toEqual(['ok', 'Hello SAB\n\nshared'])
  expect(await extract(shared)).toEqual(plain)
  expect(await extractPptx(shared)).toEqual(plain)
  expect(await extractText(shared)).toBe(plain.text)
  expect(await detectFormat(shared)).toBe('pptx')
  expect(shared).toEqual(bytes) // never modified
})

describe('a detached (transferred) buffer is a wrong input: a TypeError, never a result', () => {
  /** A deck whose buffer was transferred, as postMessage(bytes, [bytes.buffer]) does. */
  const detached = () => {
    const bytes = buildPptx({ slides: [{ shapes: shape.title('gone') }] })
    const buffer = bytes.buffer as ArrayBuffer
    structuredClone(buffer, { transfer: [buffer] })
    return { bytes, buffer }
  }
  it.each([
    ['Uint8Array', () => detached().bytes],
    ['ArrayBuffer', () => detached().buffer],
  ])('%s', async (_, make) => {
    const message = 'The input buffer is detached (it was transferred)'
    for (const call of [extract, extractText, extractPptx, extractPptxText, detectFormat])
      await expect(call(make())).rejects.toThrow(new TypeError(message))
  })
})

it('an extraction without a signal lets timers run', { timeout: 30_000 }, async () => {
  const bytes = storedDocx(32)
  let turns = 0
  const timer = setInterval(() => {
    turns++
  }, 5)
  const r = await extract(bytes, { limits: { maxOutputChars: Infinity, maxBlocks: Infinity } })
  clearInterval(timer)
  expect(r.status).toBe('ok')
  expect(turns).toBeGreaterThanOrEqual(3)
})

describe('a runtime without DecompressionStream', () => {
  const MESSAGE =
    "This runtime has no DecompressionStream('deflate-raw'); pass options.inflateRaw to read compressed parts."
  const inflateRaw = (compressed: Uint8Array) => inflateSync(compressed)
  afterEach(() => vi.unstubAllGlobals())

  it('fails with UNSUPPORTED_RUNTIME and says how to go on', async () => {
    vi.stubGlobal('DecompressionStream', undefined)
    // The error comes while the format is detected, in [Content_Types].xml: like any error found there, the result
    // names the container, the most specific format known by then (spec §5.3).
    expect(asFailure(await extract(minimalDocx()))).toMatchObject({
      status: 'error',
      format: 'zip',
      error: { code: 'UNSUPPORTED_RUNTIME', message: MESSAGE, part: '[Content_Types].xml' },
    })
  })
  it('still reads stored archives, and deflated ones with inflateRaw', async () => {
    vi.stubGlobal('DecompressionStream', undefined)
    expect((await extract(zip(docxFiles({ body: w.para('düz') }), { level: 0 }))).text).toBe('düz')
    expect((await extract(minimalDocx(), { inflateRaw })).text).toBe('Hello')
  })
  it('detectFormat rejects with the same message, and takes inflateRaw', async () => {
    vi.stubGlobal('DecompressionStream', undefined)
    await expect(detectFormat(minimalDocx())).rejects.toThrow(MESSAGE)
    expect(await detectFormat(minimalDocx(), { inflateRaw })).toBe('docx')
  })
  it('a DecompressionStream that does not know deflate-raw is reported the same way', async () => {
    vi.stubGlobal(
      'DecompressionStream',
      class {
        constructor() {
          throw new TypeError('Unsupported compression format')
        }
      },
    )
    expect(asFailure(await extract(minimalDocx())).error.code).toBe('UNSUPPORTED_RUNTIME')
  })
})

it.each(['docx', 'xlsx', 'pptx', 'xlsb'] as const)('extracts a %s stream in odd chunks like its bytes', async (f) => {
  const bytes = largeDocument(f, 3000)
  expect(await extract(streamOf(split(bytes, [1, 7, 70_000, 3, 65_536])))).toEqual(await extract(bytes))
})

describe('converter rule v2 at the root entry point', () => {
  const book = () => buildXlsb({ sheets: [{ name: 'S', rows: [{ r: 1, cells: [{ c: 1, t: 'st', v: 'a' }] }] }] })
  it("convertFirst: a converter that transfers its input leaves the caller's bytes intact", async () => {
    const bytes = book()
    const convert: Converter = async (file) => {
      const buffer = file.bytes.buffer as ArrayBuffer
      structuredClone(buffer, { transfer: [buffer] })
      return null
    }
    const r = asSuccess(await extract(bytes, { convert, convertFirst: true }))
    expect([r.text, r.warnings.map((x) => x.code), bytes.byteLength > 0]).toEqual([
      'S\n\na',
      ['CONVERSION_SKIPPED'],
      true,
    ])
  })
  it('a Blob is not read whole when the file is read natively, even with a converter given', async () => {
    const bytes = buildXlsb({
      sheets: [{ name: 'S', rows: [{ r: 1, cells: [{ c: 1, t: 'st', v: 'a' }] }] }],
      extra: { 'xl/media/big.bin': new Uint8Array(1 << 20) },
      level: 0,
    })
    const blob = new Blob([bytes])
    let read = 0
    const counting = {
      size: blob.size,
      slice: (start: number, end: number) => {
        read += end - start
        return blob.slice(start, end)
      },
      arrayBuffer: () => blob.arrayBuffer(),
    }
    const convert = vi.fn<Converter>(async () => null)
    const r = await extract(counting as unknown as Blob, { convert })
    expect([r.status, convert.mock.calls.length]).toEqual(['ok', 0])
    expect(read).toBeLessThan(bytes.length / 2)
  })
  it('thirty concurrent calls for a natively readable file never reach a converter that would refuse them', async () => {
    const bytes = book()
    const convert = vi.fn<Converter>(async () => {
      throw new Error('The LibreOffice queue is full (maxQueue 16).')
    })
    const results = await Promise.all(Array.from({ length: 30 }, () => extract(bytes, { convert })))
    expect([results.every((r) => r.status === 'ok'), convert.mock.calls.length]).toEqual([true, 0])
  })
})
