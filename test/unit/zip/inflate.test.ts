import { deflateSync, inflateSync } from 'fflate'
import { DocError, InputReadError } from '../../../src/api/errors.ts'
import { resolveOptions } from '../../../src/api/options.ts'
import type { InflateRaw } from '../../../src/api/types.ts'
import { createCtx } from '../../../src/core/context.ts'
import { type ByteSource, toSource } from '../../../src/io/source.ts'
import { readZip, type ZipArchive, type ZipEntry } from '../../../src/zip/archive.ts'
import { inflateEntry, readEntryBytes } from '../../../src/zip/inflate.ts'
import { concat } from '../../helpers/common.ts'
import { rawZip } from '../../helpers/raw-zip.ts'
import { zip } from '../../helpers/zip.ts'

const open = async (b: Uint8Array, opts = {}) => {
  const ctx = createCtx(resolveOptions(opts))
  const z = await readZip(await toSource(b, 1e9), ctx)
  return { z, ctx }
}
const text = (u: Uint8Array) => new TextDecoder().decode(u)
/** Looks an entry up; a missing entry is a bug in the test. */
const entry = (z: ZipArchive, name: string): ZipEntry => z.get(name) ?? expect.unreachable(`No entry ${name}`)

it('inflates deflate and stored entries', async () => {
  const { z, ctx } = await open(zip({ 'a.xml': '<a>héllo</a>', 'b.xml': '<b/>' }, { level: 6 }))
  expect(text(await readEntryBytes(z, entry(z, 'a.xml'), ctx))).toBe('<a>héllo</a>')
  const r = await open(zip({ 'b.xml': '<b/>' }, { level: 0 }))
  expect(text(await readEntryBytes(r.z, entry(r.z, 'b.xml'), r.ctx))).toBe('<b/>')
})
it('stops a zip bomb at maxEntryBytes', async () => {
  const { z, ctx } = await open(zip({ 'bomb.xml': new Uint8Array(8 * 1024 * 1024) }, { level: 6 }), {
    limits: { maxEntryBytes: 1024 * 1024 },
  })
  await expect(readEntryBytes(z, entry(z, 'bomb.xml'), ctx)).rejects.toMatchObject({
    code: 'LIMIT_EXCEEDED',
    limit: 'maxEntryBytes',
    part: 'bomb.xml',
  })
})
it('rejects data larger than the declared size', async () => {
  const { z, ctx } = await open(rawZip([{ name: 'a', data: new Uint8Array(100), method: 8, declaredSize: 10 }]))
  const err = await readEntryBytes(z, entry(z, 'a'), ctx).catch((e: unknown) => e)
  expect(err).toMatchObject({ code: 'CORRUPT', part: 'a' })
  expect(err).not.toHaveProperty('format') // a data error: a secondary part is skipped
})
it('rejects data that runs into the next entry once the local extra field is known', async () => {
  // Central directory: a's extra field is 0 and b's offset is 100, so the eager check passes; with a local extra field
  // of 200 bytes a's data ends at 281 > 100.
  const { z, ctx } = await open(
    rawZip([
      { name: 'a', data: new Uint8Array(50), localExtra: new Uint8Array(200) },
      { name: 'b', data: new Uint8Array(50), cdOffset: 100 },
    ]),
  )
  await expect(readEntryBytes(z, entry(z, 'a'), ctx)).rejects.toMatchObject({
    code: 'CORRUPT',
    format: 'zip',
    part: 'a',
  })
})
it('rejects local/central name and method mismatch as structural', async () => {
  const a = await open(rawZip([{ name: 'a.xml', localName: 'evil.xml', data: new Uint8Array(3) }]))
  await expect(readEntryBytes(a.z, entry(a.z, 'a.xml'), a.ctx)).rejects.toMatchObject({
    code: 'CORRUPT',
    format: 'zip',
    part: 'a.xml',
  })
  const b = await open(rawZip([{ name: 'b.xml', localMethod: 8, data: new Uint8Array(3) }]))
  await expect(readEntryBytes(b.z, entry(b.z, 'b.xml'), b.ctx)).rejects.toMatchObject({
    code: 'CORRUPT',
    format: 'zip',
    part: 'b.xml',
  })
})
it('rejects a local header without its signature as structural', async () => {
  // readZip only checks the signature at byte 0, so b's local header is first checked when b is read.
  const bytes = rawZip([
    { name: 'a', data: new Uint8Array(1) },
    { name: 'b', data: new Uint8Array(1) },
  ])
  bytes[entry((await open(bytes)).z, 'b').localHeaderOffset] = 0
  const { z, ctx } = await open(bytes)
  await expect(readEntryBytes(z, entry(z, 'b'), ctx)).rejects.toMatchObject({
    code: 'CORRUPT',
    format: 'zip',
    part: 'b',
  })
})
it('rethrows a DocError from the source as structural while opening an entry; I/O errors pass through', async () => {
  const inner = await toSource(rawZip([{ name: 'a', data: new Uint8Array(1) }]), 1e9)
  let failure: unknown
  const source: ByteSource = {
    size: inner.size,
    read: (offset, length) => (failure === undefined ? inner.read(offset, length) : Promise.reject(failure)),
  }
  const ctx = createCtx(resolveOptions({}))
  const z = await readZip(source, ctx)
  failure = new DocError('CORRUPT', 'short read', { format: 'unknown' })
  await expect(readEntryBytes(z, entry(z, 'a'), ctx)).rejects.toMatchObject({
    code: 'CORRUPT',
    format: 'zip',
    part: 'a',
  })
  failure = new InputReadError(new Error('disk'))
  await expect(readEntryBytes(z, entry(z, 'a'), ctx)).rejects.toBe(failure)
})
it('flags encrypted entries and unknown methods only when read', async () => {
  const { z, ctx } = await open(
    rawZip([
      { name: 'e', flags: 1, data: new Uint8Array(3) },
      { name: 'm', method: 12, data: new Uint8Array(1) },
    ]),
  )
  // Data errors: no format, so a secondary part is skipped.
  const encrypted = await readEntryBytes(z, entry(z, 'e'), ctx).catch((e: unknown) => e)
  expect(encrypted).toMatchObject({ code: 'ENCRYPTED', part: 'e' })
  expect(encrypted).not.toHaveProperty('format')
  const method = await readEntryBytes(z, entry(z, 'm'), ctx).catch((e: unknown) => e)
  expect(method).toMatchObject({ code: 'CORRUPT', part: 'm', message: expect.stringContaining('compression method') })
  expect(method).not.toHaveProperty('format')
})
it('A2: a local entry missing from the central directory is never seen', async () => {
  const { z } = await open(
    rawZip([{ name: 'a.xml', data: new Uint8Array(1) }], {
      hiddenLocal: { name: 'ppt/slides/evil.xml', data: new Uint8Array(1) },
    }),
  )
  expect(z.entries.map((e) => e.name)).toEqual(['a.xml'])
})
it('a part read whole fails on its declared size before any byte of it is read', async () => {
  const bytes = rawZip([{ name: 'a.xml', data: new Uint8Array(100), method: 8, declaredSize: 2048 }])
  const reads: number[] = []
  const ctx = createCtx(resolveOptions({ limits: { maxEntryBytes: 1024 } }))
  const inner = await toSource(bytes, 1e9)
  const source: ByteSource = {
    size: inner.size,
    read: (offset, length) => {
      reads.push(length)
      return inner.read(offset, length)
    },
  }
  const z = await readZip(source, ctx)
  reads.length = 0
  await expect(inflateEntry(z, entry(z, 'a.xml'), ctx, true).next()).rejects.toMatchObject({
    code: 'LIMIT_EXCEEDED',
    limit: 'maxEntryBytes',
    part: 'a.xml',
  })
  expect(reads).toEqual([])
  // Not whole: the data is read, and its real size decides.
  const drain = async () => {
    for await (const _ of inflateEntry(z, entry(z, 'a.xml'), ctx)) {
      // read to the end
    }
  }
  await expect(drain()).rejects.toMatchObject({ code: 'CORRUPT', part: 'a.xml' })
})
it('a part read whole fails on a declared size above the remaining maxTotalBytes', async () => {
  const { z, ctx } = await open(zip({ 'a.xml': new Uint8Array(2048) }, { level: 6 }), {
    limits: { maxEntryBytes: 1 << 20, maxTotalBytes: 1024 },
  })
  await expect(inflateEntry(z, entry(z, 'a.xml'), ctx, true).next()).rejects.toMatchObject({
    code: 'LIMIT_EXCEEDED',
    limit: 'maxTotalBytes',
    part: 'a.xml',
  })
})
it('uses inflateRaw when given and validates its output', async () => {
  const inflateRaw = vi.fn((_c: Uint8Array, size: number) => new Uint8Array(size + 1))
  const { z, ctx } = await open(zip({ 'a.xml': '<a/>' }, { level: 6 }), { inflateRaw })
  await expect(readEntryBytes(z, entry(z, 'a.xml'), ctx)).rejects.toMatchObject({ code: 'CORRUPT' })
  expect(inflateRaw).toHaveBeenCalledWith(expect.any(Uint8Array), 4, 134217728)
})
it('rejects an oversized declared size before calling inflateRaw', async () => {
  const inflateRaw = vi.fn<InflateRaw>()
  const { z, ctx } = await open(zip({ 'a.xml': new Uint8Array(2048) }, { level: 6 }), {
    inflateRaw,
    limits: { maxEntryBytes: 1024 },
  })
  await expect(readEntryBytes(z, entry(z, 'a.xml'), ctx)).rejects.toMatchObject({
    code: 'LIMIT_EXCEEDED',
    limit: 'maxEntryBytes',
    part: 'a.xml',
  })
  expect(inflateRaw).not.toHaveBeenCalled()
})
it('rejects a declared size above the remaining maxTotalBytes before calling inflateRaw', async () => {
  const inflateRaw = vi.fn<InflateRaw>()
  const { z, ctx } = await open(zip({ 'a.xml': new Uint8Array(2048) }, { level: 6 }), {
    inflateRaw,
    limits: { maxEntryBytes: 1 << 20, maxTotalBytes: 1024 },
  })
  await expect(readEntryBytes(z, entry(z, 'a.xml'), ctx)).rejects.toMatchObject({
    code: 'LIMIT_EXCEEDED',
    limit: 'maxTotalBytes',
    part: 'a.xml',
  })
  expect(inflateRaw).not.toHaveBeenCalled()
})
it('writes compressed data in slices of at most 4 KiB', async () => {
  const Orig = globalThis.DecompressionStream
  const sizes: number[] = []
  // A thin wrapper that records the size of every chunk written to the stream.
  vi.stubGlobal(
    'DecompressionStream',
    class {
      readonly readable: ReadableStream<Uint8Array>
      readonly writable: WritableStream<Uint8Array>
      constructor(f: 'deflate-raw') {
        const d = new Orig(f)
        const tap = new TransformStream<Uint8Array, Uint8Array>({
          transform(c, ctl) {
            sizes.push(c.length)
            ctl.enqueue(c)
          },
        })
        void tap.readable.pipeTo(d.writable).catch(() => {})
        this.writable = tap.writable
        this.readable = d.readable
      }
    },
  )
  try {
    const { z, ctx } = await open(zip({ 'a.xml': crypto.getRandomValues(new Uint8Array(30_000)) }, { level: 6 }))
    await readEntryBytes(z, entry(z, 'a.xml'), ctx)
    expect(Math.max(...sizes)).toBeLessThanOrEqual(4096)
    expect(sizes.reduce((a, b) => a + b, 0)).toBe(entry(z, 'a.xml').compressedSize)
  } finally {
    vi.unstubAllGlobals()
  }
})
it('cancels the stream when reading stops early', async () => {
  const Orig = globalThis.DecompressionStream
  let cancelled = 0
  // A thin wrapper that counts cancellations of the readable side (a closed stream never calls cancel()).
  vi.stubGlobal(
    'DecompressionStream',
    class {
      readonly readable: ReadableStream<Uint8Array>
      readonly writable: WritableStream<Uint8Array>
      constructor(f: 'deflate-raw') {
        const d = new Orig(f)
        const inner = d.readable.getReader()
        this.writable = d.writable
        this.readable = new ReadableStream<Uint8Array>({
          async pull(ctl) {
            const r = await inner.read()
            if (r.done) ctl.close()
            else ctl.enqueue(r.value)
          },
          cancel(reason) {
            cancelled++
            return inner.cancel(reason)
          },
        })
      }
    },
  )
  try {
    const big = await open(zip({ 'a.xml': new Uint8Array(16 * 1024 * 1024) }, { level: 6 }))
    for await (const _ of inflateEntry(big.z, entry(big.z, 'a.xml'), big.ctx)) break // the consumer stops
    expect(cancelled).toBe(1)
    const bomb = await open(zip({ b: new Uint8Array(8 * 1024 * 1024) }, { level: 6 }), {
      limits: { maxEntryBytes: 1 << 20 },
    })
    await expect(readEntryBytes(bomb.z, entry(bomb.z, 'b'), bomb.ctx)).rejects.toMatchObject({ code: 'LIMIT_EXCEEDED' })
    expect(cancelled).toBe(2)
    const small = await open(zip({ 'c.xml': '<c/>' }, { level: 6 }))
    expect(text(await readEntryBytes(small.z, entry(small.z, 'c.xml'), small.ctx))).toBe('<c/>')
    expect(cancelled).toBe(2)
  } finally {
    vi.unstubAllGlobals()
  }
})
it('hands the output of inflateRaw on in views of at most 64 KiB, with a tick before each', async () => {
  const data = Uint8Array.from({ length: 200_000 }, (_, i) => (i * 7919) % 251)
  let out: Uint8Array | undefined
  const inflateRaw = (c: Uint8Array, size: number) => {
    out = inflateSync(c, { out: new Uint8Array(size) })
    return out
  }
  const { z, ctx } = await open(zip({ 'a.bin': data }, { level: 6 }), { inflateRaw })
  const tick = vi.spyOn(ctx.scheduler, 'tick')
  const chunks: Uint8Array[] = []
  const ticks: number[] = []
  for await (const chunk of inflateEntry(z, entry(z, 'a.bin'), ctx)) {
    chunks.push(chunk)
    ticks.push(tick.mock.calls.length)
  }
  expect(chunks.map((c) => c.length)).toEqual([65_536, 65_536, 65_536, 3_392])
  // Views of the one buffer inflateRaw returned, never copies.
  for (const [i, c] of chunks.entries()) expect([c.buffer, c.byteOffset]).toEqual([out?.buffer, i * 65_536])
  expect(concat(...chunks)).toEqual(data)
  // Every chunk is preceded by a tick of its own, so a large part is parsed between yields.
  expect(ticks[0]).toBeGreaterThan(0)
  for (let i = 1; i < ticks.length; i++) expect(ticks[i]).toBeGreaterThan(ticks[i - 1] as number)
})
it('checks the signal right before and right after calling inflateRaw', async () => {
  const reason = new Error('stop')
  const inflate = (c: Uint8Array, size: number) => inflateSync(c, { out: new Uint8Array(size) })
  const files = zip({ 'a.xml': '<a/>', 'empty.xml': '' }, { level: 6 })
  // Aborted while the part was opened (Blob reads are asynchronous, so a timer can fire there): never called.
  const before = vi.fn(inflate)
  const c1 = new AbortController()
  const r1 = await open(files, { inflateRaw: before, signal: c1.signal })
  c1.abort(reason)
  await expect(readEntryBytes(r1.z, entry(r1.z, 'a.xml'), r1.ctx)).rejects.toBe(reason)
  expect(before).not.toHaveBeenCalled()
  // Aborted during the call: nothing is handed on, not even for an empty part.
  for (const name of ['a.xml', 'empty.xml']) {
    const c2 = new AbortController()
    const r2 = await open(files, {
      inflateRaw: (c: Uint8Array, size: number) => {
        c2.abort(reason)
        return inflate(c, size)
      },
      signal: c2.signal,
    })
    const gen = inflateEntry(r2.z, entry(r2.z, name), r2.ctx)
    await expect(gen.next()).rejects.toBe(reason)
  }
})
it('passes inflateRaw exceptions through unchanged', async () => {
  const boom = new Error('x')
  const { z, ctx } = await open(zip({ 'a.xml': '<a/>' }, { level: 6 }), {
    inflateRaw: () => {
      throw boom
    },
  })
  await expect(readEntryBytes(z, entry(z, 'a.xml'), ctx)).rejects.toBe(boom)
})
it('aborts mid-stream with signal.reason itself', async () => {
  const c = new AbortController()
  const reason = new Error('cancelled')
  const { z, ctx } = await open(zip({ 'a.xml': new Uint8Array(16 * 1024 * 1024) }, { level: 6 }), {
    signal: c.signal,
  })
  const gen = inflateEntry(z, entry(z, 'a.xml'), ctx)
  await gen.next()
  setTimeout(() => c.abort(reason), 0)
  await expect(
    (async () => {
      for await (const _ of gen) {
        /* drain */
      }
    })(),
  ).rejects.toBe(reason)
})
it('ignores bytes after the end of the deflate stream on every runtime', async () => {
  const { z, ctx } = await open(
    rawZip([
      { name: 'a', method: 8, data: new TextEncoder().encode('hello'), trailingCompressed: new Uint8Array([1, 2, 3]) },
    ]),
  )
  expect(text(await readEntryBytes(z, entry(z, 'a'), ctx))).toBe('hello')
})
it('turns invalid or truncated deflate data into a DocError, never a raw stream error', async () => {
  // A data error: CORRUPT with part and no format, so a secondary part is skipped rather than failing the document.
  const expectCorruptPart = (err: unknown, part: string) => {
    expect(err).toBeInstanceOf(DocError)
    expect(err).toMatchObject({ code: 'CORRUPT', part })
    expect(err).not.toHaveProperty('format')
  }
  // 0xff starts a block of the reserved type 3, so the stream fails at once.
  const junk = await open(
    rawZip([
      { name: 'g', method: 8, data: new Uint8Array(5), rawCompressed: new Uint8Array([0xff, 0xff, 0xff, 0xff]) },
    ]),
  )
  expectCorruptPart(await readEntryBytes(junk.z, entry(junk.z, 'g'), junk.ctx).catch((e: unknown) => e), 'g')
  // The first half of a valid stream: every slice is accepted and the stream only fails when it is closed.
  // 200 KB of varied XML, so the stream is made of Huffman-coded blocks and is cut inside one.
  const xml = Array.from({ length: 20_000 }, (_, i) => `<p n="${(i * 7919) % 10007}"/>`).join('')
  const content = new TextEncoder().encode(xml).subarray(0, 200_000)
  const deflated = deflateSync(content)
  const truncated = await open(
    rawZip([{ name: 't', method: 8, data: content, rawCompressed: deflated.subarray(0, deflated.length >> 1) }]),
  )
  expectCorruptPart(
    await readEntryBytes(truncated.z, entry(truncated.z, 't'), truncated.ctx).catch((e: unknown) => e),
    't',
  )
})
it('reports an aborted signal rather than the stream error of corrupt data', async () => {
  const c = new AbortController()
  const reason = new Error('cancelled')
  const { z, ctx } = await open(
    rawZip([
      { name: 'g', method: 8, data: new Uint8Array(5), rawCompressed: new Uint8Array([0xff, 0xff, 0xff, 0xff]) },
    ]),
    { signal: c.signal },
  )
  c.abort(reason)
  // The stream fails before any chunk, so no tick() runs: only the stream-error rule can report the abort.
  await expect(readEntryBytes(z, entry(z, 'g'), ctx)).rejects.toBe(reason)
})
it('stops quietly when a consumer that waits between chunks stops early (Node 22)', async () => {
  // Node 22's DecompressionStream throws an uncatchable ERR_INVALID_STATE when it is cancelled while a resume of its
  // paused zlib stream is pending (nodejs/node#64529). A timer between reads fills the queue, so the next read
  // schedules that resume, and the consumer then stops on the chunk it got.
  const seen: unknown[] = []
  const onUncaught = (e: unknown) => seen.push(e)
  process.on('uncaughtExceptionMonitor', onUncaught)
  try {
    const { z, ctx } = await open(zip({ 'a.xml': new Uint8Array(4 * 1024 * 1024) }, { level: 6 }))
    for (let i = 0; i < 20; i++) {
      let n = 0
      for await (const _ of inflateEntry(z, entry(z, 'a.xml'), ctx)) {
        if (++n > 1 + (i % 3)) break
        await new Promise((r) => setTimeout(r, 1))
      }
    }
    await new Promise((r) => setTimeout(r, 20))
    expect(seen).toEqual([])
  } finally {
    process.off('uncaughtExceptionMonitor', onUncaught)
  }
})
it('stops early under fake timers installed after loading', async () => {
  const { z, ctx } = await open(zip({ 'a.xml': new Uint8Array(4 * 1024 * 1024) }, { level: 6 }))
  vi.useFakeTimers()
  try {
    for await (const _ of inflateEntry(z, entry(z, 'a.xml'), ctx)) break
  } finally {
    vi.useRealTimers()
  }
}, 2000)
it('never leaves an unhandled rejection behind', async () => {
  const seen: unknown[] = []
  const onUnhandled = (e: unknown) => seen.push(e)
  process.on('unhandledRejection', onUnhandled)
  try {
    const bomb = await open(zip({ b: new Uint8Array(8 * 1024 * 1024) }, { level: 6 }), {
      limits: { maxEntryBytes: 1 << 20 },
    })
    await readEntryBytes(bomb.z, entry(bomb.z, 'b'), bomb.ctx).catch(() => {})
    const big = await open(rawZip([{ name: 'a', data: new Uint8Array(100), method: 8, declaredSize: 10 }]))
    await readEntryBytes(big.z, entry(big.z, 'a'), big.ctx).catch(() => {})
    const junk = await open(
      rawZip([
        {
          name: 'g',
          method: 8,
          data: new Uint8Array(0),
          rawCompressed: new Uint8Array([0xff, 0xff, 0xff, 0xff]),
          declaredSize: 5,
        },
      ]),
    )
    await readEntryBytes(junk.z, entry(junk.z, 'g'), junk.ctx).catch(() => {})
    await new Promise((r) => setTimeout(r, 50))
    expect(seen).toEqual([])
  } finally {
    process.off('unhandledRejection', onUnhandled)
  }
})
it('rejects a part whose data does not match its CRC-32, stored or deflated: a data error, not a structural one (CEK-17)', async () => {
  for (const method of [0, 8]) {
    const bad = rawZip([{ name: 'a.xml', data: new TextEncoder().encode('<a>metin</a>'), method, crc: 0xdeadbeef }])
    const { z, ctx } = await open(bad)
    const err = await readEntryBytes(z, entry(z, 'a.xml'), ctx).catch((e: unknown) => e)
    expect(err).toMatchObject({
      code: 'CORRUPT',
      message: 'The data of part "a.xml" does not match its CRC-32',
      part: 'a.xml',
    })
    expect(err).not.toHaveProperty('format')
  }
  // Sound entries pass: an empty one, a large deflated one, and one read through inflateRaw.
  const sound = rawZip([
    { name: 'e', data: new Uint8Array(0) },
    { name: 'b', data: new Uint8Array(200_000).fill(7), method: 8 },
  ])
  const { z, ctx } = await open(sound)
  expect((await readEntryBytes(z, entry(z, 'e'), ctx)).length).toBe(0)
  expect((await readEntryBytes(z, entry(z, 'b'), ctx)).length).toBe(200_000)
  const hooked = await open(sound, { inflateRaw: (c: Uint8Array) => inflateSync(c) })
  expect((await readEntryBytes(hooked.z, entry(hooked.z, 'b'), hooked.ctx)).length).toBe(200_000)
})
