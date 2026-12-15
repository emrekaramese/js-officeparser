import { Readable } from 'node:stream'
import { runInNewContext } from 'node:vm'
import fc from 'fast-check'
import { InputReadError } from '../../../src/api/errors.ts'
import { assertInput } from '../../../src/api/options.ts'
import { toSource } from '../../../src/io/source.ts'
import { split, streamOf } from '../../helpers/common.ts'

const bytes = (n: number) => Uint8Array.from({ length: n }, (_, i) => i % 251)
/** A stream is cancelled in a setImmediate after the read fails (see cancelQuietly); this one runs after it. */
const cancelled = () => new Promise((r) => setImmediate(r))
it('reads a Uint8Array view honouring byteOffset without copying', async () => {
  const backing = bytes(100)
  const view = backing.subarray(10, 60)
  const s = await toSource(view, 1000)
  expect(s.size).toBe(50)
  expect([...(await s.read(5, 3))]).toEqual([15, 16, 17])
  expect((await s.read(5, 3)).buffer).toBe(backing.buffer)
  expect(backing[10]).toBe(10) // the input is unchanged
})
it('reads ArrayBuffer and Blob', async () => {
  expect((await toSource(bytes(8).buffer, 100)).size).toBe(8)
  const blob = new Blob([bytes(5000)])
  const spy = vi.spyOn(blob, 'slice')
  const s = await toSource(blob, 10_000)
  expect([...(await s.read(4096, 2))]).toEqual([4096 % 251, 4097 % 251])
  expect(spy).toHaveBeenCalledWith(4096, 4098) // only the requested range
})
it('buffers a ReadableStream up to the limit', async () => {
  const stream = new Blob([bytes(300)]).stream()
  expect((await toSource(stream, 1000)).size).toBe(300)
  await expect(toSource(new Blob([bytes(300)]).stream(), 299)).rejects.toMatchObject({
    code: 'LIMIT_EXCEEDED',
    limit: 'maxInputBytes',
  })
})
it('wraps stream failures as InputReadError carrying the original error', async () => {
  const boom = new Error('connection reset')
  const stream = new ReadableStream({
    pull(c) {
      c.error(boom)
    },
  })
  await expect(toSource(stream, 1000)).rejects.toSatisfy(
    (e: unknown) => e instanceof InputReadError && e.original === boom,
  )
})
it('rejects reads outside the input', async () => {
  const s = await toSource(bytes(10), 100)
  await expect(s.read(8, 5)).rejects.toMatchObject({ code: 'CORRUPT' })
})
it('rejects Blob over maxInputBytes before reading', async () => {
  await expect(toSource(new Blob([bytes(11)]), 10)).rejects.toMatchObject({ limit: 'maxInputBytes' })
})

it('accepts and reads byte inputs from another realm', async () => {
  const foreign = runInNewContext('new Uint8Array([1, 2, 3])')
  expect(foreign instanceof Uint8Array).toBe(false)
  expect(() => assertInput(foreign)).not.toThrow()
  const s = await toSource(foreign, 10)
  expect(s.size).toBe(3)
  expect([...(await s.read(0, 3))]).toEqual([1, 2, 3])
  const foreignBuffer = runInNewContext('new Uint8Array([4, 5]).buffer')
  expect(() => assertInput(foreignBuffer)).not.toThrow()
  expect([...(await (await toSource(foreignBuffer, 10)).read(0, 2))]).toEqual([4, 5])
})

it('reads a Node Buffer as a plain Uint8Array view of the same memory', async () => {
  const buf = Buffer.from(bytes(20))
  const part = await (await toSource(buf, 100)).read(2, 4)
  expect(Buffer.isBuffer(part)).toBe(false)
  expect(part.buffer).toBe(buf.buffer)
  expect([...part]).toEqual([2, 3, 4, 5])
})

it('reads an ArrayBuffer in place', async () => {
  const ab = bytes(8).buffer
  const part = await (await toSource(ab, 100)).read(6, 2)
  expect(part.buffer).toBe(ab)
  expect([...part]).toEqual([6, 7])
})

it('copies a Uint8Array over a SharedArrayBuffer once, after the size check', async () => {
  const shared = new Uint8Array(new SharedArrayBuffer(20))
  shared.set(bytes(20))
  const view = shared.subarray(5, 15)
  const s = await toSource(view, 10)
  const part = await s.read(0, 10)
  // Memory of its own, not shared: DecompressionStream and TextDecoder reject views of shared memory.
  expect(Object.prototype.toString.call(part.buffer)).toBe('[object ArrayBuffer]')
  expect([...part]).toEqual([5, 6, 7, 8, 9, 10, 11, 12, 13, 14])
  shared[5] = 99 // a later change of the shared memory is not seen
  expect([...(await s.read(0, 1))]).toEqual([5])
  expect((await s.read(0, 1)).buffer).toBe(part.buffer) // copied once, not per read
  await expect(toSource(view, 9)).rejects.toMatchObject({ code: 'LIMIT_EXCEEDED', limit: 'maxInputBytes' })
})

const kinds: [string, (n: number) => Parameters<typeof toSource>[0]][] = [
  ['Uint8Array', (n) => bytes(n)],
  ['ArrayBuffer', (n) => bytes(n).buffer],
  ['Blob', (n) => new Blob([bytes(n)])],
  ['ReadableStream', (n) => new Blob([bytes(n)]).stream()],
]

it.each(kinds)('%s: accepts exactly maxInputBytes and rejects one byte more', async (_, make) => {
  expect((await toSource(make(64), 64)).size).toBe(64)
  const err = await toSource(make(65), 64).catch((e: unknown) => e)
  expect(err).toMatchObject({ name: 'DocError', code: 'LIMIT_EXCEEDED', limit: 'maxInputBytes', format: 'unknown' })
})

it.each(kinds)('%s: rejects reads outside the input as CORRUPT', async (_, make) => {
  const s = await toSource(make(10), 100)
  for (const [offset, length] of [
    [8, 3],
    [-1, 2],
    [0, -1],
    [11, 0],
    [Number.NaN, 1],
  ] as const)
    await expect(s.read(offset, length)).rejects.toMatchObject({ code: 'CORRUPT', format: 'unknown' })
  expect([...(await s.read(10, 0))]).toEqual([])
  expect([...(await s.read(7, 3))]).toEqual([7, 8, 9])
})

it('checks the Blob size before reading any of it', async () => {
  const blob = new Blob([bytes(11)])
  const slice = vi.spyOn(blob, 'slice')
  const arrayBuffer = vi.spyOn(blob, 'arrayBuffer')
  await expect(toSource(blob, 10)).rejects.toMatchObject({ code: 'LIMIT_EXCEEDED' })
  expect(slice).not.toHaveBeenCalled()
  expect(arrayBuffer).not.toHaveBeenCalled()
})

it('wraps Blob read failures as InputReadError carrying the original error', async () => {
  const boom = new Error('NotReadableError')
  const blob = new Blob([bytes(10)])
  vi.spyOn(blob, 'slice').mockReturnValue({ arrayBuffer: () => Promise.reject(boom) } as unknown as Blob)
  const s = await toSource(blob, 100)
  await expect(s.read(0, 4)).rejects.toSatisfy((e: unknown) => e instanceof InputReadError && e.original === boom)
})

it('rejects a Blob-like whose slice returns the wrong number of bytes', async () => {
  const short = {
    size: 10,
    slice: () => ({ arrayBuffer: async () => new ArrayBuffer(2) }),
    arrayBuffer: async () => new ArrayBuffer(10),
  } as unknown as Blob
  const s = await toSource(short, 100)
  await expect(s.read(0, 4)).rejects.toBeInstanceOf(InputReadError)
})

it('cancels the stream when it exceeds maxInputBytes', async () => {
  const cancel = vi.fn()
  const stream = new ReadableStream<Uint8Array>({
    pull(c) {
      c.enqueue(bytes(100))
    },
    cancel,
  })
  await expect(toSource(stream, 250)).rejects.toMatchObject({ code: 'LIMIT_EXCEEDED', limit: 'maxInputBytes' })
  expect(cancel).not.toHaveBeenCalled()
  await cancelled()
  expect(cancel).toHaveBeenCalledOnce()
})

it('cancels a Node stream quietly when it exceeds maxInputBytes (Node 22)', async () => {
  // Node 22's Readable.toWeb() stream throws an uncatchable ERR_INVALID_STATE when it is cancelled while a resume of
  // the paused Node stream is pending (nodejs/node#64529); a stream that buffered before it is read gets there.
  const seen: unknown[] = []
  const onUncaught = (e: unknown) => seen.push(e)
  process.on('uncaughtExceptionMonitor', onUncaught)
  try {
    const chunk = bytes(16 * 1024)
    for (let i = 0; i < 20; i++) {
      const node = new Readable({ read() {} })
      for (let k = 0; k < 64; k++) node.push(chunk)
      const web = Readable.toWeb(node) as ReadableStream<Uint8Array>
      await new Promise((r) => setTimeout(r, 1))
      await expect(toSource(web, 200_000 + i * 16_384)).rejects.toMatchObject({ code: 'LIMIT_EXCEEDED' })
      await cancelled()
      expect(node.destroyed).toBe(true) // still cancelled, only later
    }
    await new Promise((r) => setTimeout(r, 20))
    expect(seen).toEqual([])
  } finally {
    process.off('uncaughtExceptionMonitor', onUncaught)
  }
})

it('reports a stream chunk that is not a Uint8Array as an InputReadError with a TypeError', async () => {
  const cancel = vi.fn()
  const stream = new ReadableStream({
    start(c) {
      c.enqueue('text')
    },
    cancel,
  })
  const err = await toSource(stream as ReadableStream<Uint8Array>, 100).catch((e: unknown) => e)
  expect(err).toBeInstanceOf(InputReadError)
  expect((err as InputReadError).original).toBeInstanceOf(TypeError)
  await cancelled()
  expect(cancel).toHaveBeenCalledOnce()
})

it('reports a locked stream as an InputReadError', async () => {
  const stream = new Blob([bytes(4)]).stream()
  stream.getReader()
  const err = await toSource(stream, 100).catch((e: unknown) => e)
  expect(err).toBeInstanceOf(InputReadError)
  expect((err as InputReadError).original).toBeInstanceOf(TypeError)
})

it.each(kinds)('%s: rejects with signal.reason at once when the signal is already aborted', async (_, make) => {
  const reason = new Error('stop')
  const input = make(10)
  // The input is also over the limit: the abort is checked first.
  await expect(toSource(input, 5, AbortSignal.abort(reason))).rejects.toBe(reason)
  if (input instanceof ReadableStream) expect(input.locked).toBe(false) // never touched
})

it('stops buffering a stream when the signal aborts between chunks', async () => {
  const controller = new AbortController()
  const reason = new Error('stop')
  const cancel = vi.fn()
  let pulls = 0
  const stream = new ReadableStream<Uint8Array>({
    pull(c) {
      c.enqueue(bytes(10))
      if (++pulls === 3) controller.abort(reason)
    },
    cancel,
  })
  await expect(toSource(stream, 1000, controller.signal)).rejects.toBe(reason)
  await cancelled()
  expect(cancel).toHaveBeenCalledOnce()
})

it('stops waiting on a stalled stream when the signal aborts', async () => {
  const controller = new AbortController()
  const reason = new Error('timeout')
  const cancel = vi.fn()
  const stalled = new ReadableStream<Uint8Array>({ cancel })
  const pending = toSource(stalled, 1000, controller.signal)
  controller.abort(reason)
  await expect(pending).rejects.toBe(reason)
  expect(cancel).toHaveBeenCalledWith(reason)
})

it('concatenates stream chunks in order', async () => {
  const chunks = [bytes(3), Uint8Array.of(200, 201), new Uint8Array(0), bytes(2)]
  const stream = new ReadableStream<Uint8Array>({
    pull(c) {
      const next = chunks.shift()
      if (next === undefined) c.close()
      else c.enqueue(next)
    },
  })
  const s = await toSource(stream, 100)
  expect([...(await s.read(0, s.size))]).toEqual([0, 1, 2, 200, 201, 0, 1])
})

it('reads the same bytes whatever the chunking (D03)', async () => {
  await fc.assert(
    fc.asyncProperty(
      fc.uint8Array({ maxLength: 300_000 }),
      fc.array(fc.integer({ min: 1, max: 100_000 })),
      fc.nat(),
      fc.nat(),
      async (bytes, lengths, a, b) => {
        const src = await toSource(streamOf(split(bytes, lengths)), 1e9)
        const off = bytes.length === 0 ? 0 : a % bytes.length
        const len = b % (bytes.length - off + 1)
        expect(src.size).toBe(bytes.length)
        expect(await src.read(off, len)).toEqual(bytes.subarray(off, off + len))
      },
    ),
    { numRuns: 200 },
  )
})
it('keeps large chunks as they are: a read inside one shares its memory, one across them is a copy', async () => {
  const big = [new Uint8Array(256 * 1024).fill(1), new Uint8Array(256 * 1024).fill(2)]
  const src = await toSource(streamOf(big), 1e9)
  expect((await src.read(10, 100)).buffer).toBe(big[0]?.buffer)
  expect((await src.read(256 * 1024 + 5, 10)).buffer).toBe(big[1]?.buffer)
  expect([...(await src.read(256 * 1024 - 2, 4))]).toEqual([1, 1, 2, 2])
})
it('copies small chunks, chunks of shared memory and small views of large buffers into its own slabs', async () => {
  const small = Array.from({ length: 100 }, (_, i) => Uint8Array.of(i))
  const shared = new Uint8Array(new SharedArrayBuffer(128 * 1024))
  const parent = new Uint8Array(1024 * 1024)
  const view = parent.subarray(0, 100 * 1024) // ≥ 64 KiB, but its buffer is more than twice its length
  const src = await toSource(streamOf([...small, shared, view]), 1e9)
  // The 100 one-byte chunks share one slab, so two reads inside them share its memory. Kept as they came, each read
  // would cross 50 chunks and be a fresh copy.
  expect((await src.read(0, 50)).buffer).toBe((await src.read(50, 50)).buffer)
  expect((await src.read(100, 10)).buffer).not.toBe(shared.buffer)
  expect((await src.read(100 + 128 * 1024, 10)).buffer).not.toBe(parent.buffer)
})
