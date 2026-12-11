import { readBounded } from '../../../src/cli/read-bounded.ts'
import { type CliIo, runCli } from '../../../src/cli/run.ts'
import { DEFAULT_LIMITS } from '../../../src/index.ts'
import { buildPptx, shape } from '../../helpers/pptx.ts'

const deck = buildPptx({ slides: [{ shapes: shape.title('Merhaba') }] })

/** `bytes` cut into chunks whose sizes repeat `sizes` (a 0 is an empty chunk). */
async function* split(bytes: Uint8Array, sizes: readonly number[]): AsyncGenerator<Uint8Array> {
  let offset = 0
  for (let i = 0; offset < bytes.length; i++) {
    const n = sizes[i % sizes.length] ?? 1
    yield bytes.subarray(offset, offset + n)
    offset += n
  }
}

/** Chunk patterns: single bytes, uneven sizes with empty chunks, one chunk, and a chunk larger than the input. */
const PATTERNS: readonly (readonly number[])[] = [[1], [3, 0, 5], [7], [1000], [deck.length], [deck.length + 9]]

/** runCli over `deck` read through readBounded, as src/cli.ts does: the read bound equals maxInputBytes. */
async function cli(maxInputBytes: number, sizes: readonly number[]) {
  const out = { stdout: '', stderr: '' }
  const io: CliIo = {
    stdout: (s) => {
      out.stdout += s
    },
    stderr: (s) => {
      out.stderr += s
    },
    readFile: () => readBounded(split(deck, sizes), maxInputBytes),
    readStdin: () => readBounded(split(deck, sizes), maxInputBytes),
    readVersion: async () => '0.0.0',
  }
  const code = await runCli(['a.pptx'], io, { limits: { maxInputBytes } })
  return { code, out }
}

it('reads an input exactly at the limit whole, and the command reads it', async () => {
  for (const sizes of PATTERNS) {
    expect(await readBounded(split(deck, sizes), deck.length), JSON.stringify(sizes)).toEqual(deck)
    expect(await cli(deck.length, sizes)).toEqual({ code: 0, out: { stdout: 'Merhaba\n', stderr: '' } })
  }
})

it('an input one byte over the limit is LIMIT_EXCEEDED, exit 1', async () => {
  const limit = deck.length - 1
  for (const sizes of PATTERNS) {
    const bytes = await readBounded(split(deck, sizes), limit)
    expect(bytes.length, JSON.stringify(sizes)).toBeGreaterThan(limit)
    expect(await cli(limit, sizes)).toEqual({
      code: 1,
      out: { stdout: '', stderr: `error: LIMIT_EXCEEDED: The input is larger than maxInputBytes (${limit} bytes)\n` },
    })
  }
})

it('stops an endless iterable one chunk past the limit and closes it', async () => {
  for (const [limit, pulls] of [
    [0, 1],
    [25, 3],
    [29, 3],
    [30, 4],
  ] as const) {
    let pulled = 0
    let closed = false
    const endless = async function* (): AsyncGenerator<Uint8Array> {
      try {
        for (;;) {
          pulled++
          yield new Uint8Array(10).fill(pulled)
        }
      } finally {
        closed = true
      }
    }
    const bytes = await readBounded(endless(), limit)
    expect({ pulled, closed, length: bytes.length }, `limit ${limit}`).toEqual({
      pulled: pulls,
      closed: true,
      length: pulls * 10,
    })
    expect(bytes[bytes.length - 1]).toBe(pulls)
  }
})

it('the default bound is DEFAULT_LIMITS.maxInputBytes', async () => {
  const MiB = 1024 * 1024
  const chunk = new Uint8Array(MiB)
  let pulled = 0
  const endless = async function* (): AsyncGenerator<Uint8Array> {
    for (;;) {
      pulled++
      yield chunk
    }
  }
  const bytes = await readBounded(endless())
  expect(DEFAULT_LIMITS.maxInputBytes % MiB).toBe(0)
  expect(pulled).toBe(DEFAULT_LIMITS.maxInputBytes / MiB + 1)
  expect(bytes.length).toBe(DEFAULT_LIMITS.maxInputBytes + MiB)
})

it('chunk boundaries do not change the result', async () => {
  for (const limit of [deck.length + 100, deck.length, deck.length - 1, 10]) {
    const results = await Promise.all(PATTERNS.map((sizes) => readBounded(split(deck, sizes), limit)))
    const commands = await Promise.all(PATTERNS.map((sizes) => cli(limit, sizes)))
    for (const [i, bytes] of results.entries()) {
      const label = `limit ${limit}, chunks ${JSON.stringify(PATTERNS[i])}`
      // Within the limit the input comes back whole; past it, a prefix longer than the limit.
      if (limit >= deck.length) expect(bytes, label).toEqual(deck)
      else {
        expect(bytes.length, label).toBeGreaterThan(limit)
        expect(bytes, label).toEqual(deck.subarray(0, bytes.length))
      }
      expect(commands[i], label).toEqual(commands[0])
    }
  }
})
