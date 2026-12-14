import { GCProfiler } from 'node:v8'
import { runCli } from '../../../src/cli/run.ts'
import { type ExtractResult, extract } from '../../../src/index.ts'
import { MiB, retainedBytes } from '../../helpers/heap.ts'
import { buildPptx, shape } from '../../helpers/pptx.ts'

// --json on a result whose JSON is longer than the longest string V8 can hold (2^29 - 24 characters). A 100 kB deck
// inside every default limit gives such a result: a million one-character paragraphs under a title of 200 quotes,
// each block repeating the escaped title in its path. Building the result for real takes many seconds, so extract
// returns one made from the blocks of a small deck, each repeated.
vi.mock('../../../src/index.ts', async (importOriginal) => {
  const actual = await importOriginal<typeof import('../../../src/index.ts')>()
  return { ...actual, extract: vi.fn(actual.extract) }
})

/** V8's maximum string length on 64-bit platforms. */
const MAX_STRING_LENGTH = 2 ** 29 - 24

/** The result of the deck described above, its paragraph repeated to `blocks` blocks in all. */
async function hugeResult(blocks: number): Promise<ExtractResult> {
  const deck = buildPptx({ slides: [{ shapes: shape.title('"'.repeat(200)) + shape.textBox(['x']) }] })
  const result = await extract(deck)
  if (result.status !== 'ok') throw new Error(`the deck gives ${result.status}`)
  const [heading, paragraph] = result.blocks
  if (heading === undefined || paragraph === undefined) throw new Error('the deck gives fewer than two blocks')
  return { ...result, blocks: [heading, ...new Array(blocks - 1).fill(paragraph)] }
}

it('--json streams a result whose JSON no string can hold, in bounded memory, as valid JSON', {
  timeout: 60_000,
}, async () => {
  const result = await hugeResult(1_000_000)
  vi.mocked(extract).mockResolvedValueOnce(result)
  // The output is run-length encoded, so the test holds only the distinct consecutive writes.
  const runs: Array<{ write: string; count: number }> = []
  let length = 0
  let writes = 0
  const io = {
    stdout: (s: string) => {
      writes++
      length += s.length
      const last = runs.at(-1)
      if (last?.write === s) last.count++
      else runs.push({ write: s, count: 1 })
      // Now and then stdout is backed up and drains a macrotask later.
      return writes % 1000 === 0 ? new Promise<void>((resolve) => setImmediate(resolve)) : undefined
    },
    stderr: () => {},
    readFile: async () => new Uint8Array(),
    readStdin: async () => new Uint8Array(),
    readVersion: async () => '0.0.0',
  }

  retainedBytes()
  const base = process.memoryUsage().heapUsed
  const profiler = new GCProfiler()
  profiler.start()
  const code = await runCli(['a.pptx', '--json'], io)
  retainedBytes()
  let peak = base
  for (const { afterGC } of profiler.stop().statistics) peak = Math.max(peak, afterGC.heapStatistics.usedHeapSize)

  expect(code).toBe(0)
  expect(length).toBeGreaterThan(MAX_STRING_LENGTH)
  expect(writes).toBeGreaterThan(1_000_000)
  // The whole JSON as one string would take over 0.5 GiB; streamed, about one block is held at a time.
  expect(peak - base).toBeLessThan(16 * MiB)
  // The same output with the repeated paragraph written twice instead of 999,999 times parses to the result with
  // the heading and two paragraphs: the pieces fit together.
  const repeated = runs.filter((r) => r.count > 1)
  expect(repeated.map((r) => r.count)).toEqual([999_999])
  const shortened = runs.map((r) => r.write.repeat(Math.min(r.count, 2))).join('')
  expect(JSON.parse(shortened)).toEqual({ ...result, blocks: result.blocks.slice(0, 3) })
})
