import { Writable } from 'node:stream'
import { type CliIo, runCli } from '../../../src/cli/run.ts'
import { nodeStdout, type StdoutProcess } from '../../../src/cli/stdout.ts'
import { type ExtractResult, extract } from '../../../src/index.ts'
import { buildPptx, shape } from '../../helpers/pptx.ts'

// A stdout that cannot be written: its file descriptor is read-only (EBADF), the disk is full (ENOSPC) or a pipe's
// reader is gone (EPIPE). The first failed write ends the output: runCli writes, and serializes, nothing more, and the
// bin reports the failure once (EPIPE quietly), as the reviewer's stdout-error-flood.sh probe checks on the built bin.

vi.mock('../../../src/index.ts', async (importOriginal) => {
  const actual = await importOriginal<typeof import('../../../src/index.ts')>()
  return { ...actual, extract: vi.fn(actual.extract) }
})

type WriteCallback = (error?: Error | null) => void

/** A Node system error, as a failed write gives it. */
const systemError = (code: string): NodeJS.ErrnoException =>
  Object.assign(new Error(`${code}: cannot write, write`), { code })

/**
 * A stdout whose every write fails with `code`, at once (`later` false) or a macrotask later, as a pipe's queued write
 * does. Like process.stdout, an error never leaves it destroyed when `undestroys` is true: Node gives the stdio
 * streams a _destroy that undoes the destroy (dummyDestroy), so the next write fails again and emits another 'error'.
 * With `undestroys` false it is a plain Writable, destroyed by its first error for good.
 */
class FailingStdout extends Writable {
  /** The writes that reached the file descriptor. */
  attempts = 0
  readonly #error: NodeJS.ErrnoException
  readonly #later: boolean
  readonly #undestroys: boolean

  constructor(code: string, { later = false, undestroys = true } = {}) {
    super()
    this.#error = systemError(code)
    this.#later = later
    this.#undestroys = undestroys
  }

  override _write(_chunk: unknown, _encoding: BufferEncoding, callback: WriteCallback): void {
    this.attempts++
    if (this.#later) setImmediate(() => callback(this.#error))
    else callback(this.#error)
  }

  override _destroy(error: Error | null, callback: WriteCallback): void {
    callback(error)
    if (this.#undestroys) (this as unknown as { _undestroy(): void })._undestroy()
  }
}

/** The process nodeStdout sees, its stderr kept as lines; also the stderr runCli writes its own lines to. */
function fakeProcess(stdout: Writable): StdoutProcess & { lines: string[] } {
  const lines: string[] = []
  return { stdout, stderr: { write: (s: string) => lines.push(s) }, exitCode: undefined, lines }
}

/** A deck of one slide: a title and `n` one-line paragraphs, so --json makes over `n` writes. */
const manyBlocks = (n: number) =>
  buildPptx({ slides: [{ shapes: shape.title('Title') + shape.textBox(Array.from({ length: n }, () => 'x')) }] })

/**
 * runCli as the bin runs it, on `stream` as stdout: its exit code is the one a failed write set, else runCli's.
 * `calls` counts runCli's stdout writes, `callsAtFailure` those made when the stream emitted its first 'error'.
 */
async function runBin(argv: string[], stream: Writable, file: Uint8Array) {
  const proc = fakeProcess(stream)
  const stdout = nodeStdout(proc)
  let calls = 0
  let callsAtFailure: number | undefined
  stream.on('error', () => {
    callsAtFailure ??= calls
  })
  const io: CliIo = {
    stdout: (s) => {
      calls++
      return stdout(s)
    },
    stderr: (s) => {
      proc.stderr.write(s)
    },
    readFile: async () => file,
    readStdin: async () => file,
    readVersion: async () => '0.0.0',
  }
  const code = await runCli(argv, io)
  return { exit: proc.exitCode ?? code, code, lines: proc.lines, calls, callsAtFailure }
}

it.each(['EBADF', 'ENOSPC'])(
  '--json on a stdout failing with %s: one error line, exit 2, no write after it',
  async (code) => {
    const stream = new FailingStdout(code)
    const run = await runBin(['a.pptx', '--json'], stream, manyBlocks(3000))
    expect(run.lines).toEqual([`error: cannot write the output: ${code}: cannot write, write\n`])
    expect(run.exit).toBe(2)
    expect(run.calls).toBe(1)
    expect(stream.attempts).toBe(1)
  },
)

it('--json on a closed pipe (EPIPE): nothing on stderr, the exit code of the result, no write after it', async () => {
  const stream = new FailingStdout('EPIPE')
  const run = await runBin(['a.pptx', '--json'], stream, manyBlocks(3000))
  expect(run.lines).toEqual([])
  expect(run.exit).toBe(0)
  expect(run.calls).toBe(1)
  expect(stream.attempts).toBe(1)
})

it('a write that fails after more output was queued behind it, as on a pipe, still ends the output there', async () => {
  for (const code of ['ENOSPC', 'EPIPE']) {
    const stream = new FailingStdout(code, { later: true })
    const run = await runBin(['a.pptx', '--json'], stream, manyBlocks(3000))
    expect(run.lines, code).toEqual(
      code === 'EPIPE' ? [] : [`error: cannot write the output: ${code}: cannot write, write\n`],
    )
    expect(run.exit, code).toBe(code === 'EPIPE' ? 0 : 2)
    expect(stream.attempts, code).toBe(1)
    // The writes made before the failure was known are queued behind the failed one; none follow it.
    expect(run.callsAtFailure, code).toBeGreaterThan(0)
    expect(run.calls, code).toBe(run.callsAtFailure)
  }
})

it('a stdout that stays destroyed after its first failure also ends the output there', async () => {
  const stream = new FailingStdout('EBADF', { undestroys: false })
  const run = await runBin(['a.pptx', '--json'], stream, manyBlocks(3000))
  expect(run.lines).toEqual(['error: cannot write the output: EBADF: cannot write, write\n'])
  expect(run.exit).toBe(2)
  expect(run.calls).toBe(1)
})

it('only the first of several stdout errors counts: it alone is reported, and stdout takes nothing after it', () => {
  for (const [first, second] of [
    ['ENOSPC', 'EIO'],
    ['EPIPE', 'EIO'],
  ] as const) {
    let attempts = 0
    const stream = new Writable({
      write: (_chunk, _encoding, callback) => {
        attempts++
        callback()
      },
    })
    const proc = fakeProcess(stream)
    const stdout = nodeStdout(proc)
    expect(stdout('a'), first).toBe(true)
    stream.emit('error', systemError(first))
    stream.emit('error', systemError(second))
    expect(proc.lines, first).toEqual(
      first === 'EPIPE' ? [] : [`error: cannot write the output: ${first}: cannot write, write\n`],
    )
    expect(proc.exitCode, first).toBe(first === 'EPIPE' ? undefined : 2)
    expect(stdout('b'), first).toBe(false)
    expect(attempts, first).toBe(1)
  }
})

it('text mode, --help and --version on a failing stdout: one error line and exit 2; warnings still go to stderr', async () => {
  const deck = buildPptx({ slides: [{ shapes: shape.title('A'), notes: '<broken' }] })
  const text = await runBin(['a.pptx'], new FailingStdout('EBADF'), deck)
  expect(text.lines).toHaveLength(2)
  expect(text.lines[0]).toBe('error: cannot write the output: EBADF: cannot write, write\n')
  expect(text.lines[1]).toMatch(/^warning: PART_SKIPPED /)
  expect(text.exit).toBe(2)
  for (const argv of [['--help'], ['--version']]) {
    const run = await runBin(argv, new FailingStdout('EBADF'), deck)
    expect(run.lines, argv[0]).toEqual(['error: cannot write the output: EBADF: cannot write, write\n'])
    expect(run.exit, argv[0]).toBe(2)
  }
})

it.each([
  ['false', () => false as const],
  ['a promise settling to false', () => Promise.resolve(false as const)],
])('once stdout returns %s, --json neither writes nor serializes another block', async (_, failed) => {
  // A result of 1000 blocks that count their own serializations.
  const result = await extract(manyBlocks(1))
  if (result.status !== 'ok') throw new Error(`the deck gives ${result.status}`)
  const block = result.blocks[1]
  if (block === undefined) throw new Error('the deck gives fewer than two blocks')
  let serialized = 0
  const counted = Array.from({ length: 1000 }, () => ({
    ...block,
    toJSON: () => {
      serialized++
      return block
    },
  }))
  vi.mocked(extract).mockResolvedValueOnce({ ...result, blocks: counted } satisfies ExtractResult)
  const writes: string[] = []
  const io: CliIo = {
    // stdout fails on the write of the first block.
    stdout: (s) => {
      writes.push(s)
      return s.includes('"kind"') ? failed() : undefined
    },
    stderr: () => {},
    readFile: async () => new Uint8Array(),
    readStdin: async () => new Uint8Array(),
    readVersion: async () => '0.0.0',
  }
  expect(await runCli(['a.pptx', '--json'], io)).toBe(0)
  expect(serialized).toBe(1)
  expect(writes.at(-1)).toContain('"kind"')
  expect(writes.filter((w) => w.includes('"kind"'))).toHaveLength(1)
})
