// convertFile paths that need a stand-in: a folder that cannot be removed, the clock past the deadline, and an output
// that changes between the lstat and the read. node:fs/promises is mocked here only, so the e2e file stays real.
import { spawnSync } from 'node:child_process'
import { existsSync, readFileSync, type Stats } from 'node:fs'
import { lstat, open, rm } from 'node:fs/promises'
import { join } from 'node:path'
import { type ConvertJob, convertFile, LibreOfficeError } from '../../../src/libreoffice/convert.ts'
import { runSoffice } from '../../../src/libreoffice/process.ts'
import { minimalDocx } from '../../helpers/common.ts'
import { alive, b64, FAKE_SOFFICE, fakeLine, readPids, scratchDir, waitUntil } from '../../helpers/libreoffice.ts'

// Pass-through spies; single calls are replaced per test.
vi.mock('node:fs/promises', async (importOriginal) => {
  const actual = await importOriginal<typeof import('node:fs/promises')>()
  return { ...actual, lstat: vi.fn(actual.lstat), open: vi.fn(actual.open), rm: vi.fn(actual.rm) }
})
vi.mock('../../../src/libreoffice/process.ts', async (importOriginal) => {
  const actual = await importOriginal<typeof import('../../../src/libreoffice/process.ts')>()
  return { ...actual, runSoffice: vi.fn(actual.runSoffice) }
})

/** What a reported regular file of `size` bytes looks like to convertFile's lstat check. */
const regularFile = (size: number) => ({ isFile: () => true, size }) as Stats

/** The error rm gives for a folder still in use; the folder stays, and scratchDir removes it after the test. */
const busy = () => Object.assign(new Error('EBUSY: resource busy or locked'), { code: 'EBUSY' })

describe.skipIf(process.platform === 'win32')('convertFile', () => {
  const job = (tempDir: string, o: Partial<ConvertJob> = {}): ConvertJob => ({
    path: FAKE_SOFFICE,
    to: 'docx',
    inFilters: [undefined],
    extension: undefined,
    tempDir,
    timeoutMs: 20_000,
    maxBytes: 1000,
    signal: undefined,
    ...o,
  })
  beforeEach(() => {
    vi.mocked(rm).mockClear()
  })

  describe('when the folder cannot be removed', () => {
    it('still rejects a failed conversion with its own error', async () => {
      vi.mocked(rm).mockRejectedValueOnce(busy())
      const err = await convertFile(fakeLine('none'), job(scratchDir())).then(
        () => undefined,
        (e: unknown) => e,
      )
      expect([err instanceof LibreOfficeError, (err as LibreOfficeError).kind]).toEqual([true, 'no-output'])
      expect(rm).toHaveBeenCalledTimes(1)
    })
    it('still rejects an abort with signal.reason', async () => {
      vi.mocked(rm).mockRejectedValueOnce(busy())
      const pids = join(scratchDir(), 'pids')
      const c = new AbortController()
      const reason = new Error('stop')
      const pending = convertFile(fakeLine(`hang ${pids}`), job(scratchDir(), { signal: c.signal }))
      await waitUntil(() => existsSync(pids))
      c.abort(reason)
      await expect(pending).rejects.toBe(reason)
      expect(rm).toHaveBeenCalledTimes(1)
      await waitUntil(() => readPids(pids).every((p) => !alive(p)))
    })
    it('rejects a successful conversion with the removal error', async () => {
      const error = busy()
      vi.mocked(rm).mockRejectedValueOnce(error)
      await expect(convertFile(fakeLine(`ok ${b64(minimalDocx())}`), job(scratchDir()))).rejects.toBe(error)
      expect(vi.mocked(rm).mock.calls[0]?.[1]).toEqual({ recursive: true, force: true, maxRetries: 5 })
    })
  })

  it('starts no further input filter once the time is up, and says so with an empty cause', async () => {
    const log = join(scratchDir(), 'filters.log')
    vi.mocked(runSoffice).mockClear()
    const now = Date.now.bind(Date)
    // Once the first soffice has logged its filter, the clock is an hour ahead: the second attempt has no time left.
    const clock = vi.spyOn(Date, 'now').mockImplementation(() => now() + (existsSync(log) ? 3_600_000 : 0))
    try {
      const pending = convertFile(fakeLine(`filter None ${log} AA==`), job(scratchDir(), { inFilters: ['A', 'B'] }))
      const err = await pending.then(
        () => undefined,
        (e: unknown) => e,
      )
      expect([(err as LibreOfficeError).kind, (err as Error).message, (err as Error).cause]).toEqual([
        'timeout',
        'LibreOffice did not finish within 20000 ms; the process tree was killed.',
        '',
      ])
    } finally {
      clock.mockRestore()
    }
    // One run: a second one, given no time, would be killed before it could log its filter, so count the starts too.
    expect([vi.mocked(runSoffice).mock.calls.length, readFileSync(log, 'utf8')]).toEqual([1, 'A\n'])
  })

  describe('when the output changes after the lstat', () => {
    it('does not follow a symbolic link', async () => {
      vi.mocked(lstat).mockResolvedValueOnce(regularFile(10))
      await expect(convertFile(fakeLine('symlink'), job(scratchDir()))).rejects.toThrow(
        'The converted file is not a regular file.',
      )
    })
    it('rejects a file that grew past maxBytes', async () => {
      vi.mocked(lstat).mockResolvedValueOnce(regularFile(10))
      await expect(convertFile(fakeLine('big 1001'), job(scratchDir()))).rejects.toThrow(
        'The converted file is larger than maxBytes (1000 bytes).',
      )
    })
    it('does not wait for a writer on a FIFO', async () => {
      // soffice leaves no file; a FIFO appears in its place just as the lstat looks.
      vi.mocked(lstat).mockImplementationOnce(async (path) => {
        expect(spawnSync('mkfifo', [String(path)]).status).toBe(0)
        return regularFile(10)
      })
      await expect(convertFile(fakeLine('none'), job(scratchDir()))).rejects.toThrow(
        'The converted file is not a regular file.',
      )
    })
    it('returns only the bytes there are when the file is shorter than its size said', async () => {
      const actual = await vi.importActual<typeof import('node:fs/promises')>('node:fs/promises')
      vi.mocked(open).mockImplementationOnce(async (...args: Parameters<typeof open>) => {
        const handle = await actual.open(...args)
        const stat = handle.stat.bind(handle)
        // More than the file holds: the read comes back short.
        handle.stat = (async () => Object.assign(await stat(), { size: 900 })) as typeof handle.stat
        return handle
      })
      const out = await convertFile(fakeLine(`ok ${b64(minimalDocx())}`), job(scratchDir()))
      expect(out).toEqual(minimalDocx())
      expect(out.buffer.byteLength).toBe(out.byteLength)
    })
  })
})
