import { type ChildProcess, spawn } from 'node:child_process'
import { EventEmitter } from 'node:events'
import { existsSync, readdirSync, readFileSync, statSync, writeFileSync } from 'node:fs'
import { join } from 'node:path'
import { killTree, type RunSofficeOptions, runSoffice } from '../../../src/libreoffice/process.ts'
import { alive, FAKE_SOFFICE, fakeLine, readPids, scratchDir, waitUntil } from '../../helpers/libreoffice.ts'

// Passes through to the real spawn; the killTree tests replace single calls to check the taskkill command line.
vi.mock('node:child_process', async (importOriginal) => {
  const actual = await importOriginal<typeof import('node:child_process')>()
  return { ...actual, spawn: vi.fn(actual.spawn) }
})

describe.skipIf(process.platform === 'win32')('runSoffice', () => {
  const env = () => ({ PATH: process.env.PATH ?? '' })
  const run = (dir: string, command: string, o: Partial<RunSofficeOptions> = {}) => {
    const input = join(dir, 'input.bin')
    writeFileSync(input, fakeLine(command))
    return runSoffice({
      path: FAKE_SOFFICE,
      args: [input],
      env: env(),
      cwd: dir,
      timeoutMs: 10_000,
      signal: undefined,
      ...o,
    })
  }
  it('is executable', () => expect(statSync(FAKE_SOFFICE).mode & 0o111).not.toBe(0))
  it('resolves with the exit code and the last 2,048 characters of stderr', async () => {
    const r = await run(scratchDir(), 'exit 7')
    expect(r).toMatchObject({ code: 7, signal: null, timedOut: false })
    expect(r.stderrTail).toHaveLength(2048)
    expect(r.stderrTail.endsWith('TAIL')).toBe(true)
  })
  it('drains megabytes of stdout and stderr without stalling, and keeps only the stderr tail', async () => {
    const r = await run(scratchDir(), 'flood 8388608')
    expect(r).toMatchObject({ code: 0, timedOut: false })
    expect(r.stderrTail).toHaveLength(2048)
  })
  it('kills the whole process group when the time is up', async () => {
    const dir = scratchDir()
    const pids = join(dir, 'pids')
    // 2 s, not less: under a loaded parallel run, node must start and write the pidfile first.
    expect(await run(dir, `hang ${pids}`, { timeoutMs: 2000 })).toMatchObject({ timedOut: true })
    expect(readPids(pids)).toHaveLength(2)
    await waitUntil(() => readPids(pids).every((p) => !alive(p)))
  })
  it('kills the process group on abort and rejects with signal.reason', async () => {
    const dir = scratchDir()
    const pids = join(dir, 'pids')
    const c = new AbortController()
    const reason = new Error('stop')
    const pending = run(dir, `hang ${pids}`, { signal: c.signal })
    await waitUntil(() => existsSync(pids))
    c.abort(reason)
    await expect(pending).rejects.toBe(reason)
    await waitUntil(() => readPids(pids).every((p) => !alive(p)))
  })
  it('never starts a process for an aborted signal', async () => {
    const dir = scratchDir()
    const reason = new Error('before')
    await expect(run(dir, `hang ${join(dir, 'pids')}`, { signal: AbortSignal.abort(reason) })).rejects.toBe(reason)
    await new Promise((r) => setTimeout(r, 300))
    expect(existsSync(join(dir, 'pids'))).toBe(false)
  })
  it('kills a background process the program leaves behind after a clean exit (Review Focus 2)', async () => {
    const dir = scratchDir()
    const pids = join(dir, 'pids')
    expect(await run(dir, `orphan ${pids} AA==`)).toMatchObject({ code: 0, timedOut: false })
    await waitUntil(() => readPids(pids).every((p) => !alive(p)))
  })
  it('does not wait for a leftover process that holds the pipes (Review Focus 2)', async () => {
    const dir = scratchDir()
    const pids = join(dir, 'pids')
    const start = Date.now()
    expect(await run(dir, `linger ${pids} AA==`)).toMatchObject({ code: 0, timedOut: false })
    expect(Date.now() - start).toBeLessThan(3000)
    await waitUntil(() => readPids(pids).every((p) => !alive(p)))
  })
  it('reports a process stopped by a signal', async () => {
    expect(await run(scratchDir(), 'crash SIGTERM')).toMatchObject({ code: null, signal: 'SIGTERM', timedOut: false })
  })
  it('passes every argument verbatim, with no shell', async () => {
    const dir = scratchDir()
    const record = join(dir, 'record.json')
    const input = join(dir, 'in put; touch PWNED $(touch PWNED2).bin')
    writeFileSync(input, fakeLine(`args ${record}`))
    const args = ['--opt=a b; touch PWNED3', '$(touch PWNED4)', input]
    await runSoffice({ path: FAKE_SOFFICE, args, env: env(), cwd: dir, timeoutMs: 10_000, signal: undefined })
    expect(JSON.parse(readFileSync(record, 'utf8')).argv).toEqual(args)
    expect(readdirSync(dir).filter((f) => f.startsWith('PWNED'))).toEqual([])
  })
  it('rejects when the program cannot be started', async () => {
    const o = { path: '/nonexistent/soffice', args: [], env: {}, cwd: scratchDir(), timeoutMs: 1000, signal: undefined }
    await expect(runSoffice(o)).rejects.toThrow('LibreOffice could not be started (/nonexistent/soffice).')
  })
  // A timer left running would keep a CLI open for timeoutMs after the conversion.
  it.each([
    ['a clean exit', FAKE_SOFFICE],
    ['a program that cannot be started', '/nonexistent/soffice'],
  ])('removes its timer and its abort listener after %s', async (_, path) => {
    const dir = scratchDir()
    const input = join(dir, 'input.bin')
    writeFileSync(input, fakeLine('none'))
    const c = new AbortController()
    const add = vi.spyOn(c.signal, 'addEventListener')
    const remove = vi.spyOn(c.signal, 'removeEventListener')
    const set = vi.spyOn(globalThis, 'setTimeout')
    const clear = vi.spyOn(globalThis, 'clearTimeout')
    onTestFinished(() => {
      set.mockRestore()
      clear.mockRestore()
    })
    const o = { path, args: [input], env: env(), cwd: dir, timeoutMs: 60_000, signal: c.signal }
    await runSoffice(o).catch(() => undefined)
    const index = set.mock.calls.findIndex((call) => call[1] === 60_000)
    expect(index).not.toBe(-1)
    expect(clear).toHaveBeenCalledWith(set.mock.results[index]?.value)
    expect(add).toHaveBeenCalledTimes(1)
    expect(remove).toHaveBeenCalledWith('abort', add.mock.calls[0]?.[1])
  })
})

describe('killTree', () => {
  it('POSIX: sends SIGKILL to the whole process group and swallows errors such as ESRCH', () => {
    const kill = vi.spyOn(process, 'kill').mockImplementation(() => true)
    onTestFinished(() => kill.mockRestore())
    killTree(4242, 'linux')
    killTree(4243, 'darwin')
    expect(kill.mock.calls).toEqual([
      [-4242, 'SIGKILL'],
      [-4243, 'SIGKILL'],
    ])
    kill.mockImplementation(() => {
      throw Object.assign(new Error('kill ESRCH'), { code: 'ESRCH' })
    })
    expect(() => killTree(4242, 'linux')).not.toThrow()
  })
  it('win32: runs taskkill /T /F on the process tree without a shell, and swallows its errors', () => {
    const kill = vi.spyOn(process, 'kill').mockImplementation(() => true)
    onTestFinished(() => kill.mockRestore())
    const taskkill = new EventEmitter()
    vi.mocked(spawn).mockImplementationOnce((() => taskkill as ChildProcess) as unknown as typeof spawn)
    killTree(4242, 'win32')
    expect(vi.mocked(spawn)).toHaveBeenLastCalledWith('taskkill', ['/PID', '4242', '/T', '/F'], {
      shell: false,
      windowsHide: true,
      stdio: 'ignore',
    })
    expect(kill).not.toHaveBeenCalled()
    // An 'error' event with no listener would throw (and crash the host process).
    expect(() => taskkill.emit('error', new Error('spawn taskkill ENOENT'))).not.toThrow()
    vi.mocked(spawn).mockImplementationOnce(() => {
      throw new Error('spawn EAGAIN')
    })
    expect(() => killTree(4242, 'win32')).not.toThrow()
  })
})
