// The adversarial set of Plan 4 (roadmap §8.2, LibreOffice row): convertWithLibreOffice against the fake soffice.
// Every test that converts checks that its tempDir is empty afterwards: the temporary folder is removed on every path.
import { chmodSync, copyFileSync, existsSync, mkdirSync, mkdtempSync, readdirSync, readFileSync, rmSync } from 'node:fs'
import { basename, dirname, join, relative } from 'node:path'
import { fileURLToPath, pathToFileURL } from 'node:url'
import { LibreOfficeError } from '../../src/libreoffice/convert.ts'
import { findLibreOffice } from '../../src/libreoffice/find.ts'
import { registryModifications } from '../../src/libreoffice/profile.ts'
import { convertWithLibreOffice } from '../../src/libreoffice.ts'
import { minimalDocx } from '../helpers/common.ts'
import { alive, b64, FAKE_SOFFICE, fakeLine, readPids, scratchDir, waitUntil } from '../helpers/libreoffice.ts'

// Passes through to the real search; one test checks that it is not called.
vi.mock('../../src/libreoffice/find.ts', async (importOriginal) => {
  const actual = await importOriginal<typeof import('../../src/libreoffice/find.ts')>()
  return { ...actual, findLibreOffice: vi.fn(actual.findLibreOffice) }
})

/**
 * A new empty folder under .tmp/ (ignored by git), named by a path relative to the working directory that does not
 * start with `..`. A relative path from the working directory to a folder in os.tmpdir() climbs to `/` first, so it
 * also leads there from inside the conversion folder, and a missing resolve would go unnoticed.
 */
function relativeScratchDir(): string {
  mkdirSync('.tmp', { recursive: true })
  const dir = mkdtempSync(join('.tmp', 'jsop-test-'))
  onTestFinished(() => rmSync(dir, { recursive: true, force: true }))
  return dir
}

describe.skipIf(process.platform === 'win32')('convertWithLibreOffice (roadmap §8.2)', () => {
  const run = (tempDir: string, command: string, o: Partial<Parameters<typeof convertWithLibreOffice>[1]> = {}) =>
    convertWithLibreOffice(fakeLine(command), { path: FAKE_SOFFICE, to: 'docx', tempDir, ...o })
  it('returns the converted file and removes its temporary folder', async () => {
    const t = scratchDir()
    expect(await run(t, `ok ${b64(minimalDocx())}`)).toEqual(minimalDocx())
    expect(readdirSync(t)).toEqual([])
  })
  it('starts LibreOffice with a fresh hardened profile, a minimal environment and its own folders', async () => {
    const t = scratchDir()
    const record = join(scratchDir(), 'record.json')
    vi.stubEnv('JS_OFFICEPARSER_TEST_SECRET', 'do-not-pass')
    await run(t, `args ${record} ${b64(minimalDocx())}`, { extension: 'wps' })
    const { argv, env, xcu, inputMode, dirMode } = JSON.parse(readFileSync(record, 'utf8'))
    const dir = dirname(dirname(argv.at(-1)))
    expect([dirname(dir), basename(dir).startsWith('js-officeparser-')]).toEqual([t, true])
    expect(argv).toEqual([
      '--headless',
      '--norestore',
      '--nologo',
      '--nodefault',
      '--nolockcheck',
      `-env:UserInstallation=${pathToFileURL(join(dir, 'profile')).href}`,
      '--convert-to',
      'docx:MS Word 2007 XML',
      '--outdir',
      join(dir, 'out'),
      join(dir, 'in', 'input.wps'),
    ])
    // macOS may add __CF_USER_TEXT_ENCODING to every process; nothing else may appear.
    expect(
      Object.keys(env)
        .filter((k) => k !== '__CF_USER_TEXT_ENCODING')
        .sort(),
    ).toEqual(['HOME', 'LANG', 'PATH', 'TEMP', 'TMP', 'TMPDIR'])
    expect(env).toMatchObject({
      HOME: dir,
      TMPDIR: dir,
      TMP: dir,
      TEMP: dir,
      LANG: 'en_US.UTF-8',
      PATH: process.env.PATH,
    })
    expect(xcu).toBe(registryModifications())
    expect([inputMode, dirMode]).toEqual([0o600, 0o700])
  })
  it.each([
    ['exit 9', 'LibreOffice exited with code 9.'],
    // An output file next to an unclean exit is never returned (spec §6.1: exit code 0 and the file).
    [`exit 9 ${b64(minimalDocx())}`, 'LibreOffice exited with code 9.'],
    ['crash SIGTERM', 'LibreOffice was stopped by SIGTERM.'],
    [`crash SIGTERM ${b64(minimalDocx())}`, 'LibreOffice was stopped by SIGTERM.'],
    ['none', 'LibreOffice produced no output file.'],
    ['symlink', 'The converted file is not a regular file.'],
  ])('rejects "%s" with "%s" and removes the folder', async (command, message) => {
    const t = scratchDir()
    await expect(run(t, command)).rejects.toThrow(message)
    expect(readdirSync(t)).toEqual([])
  })
  it('puts the last 2,048 characters of stderr in the cause', async () => {
    const err = await run(scratchDir(), `exit 9 ${b64(minimalDocx())}`).then(
      () => undefined,
      (e: unknown) => e,
    )
    expect(err).toBeInstanceOf(LibreOfficeError)
    expect((err as LibreOfficeError).kind).toBe('exit')
    const cause = (err as Error).cause as string
    expect([cause.length, cause.endsWith('TAIL')]).toEqual([2048, true])
  })
  it.each([
    ['an empty output', 'big 0', 0],
    ['an output', `ok ${b64(minimalDocx())}`, minimalDocx().length],
  ])('returns %s with no other memory behind it', async (_, command, length) => {
    const out = await run(scratchDir(), command)
    // .buffer is reachable by the caller: it must hold the output and nothing else (no uninitialised heap).
    expect([out.byteLength, out.byteOffset, out.buffer.byteLength]).toEqual([length, 0, length])
  })
  it('accepts output of exactly maxBytes and rejects one byte more', async () => {
    const t = scratchDir()
    expect(await run(t, 'big 1000', { maxBytes: 1000 })).toHaveLength(1000)
    await expect(run(t, 'big 1001', { maxBytes: 1000 })).rejects.toThrow(
      'The converted file is larger than maxBytes (1000 bytes).',
    )
    expect(readdirSync(t)).toEqual([])
  })
  it('kills the process tree after timeoutMs', async () => {
    const t = scratchDir()
    const pids = join(scratchDir(), 'pids')
    await expect(run(t, `hang ${pids}`, { timeoutMs: 2000 })).rejects.toThrow(
      'LibreOffice did not finish within 2000 ms; the process tree was killed.',
    )
    expect(readPids(pids)).toHaveLength(2)
    await waitUntil(() => readPids(pids).every((p) => !alive(p)))
    expect(readdirSync(t)).toEqual([])
  })
  it('kills the process tree on abort and rejects with signal.reason', async () => {
    const t = scratchDir()
    const pids = join(scratchDir(), 'pids')
    const c = new AbortController()
    const reason = new Error('stop')
    const pending = run(t, `hang ${pids}`, { signal: c.signal })
    await waitUntil(() => existsSync(pids))
    c.abort(reason)
    await expect(pending).rejects.toBe(reason)
    await waitUntil(() => readPids(pids).every((p) => !alive(p)))
    expect(readdirSync(t)).toEqual([])
  })
  it('rejects an aborted signal at once, before any folder or process', async () => {
    const t = scratchDir()
    const reason = new Error('before')
    await expect(run(t, 'none', { signal: AbortSignal.abort(reason) })).rejects.toBe(reason)
    expect(readdirSync(t)).toEqual([])
  })
  it('rejects an aborted signal before it looks LibreOffice up', async () => {
    vi.mocked(findLibreOffice).mockClear()
    const reason = new Error('before')
    const signal = AbortSignal.abort(reason)
    await expect(convertWithLibreOffice(new Uint8Array(1), { to: 'docx', signal })).rejects.toBe(reason)
    expect(findLibreOffice).not.toHaveBeenCalled()
  })
  it('never lets a shell read the paths: spaces, ; and $( ) in the program and folder names', async () => {
    const root = scratchDir()
    const bin = join(root, 'bin dir; touch PWNED $(touch PWNED2)')
    mkdirSync(bin)
    const soffice = join(bin, 'soffice')
    copyFileSync(FAKE_SOFFICE, soffice)
    chmodSync(soffice, 0o755)
    const t = join(root, 'tmp dir; touch PWNED3')
    mkdirSync(t)
    const out = await convertWithLibreOffice(fakeLine(`ok ${b64(minimalDocx())}`), {
      path: soffice,
      to: 'docx',
      tempDir: t,
    })
    expect(out).toEqual(minimalDocx())
    for (const d of [root, process.cwd()]) expect(readdirSync(d).filter((f) => f.startsWith('PWNED'))).toEqual([])
  })
  it('works in a temporary folder whose path has spaces and Turkish letters (Review Focus 3)', async () => {
    const t = join(scratchDir(), 'Çalışma Dosyaları ğüşöç')
    mkdirSync(t)
    // The fake soffice exits 3 when the profile URL does not lead to the profile.
    expect(await run(t, `ok ${b64(minimalDocx())}`)).toEqual(minimalDocx())
  })
  it('passes the profile as an ASCII file URL that leads back to the folder (Review Focus 3)', async () => {
    const t = join(scratchDir(), 'Çalışma Dosyaları ğüşöç')
    mkdirSync(t)
    const record = join(scratchDir(), 'record.json')
    await run(t, `args ${record} ${b64(minimalDocx())}`)
    const { argv } = JSON.parse(readFileSync(record, 'utf8'))
    const dir = dirname(dirname(argv.at(-1)))
    const url = (argv as string[]).find((a) => a.startsWith('-env:UserInstallation='))?.slice(22) ?? ''
    // Percent-encoded: no space or non-ASCII letter reaches LibreOffice raw.
    expect([/^file:\/\/\/[\x21-\x7e]+$/.test(url), url.includes('%C3%87al%C4%B1%C5%9Fma%20Dosyalar%C4%B1%20')]).toEqual(
      [true, true],
    )
    expect([dirname(dir), fileURLToPath(url)]).toEqual([t, join(dir, 'profile')])
    expect(readdirSync(t)).toEqual([])
  })
  it('works with a relative tempDir', async () => {
    const t = scratchDir()
    expect(await run(relative(process.cwd(), t), `ok ${b64(minimalDocx())}`)).toEqual(minimalDocx())
    expect(readdirSync(t)).toEqual([])
  })
  it('works with a relative tempDir inside the working directory', async () => {
    const t = relativeScratchDir()
    expect(await run(t, `ok ${b64(minimalDocx())}`)).toEqual(minimalDocx())
    expect(readdirSync(t)).toEqual([])
  })
  it('works when os.tmpdir() is relative (a relative TMPDIR)', async () => {
    const t = relativeScratchDir()
    vi.stubEnv('TMPDIR', t)
    const out = await convertWithLibreOffice(fakeLine(`ok ${b64(minimalDocx())}`), { path: FAKE_SOFFICE, to: 'docx' })
    expect(out).toEqual(minimalDocx())
    expect(readdirSync(t)).toEqual([])
  })
  it('rejects a missing tempDir with ENOENT and starts nothing', async () => {
    const record = join(scratchDir(), 'record.json')
    await expect(run(join(scratchDir(), 'missing'), `args ${record}`)).rejects.toMatchObject({ code: 'ENOENT' })
    expect(existsSync(record)).toBe(false)
  })
  it('looks LibreOffice up when no path is given, and resolves a relative path', async () => {
    vi.stubEnv('JS_OFFICEPARSER_SOFFICE', FAKE_SOFFICE)
    const bytes = fakeLine(`ok ${b64(minimalDocx())}`)
    expect(await convertWithLibreOffice(bytes, { to: 'docx', tempDir: scratchDir() })).toEqual(minimalDocx())
    const relativePath = relative(process.cwd(), FAKE_SOFFICE)
    expect(await convertWithLibreOffice(bytes, { path: relativePath, to: 'docx', tempDir: scratchDir() })).toEqual(
      minimalDocx(),
    )
  })
  it.each([
    [
      'bytes',
      () => convertWithLibreOffice('x' as unknown as Uint8Array, { path: FAKE_SOFFICE, to: 'docx' }),
      TypeError,
    ],
    ['to', () => convertWithLibreOffice(new Uint8Array(1), { path: FAKE_SOFFICE, to: 'pdf' as never }), TypeError],
    [
      'extension',
      () => convertWithLibreOffice(new Uint8Array(1), { path: FAKE_SOFFICE, to: 'docx', extension: '../x' }),
      TypeError,
    ],
    [
      'maxBytes',
      () => convertWithLibreOffice(new Uint8Array(1), { path: FAKE_SOFFICE, to: 'docx', maxBytes: -1 }),
      RangeError,
    ],
    [
      'timeoutMs',
      () => convertWithLibreOffice(new Uint8Array(1), { path: FAKE_SOFFICE, to: 'docx', timeoutMs: -1 }),
      RangeError,
    ],
  ])('rejects a bad %s', async (_, call, E) => {
    await expect(call()).rejects.toThrow(E)
  })
  it.each([
    ['options', (_: string) => convertWithLibreOffice(new Uint8Array(1), null as never), 'options must be an object'],
    ['signal', (t: string) => run(t, 'none', { signal: {} as AbortSignal }), 'options.signal must be an AbortSignal'],
  ])('rejects a bad %s with a TypeError, before any folder', async (_, call, message) => {
    const t = scratchDir()
    const err = await call(t).then(
      () => undefined,
      (e: unknown) => e,
    )
    expect([err instanceof TypeError, (err as Error).message.startsWith(message)]).toEqual([true, true])
    expect(readdirSync(t)).toEqual([])
  })
  it('ignores concurrency, maxQueue and mode, which only the hook reads', async () => {
    const t = scratchDir()
    expect(await run(t, `ok ${b64(minimalDocx())}`, { concurrency: 0, maxQueue: -1, mode: 'never' } as never)).toEqual(
      minimalDocx(),
    )
    expect(readdirSync(t)).toEqual([])
  })
})
