// libreOffice(), the Converter hook, against the fake soffice: the always/fallback × native matrix (roadmap §4.4,
// §8.2), the lookup, the queue and the shared limits, called directly and through extract.
import { existsSync, readdirSync, readFileSync } from 'node:fs'
import { basename, join } from 'node:path'
import type { Converter } from '../../src/api/types.ts'
import type { ExtractResult } from '../../src/index.ts'
import { extract } from '../../src/index.ts'
import { createLibreOffice } from '../../src/libreoffice/converter.ts'
import { type LibreOfficeOptions, libreOffice } from '../../src/libreoffice.ts'
import { cfb, fib, pptFile, xlsWb } from '../helpers/cfb.ts'
import { asFailure, asSuccess, encryptedOdf, minimalDocx } from '../helpers/common.ts'
import {
  alive,
  b64,
  FAKE_SOFFICE,
  fakeDoc,
  fakePpt,
  maxOverlap,
  readPids,
  scratchDir,
  waitUntil,
} from '../helpers/libreoffice.ts'
import { buildPptx, shape } from '../helpers/pptx.ts'

describe.skipIf(process.platform === 'win32')('libreOffice() (roadmap §4.4)', () => {
  const file = (command: string, over: Partial<Parameters<Converter>[0]> = {}): Parameters<Converter>[0] => ({
    bytes: fakeDoc(command),
    from: 'doc',
    to: 'docx',
    maxBytes: 1 << 20,
    ...over,
  })
  const DOCX = () => b64(minimalDocx())

  // timeoutMs 5000: no row but the hang below should ever reach it, even on a slow machine.
  it.each([
    ['always', false, 'exit 1', 'LibreOffice exited with code 1.'],
    ['always', false, 'exit 1 DOCX', 'LibreOffice exited with code 1.'], // output written, then a crash: not a success
    ['always', true, 'exit 1', 'LibreOffice exited with code 1.'],
    ['always', true, 'exit 1 DOCX', 'LibreOffice exited with code 1.'],
    ['always', true, 'none', 'LibreOffice produced no output file.'],
    ['always', true, 'big 2000000', 'The converted file is larger than maxBytes (1048576 bytes).'],
    ['always', true, 'symlink', 'The converted file is not a regular file.'],
    ['fallback', false, 'exit 1', 'LibreOffice exited with code 1.'],
    ['fallback', false, 'exit 1 DOCX', 'LibreOffice exited with code 1.'],
  ] as const)('mode %s, native %s, soffice "%s" → %s', async (mode, native, command, expected) => {
    const convert = libreOffice({ path: FAKE_SOFFICE, mode, timeoutMs: 5000, tempDir: scratchDir() })
    const call = convert(file(command.replace('DOCX', DOCX()), { native }))
    if (expected === null) expect(await call).toBeNull()
    else await expect(call).rejects.toThrow(expected)
  })
  it('mode always, native true, soffice "hang PIDS" → rejects once timeoutMs has passed, the tree killed', async () => {
    const t = scratchDir()
    const pids = join(scratchDir(), 'pids')
    const convert = libreOffice({ path: FAKE_SOFFICE, mode: 'always', timeoutMs: 1000, tempDir: t })
    await expect(convert(file(`hang ${pids}`, { native: true }))).rejects.toThrow(
      'LibreOffice did not finish within 1000 ms; the process tree was killed.',
    )
    await waitUntil(() => readPids(pids).every((p) => !alive(p)))
    expect(readdirSync(t)).toEqual([])
  }, 10_000)
  it("'fallback' returns null for a natively readable file without starting LibreOffice", async () => {
    const record = join(scratchDir(), 'record.json')
    const convert = libreOffice({ path: FAKE_SOFFICE, mode: 'fallback', tempDir: scratchDir() })
    expect(await convert(file(`args ${record} ${DOCX()}`, { native: true }))).toBeNull()
    expect(existsSync(record)).toBe(false)
    expect(await convert(file(`args ${record} ${DOCX()}`, { native: false }))).toEqual(minimalDocx())
  })
  it("'fallback' does not even look LibreOffice up for a natively readable file, and an aborted signal still rejects", async () => {
    const find = vi.fn<() => Promise<string | undefined>>().mockResolvedValue(undefined)
    const convert = createLibreOffice({ mode: 'fallback', tempDir: scratchDir() }, find)
    expect(await convert(file('none', { native: true }))).toBeNull()
    const reason = new Error('before')
    await expect(convert(file('none', { native: true, signal: AbortSignal.abort(reason) }))).rejects.toBe(reason)
    expect(find).not.toHaveBeenCalled()
  })
  it('throws for a missing LibreOffice even when the file is natively readable, and looks again next time', async () => {
    const find = vi
      .fn<() => Promise<string | undefined>>()
      .mockResolvedValueOnce(undefined)
      .mockResolvedValue(FAKE_SOFFICE)
    const convert = createLibreOffice({ tempDir: scratchDir() }, find)
    await expect(convert(file(`ok ${DOCX()}`, { native: true }))).rejects.toThrow(
      'LibreOffice was not found. Install it, pass options.path or set JS_OFFICEPARSER_SOFFICE.',
    )
    expect(await convert(file(`ok ${DOCX()}`))).toEqual(minimalDocx())
    expect(await convert(file(`ok ${DOCX()}`))).toEqual(minimalDocx())
    expect(find).toHaveBeenCalledTimes(2) // a path once found is kept
  })
  it('shares one lookup between the calls that start while it runs', async () => {
    const answers: Array<(path: string | undefined) => void> = []
    const find = vi.fn(() => new Promise<string | undefined>((resolve) => answers.push(resolve)))
    const convert = createLibreOffice({ tempDir: scratchDir(), concurrency: 2 }, find)
    const both = Promise.all([convert(file(`ok ${DOCX()}`)), convert(file(`ok ${DOCX()}`))])
    await vi.waitFor(() => expect(find).toHaveBeenCalled())
    for (const answer of answers) answer(FAKE_SOFFICE)
    expect(await both).toEqual([minimalDocx(), minimalDocx()])
    expect(find).toHaveBeenCalledTimes(1)
  })
  it('rejects an aborted signal with signal.reason before it looks LibreOffice up', async () => {
    const find = vi.fn<() => Promise<string | undefined>>().mockResolvedValue(undefined)
    const convert = createLibreOffice({ tempDir: scratchDir() }, find)
    const reason = new Error('before')
    await expect(convert(file('none', { native: true, signal: AbortSignal.abort(reason) }))).rejects.toBe(reason)
    expect(find).not.toHaveBeenCalled()
  })
  it('rejects with signal.reason, not "not found", when the signal aborts during the lookup', async () => {
    const c = new AbortController()
    const reason = new Error('stop')
    const find = vi.fn(async () => {
      c.abort(reason)
      return undefined
    })
    const convert = createLibreOffice({ tempDir: scratchDir() }, find)
    await expect(convert(file('none', { signal: c.signal }))).rejects.toBe(reason)
  })
  it('throws when the given path cannot be started, whatever native says', async () => {
    const convert = libreOffice({ path: '/nonexistent/soffice', tempDir: scratchDir() })
    await expect(convert(file('none', { native: true }))).rejects.toThrow(
      'LibreOffice could not be started (/nonexistent/soffice).',
    )
  })
  it('rejects with signal.reason, not null, when the signal aborts a natively readable file', async () => {
    const c = new AbortController()
    const reason = new Error('stop')
    const pids = join(scratchDir(), 'pids')
    const convert = libreOffice({ path: FAKE_SOFFICE, tempDir: scratchDir() })
    const pending = convert(file(`hang ${pids}`, { native: true, signal: c.signal }))
    await waitUntil(() => existsSync(pids))
    c.abort(reason)
    await expect(pending).rejects.toBe(reason)
  })
  it('validates its options at once and its argument at each call', async () => {
    expect(() => libreOffice({ concurrency: 0 })).toThrow(RangeError)
    const convert = libreOffice({ path: FAKE_SOFFICE, tempDir: scratchDir() })
    await expect(convert(file('none', { from: 'pdf' as never }))).rejects.toThrow(TypeError)
    await expect(convert(file('none', { to: 'pdf' as never }))).rejects.toThrow(TypeError)
    await expect(convert(file('none', { maxBytes: -1 }))).rejects.toThrow(RangeError)
  })
  it.each([
    ['file', () => null as never, TypeError, 'file must be an object'],
    ['bytes', () => file('none', { bytes: 'x' as never }), TypeError, 'file.bytes must be a Uint8Array'],
    ['from', () => file('none', { from: 'toString' as never }), TypeError, 'file.from must be one of'],
    ['to', () => file('none', { to: 'constructor' as never }), TypeError, "file.to must be 'docx', 'xlsx' or 'pptx'"],
    ['maxBytes', () => file('none', { maxBytes: Number.NaN }), RangeError, 'file.maxBytes must be'],
    ['signal', () => file('none', { signal: {} as AbortSignal }), TypeError, 'file.signal must be an AbortSignal'],
  ])('rejects a bad %s, naming it, before anything starts', async (_, arg, E, message) => {
    const t = scratchDir()
    const find = vi.fn<() => Promise<string | undefined>>().mockResolvedValue(FAKE_SOFFICE)
    const err = await createLibreOffice(
      { tempDir: t },
      find,
    )(arg()).then(
      () => undefined,
      (e: unknown) => e,
    )
    expect([err instanceof E, (err as Error).message.startsWith(message)]).toEqual([true, true])
    expect(find).not.toHaveBeenCalled()
    expect(readdirSync(t)).toEqual([])
  })
  it('accepts maxBytes: Infinity as no limit on the output', async () => {
    const convert = libreOffice({ path: FAKE_SOFFICE, tempDir: scratchDir() })
    expect(await convert(file('big 2000000', { maxBytes: Number.POSITIVE_INFINITY }))).toHaveLength(2_000_000)
  })

  describe('through extract', () => {
    const lo = (o: LibreOfficeOptions = {}) => libreOffice({ path: FAKE_SOFFICE, tempDir: scratchDir(), ...o })
    it('reads a DOC: input.doc, the Word 97 input filter and the DOCX output filter', async () => {
      const record = join(scratchDir(), 'record.json')
      const r = asSuccess(await extract(fakeDoc(`args ${record} ${DOCX()}`), { convert: lo() }))
      expect(r).toMatchObject({ status: 'ok', format: 'docx', text: 'Hello', conversion: { from: 'doc', to: 'docx' } })
      const { argv } = JSON.parse(readFileSync(record, 'utf8'))
      expect(argv).toContain('--infilter=MS Word 97')
      expect(argv.slice(-5, -1)).toEqual([
        '--convert-to',
        'docx:MS Word 2007 XML',
        '--outdir',
        expect.stringMatching(/[/]out$/),
      ])
      expect(basename(argv.at(-1))).toBe('input.doc')
    })
    it('tries the next input filter when one gives no output (Word 95, then Word 6.0)', async () => {
      const log = join(scratchDir(), 'filters.log')
      const r = asSuccess(await extract(fakeDoc(`filter MS_WinWord_6.0 ${log} ${DOCX()}`), { convert: lo() }))
      expect(r.text).toBe('Hello')
      expect(readFileSync(log, 'utf8').trim().split('\n')).toEqual(['MS Word 97', 'MS Word 95', 'MS WinWord 6.0'])
    })
    it('gives CONVERSION_FAILED when no input filter works', async () => {
      const r = asFailure(await extract(fakeDoc(`filter None ${join(scratchDir(), 'f.log')} AA==`), { convert: lo() }))
      expect(r).toMatchObject({
        format: 'doc',
        conversion: { from: 'doc', to: 'docx' },
        error: { code: 'CONVERSION_FAILED' },
      })
      expect((r.error.cause as Error).message).toBe('LibreOffice produced no output file.')
    })
    it('shares timeoutMs across the input filters it tries', async () => {
      const start = Date.now()
      // Three DOC filters × 400 ms would pass 1000 ms: the third attempt gets only what is left.
      const r = asFailure(await extract(fakeDoc('stall 400'), { convert: lo({ timeoutMs: 1000 }) }))
      expect(r.error.code).toBe('CONVERSION_FAILED')
      expect((r.error.cause as Error).message).toBe(
        'LibreOffice did not finish within 1000 ms; the process tree was killed.',
      )
      // Three full runs take 1200 ms and more; the bound leaves room for a slow machine (M3).
      expect(Date.now() - start).toBeLessThan(3000)
    })
    it('accepts limits.maxInputBytes: Infinity (Review Focus 1)', async () => {
      const r = asSuccess(
        await extract(fakeDoc(`ok ${DOCX()}`), { convert: lo(), limits: { maxInputBytes: Infinity } }),
      )
      expect(r.text).toBe('Hello')
    })
    it.each([
      ['DOC', () => cfb({ WordDocument: fib(true) })],
      ['XLS', () => cfb({ Workbook: xlsWb(true) })],
      ['PPT', () => pptFile(true)],
      ['ODT', () => encryptedOdf('application/vnd.oasis.opendocument.text')],
    ])('never hands an encrypted %s to LibreOffice (spec §11)', async (_, input) => {
      const convert = vi.fn(lo())
      expect(asFailure(await extract(input(), { convert })).error.code).toBe('ENCRYPTED')
      expect(convert).not.toHaveBeenCalled()
    })
    it('reports the hidden slides of the converted deck (spec §8.6)', async () => {
      const deck = buildPptx({
        slides: [{ shapes: shape.textBox(['Shown']) }, { shapes: shape.textBox(['Secret']), show: '0' }],
      })
      const convert = lo()
      const plain = asSuccess(await extract(fakePpt(`ok ${b64(deck)}`), { convert }))
      expect(plain).toMatchObject({
        text: 'Shown',
        conversion: { from: 'ppt', to: 'pptx' },
        hidden: { found: true, slides: 1 },
      })
      expect(
        asSuccess(await extract(fakePpt(`ok ${b64(deck)}`), { convert, include: { hidden: true } })).text,
      ).toContain('Secret')
    })
    it('an empty output file fails as a file that is not DOCX (Review Focus 5)', async () => {
      const r = asFailure(await extract(fakeDoc('big 0'), { convert: lo() }))
      expect(r.error).toMatchObject({
        code: 'CONVERSION_FAILED',
        message: "The converter returned a file that is not DOCX (detected format: 'unknown').",
      })
    })
    it('runs one conversion at a time by default, and two with concurrency 2', async () => {
      for (const [concurrency, expected] of [
        [1, 1],
        [2, 2],
      ] as const) {
        const log = join(scratchDir(), 'slow.log')
        const bytes = fakeDoc(`slow 300 ${log} ${DOCX()}`)
        const convert = lo({ concurrency })
        const results = await Promise.all([1, 2, 3, 4].map(() => extract(bytes, { convert })))
        expect(results.map((r) => r.status)).toEqual(['ok', 'ok', 'ok', 'ok'])
        expect(maxOverlap(readFileSync(log, 'utf8'))).toBe(expected)
      }
    })
    it('fails one conversion with a full queue', async () => {
      const bytes = fakeDoc(`slow 300 ${join(scratchDir(), 's.log')} ${DOCX()}`)
      const convert = lo({ maxQueue: 1 })
      const failed = (await Promise.all([1, 2, 3].map(() => extract(bytes, { convert })))).filter(
        (r) => r.status === 'error',
      )
      expect(failed).toHaveLength(1)
      expect((asFailure(failed[0] as ExtractResult).error.cause as Error).message).toBe(
        'The LibreOffice queue is full (maxQueue 1).',
      )
    })
    it('drops a queued conversion whose signal aborts; extract rejects with signal.reason', async () => {
      const log = join(scratchDir(), 's.log')
      const convert = lo()
      const first = extract(fakeDoc(`slow 400 ${log} ${DOCX()}`), { convert })
      await waitUntil(() => existsSync(log))
      const c = new AbortController()
      const reason = new Error('stop')
      const second = extract(fakeDoc(`slow 10 ${log} ${DOCX()}`), { convert, signal: c.signal })
      setTimeout(() => c.abort(reason), 50)
      await expect(second).rejects.toBe(reason)
      expect((await first).status).toBe('ok')
      // A second that wrongly started after the first would write its '+' only once node is up: wait for it.
      await new Promise((r) => setTimeout(r, 500))
      expect(readFileSync(log, 'utf8')).toBe('+\n-\n') // the second never started
    })
    it('rejects at once on abort while LibreOffice runs, then cleans up (D04 with the real converter)', async () => {
      const t = scratchDir()
      const pids = join(scratchDir(), 'pids')
      const c = new AbortController()
      const reason = new Error('stop')
      const pending = extract(fakeDoc(`hang ${pids}`), {
        convert: libreOffice({ path: FAKE_SOFFICE, tempDir: t }),
        signal: c.signal,
      })
      await waitUntil(() => existsSync(pids))
      c.abort(reason)
      await expect(pending).rejects.toBe(reason)
      await waitUntil(() => readPids(pids).every((p) => !alive(p)) && readdirSync(t).length === 0)
    })
    it('leaves no temporary folder behind after twenty mixed conversions (Review Focus 5)', async () => {
      const t = scratchDir()
      const convert = libreOffice({ path: FAKE_SOFFICE, tempDir: t, timeoutMs: 2000 })
      const commands = [`ok ${DOCX()}`, 'exit 2', 'none', 'big 0', 'symlink']
      for (let i = 0; i < 20; i++) await extract(fakeDoc(commands[i % commands.length] as string), { convert })
      expect(readdirSync(t)).toEqual([])
    })
  })
})
