import { DocError } from '../../../src/api/errors.ts'
import { resolveOptions } from '../../../src/api/options.ts'
import type { Converter, ExtractResult } from '../../../src/api/types.ts'
import { claim, readRelsOrSkip, readSecondary } from '../../../src/core/part-policy.ts'
import { ResultBuilder, StopReading } from '../../../src/core/result.ts'
import {
  type DocumentReader,
  type FormatReader,
  NATIVE_PLANNED,
  NATURAL_TARGET,
  nativeHint,
  opcReader,
  runExtract,
  runExtractText,
  targetUnreadableMessage,
} from '../../../src/core/run.ts'
import { extract as viaDocx } from '../../../src/docx.ts'
import { extract, extractText } from '../../../src/index.ts'
import { toSource } from '../../../src/io/source.ts'
import { openPackage } from '../../../src/opc/package.ts'
import { Rels } from '../../../src/opc/rels.ts'
import { extract as viaPptx } from '../../../src/pptx.ts'
import { detect } from '../../../src/sniff/detect.ts'
import { extract as viaXlsx } from '../../../src/xlsx.ts'
import { readZip } from '../../../src/zip/archive.ts'
import { cfb, fib, pptFile, xlsWb } from '../../helpers/cfb.ts'
import {
  asFailure,
  ctFor,
  ctx,
  DOCX_MAIN,
  enc,
  encryptedOdf,
  minimalDocx,
  minimalXlsb,
  minimalXlsx,
} from '../../helpers/common.ts'
import { buildDocx, w } from '../../helpers/docx.ts'
import { buildPptx, CORE } from '../../helpers/pptx.ts'
import { zip } from '../../helpers/zip.ts'

const fake: FormatReader = async (_p, main, out) => {
  out.add({
    kind: 'paragraph',
    text: main,
    path: [],
    source: { format: 'pptx', slide: 1, hidden: false, part: 'slide' },
  })
}

const fakeReader = opcReader(fake)
const R = { pptx: fakeReader }

/** The smallest maxTotalBytes with which reading `input` does not fail with LIMIT_EXCEEDED. */
async function leastBudget(input: Uint8Array): Promise<number> {
  const fits = (r: ExtractResult) => r.status !== 'error' || r.error.code !== 'LIMIT_EXCEEDED'
  let low = 0
  let high = 1 << 20
  while (low < high) {
    const mid = Math.floor((low + high) / 2)
    if (fits(await runExtract(input, { limits: { maxTotalBytes: mid } }, R, 'js-officeparser'))) high = mid
    else low = mid + 1
  }
  return low
}

it('reads registered formats', async () => {
  const r = await runExtract(buildPptx({ slides: [{ shapes: '' }] }), {}, R, 'js-officeparser')
  expect([r.status, r.text]).toEqual(['ok', 'ppt/presentation.xml'])
})
it('maps unregistered office formats to UNSUPPORTED_FORMAT; no format is planned any more', async () => {
  const r = await runExtract(minimalXlsx(), {}, R, 'js-officeparser')
  expect(r).toMatchObject({
    status: 'error',
    format: 'xlsx',
    error: { code: 'UNSUPPORTED_FORMAT', message: 'This entry point cannot read XLSX files.' },
  })
  expect(asFailure(await runExtract(minimalDocx(), {}, R, 'js-officeparser')).error.message).toBe(
    'This entry point cannot read DOCX files.',
  )
  expect(asFailure(await runExtract(minimalDocx(), {}, R, 'js-officeparser/pptx')).error).toMatchObject({
    message: expect.stringContaining('reads only PPTX'),
  })
})
it('throws programmer errors and rethrows I/O and abort errors unchanged', async () => {
  await expect(runExtract('a.pptx', {}, R, 'js-officeparser')).rejects.toThrow(TypeError)
  await expect(runExtract(new Uint8Array(1), { limits: { maxBlocks: -1 } }, R, 'js-officeparser')).rejects.toThrow(
    RangeError,
  )
  const boom = new Error('reset')
  let n = 0
  const half = new ReadableStream({
    pull(c) {
      if (n++ === 0) c.enqueue(new Uint8Array(10))
      else c.error(boom)
    },
  })
  await expect(runExtract(half, {}, R, 'js-officeparser')).rejects.toBe(boom)
  const reason = new Error('timeout')
  await expect(
    runExtract(buildPptx({ slides: [{ shapes: '' }] }), { signal: AbortSignal.abort(reason) }, R, 'js-officeparser'),
  ).rejects.toBe(reason)
  const pull = vi.fn() // aborted beforehand: the input is never read
  await expect(
    runExtract(
      new ReadableStream({ pull }, { highWaterMark: 0 }),
      { signal: AbortSignal.abort(reason) },
      R,
      'js-officeparser',
    ),
  ).rejects.toBe(reason)
  expect(pull).not.toHaveBeenCalled()
})
it('a StopReading escaping the reader is a normal end', async () => {
  const r = await runExtract(
    buildPptx({ slides: [{ shapes: '' }] }),
    {},
    {
      pptx: opcReader(async (_p, m, out) => {
        out.add({
          kind: 'paragraph',
          text: m,
          path: [],
          source: { format: 'pptx', slide: 1, hidden: false, part: 'slide' },
        })
        throw new StopReading()
      }),
    },
    'js-officeparser',
  )
  expect(r.status).toBe('ok')
})
it('opcReader reads the core properties as metadata and hands the package and main part to the reader', async () => {
  const source = await toSource(buildPptx({ slides: [], core: CORE('Başlık', 'Yazar') }), 1e9)
  const c = ctx()
  const detection = await detect(source, c, true)
  const mains: string[] = []
  const reader: DocumentReader = opcReader(async (_pkg, main) => {
    mains.push(main)
  })
  expect(await reader.metadata({ source, detection, ctx: c })).toMatchObject({ title: 'Başlık', author: 'Yazar' })
  await reader.content({ source, detection, ctx: c }, new ResultBuilder('pptx', c.opts))
  expect(mains).toEqual(['ppt/presentation.xml'])
})
it('opcReader rejects a detection without a package', async () => {
  const c = ctx()
  const input = {
    source: await toSource(enc('x'), 1e9),
    detection: { format: 'pptx', encrypted: false } as const,
    ctx: c,
  }
  await expect(opcReader(fake).metadata(input)).rejects.toThrow('The pptx detection has no package')
  await expect(opcReader(fake).content(input, new ResultBuilder('pptx', c.opts))).rejects.toThrow(
    'The pptx detection has no package',
  )
})
it('turns reader bugs into INTERNAL with a hidden cause', async () => {
  const bug = new RangeError('oops')
  const r = await runExtract(
    buildPptx({ slides: [{ shapes: '' }] }),
    {},
    {
      pptx: opcReader(async () => {
        throw bug
      }),
    },
    'js-officeparser',
  )
  expect(r).toMatchObject({
    status: 'error',
    error: { code: 'INTERNAL', message: expect.stringContaining('please report it') },
  })
  expect(asFailure(r).error.cause).toBe(bug)
  expect(Object.keys(asFailure(r).error)).not.toContain('cause') // non-enumerable: stays out of JSON and logs
})
it('maps document errors to their own format, else the detected one, and never carries their cause', async () => {
  const pptx = buildPptx({ slides: [{ shapes: '' }] })
  const throwing = (err: DocError) => ({
    pptx: opcReader(async () => {
      throw err
    }),
  })
  const part = 'ppt/slides/slide1.xml'
  const corrupt = asFailure(
    await runExtract(
      pptx,
      {},
      throwing(new DocError('CORRUPT', 'bad', { part, cause: new Error('x') })),
      'js-officeparser',
    ),
  )
  expect(corrupt).toMatchObject({ format: 'pptx', error: { code: 'CORRUPT', message: 'bad', part } })
  expect('cause' in corrupt.error).toBe(false)
  const zipError = new DocError('CORRUPT', 'overlap', { part, format: 'zip' })
  expect(await runExtract(pptx, {}, throwing(zipError), 'js-officeparser')).toMatchObject({ format: 'zip' })
  const limit = new DocError('LIMIT_EXCEEDED', 'too big', { limit: 'maxTotalBytes' })
  expect(asFailure(await runExtract(pptx, {}, throwing(limit), 'js-officeparser')).error).toEqual({
    code: 'LIMIT_EXCEEDED',
    message: 'too big',
    limit: 'maxTotalBytes',
  })
})
it('every result after detection names the input format', async () => {
  const ok = await extract(minimalDocx())
  expect(Object.keys(ok).slice(0, 3)).toEqual(['status', 'format', 'inputFormat'])
  expect(ok).toMatchObject({ format: 'docx', inputFormat: 'docx' })
  const legacy = asFailure(await extract(cfb({ WordDocument: fib(false) })))
  expect(Object.keys(legacy).slice(0, 4)).toEqual(['status', 'format', 'inputFormat', 'error'])
  expect(legacy).toMatchObject({ format: 'doc', inputFormat: 'doc', error: { code: 'UNSUPPORTED_FORMAT' } })
  expect(await extract(cfb({ Workbook: xlsWb(true) }))).toMatchObject({
    inputFormat: 'xls',
    error: { code: 'ENCRYPTED' },
  })
  expect('inputFormat' in (await extract(enc('%PDF-1.4')))).toBe(false)
  expect('inputFormat' in (await extract(minimalDocx().subarray(0, -10)))).toBe(false) // detection fails: broken end of central directory
})
it('names the original input when a converter is used', async () => {
  const r = await extract(cfb({ WordDocument: fib(false) }), { convert: async () => minimalDocx() })
  expect(r).toMatchObject({ status: 'ok', format: 'docx', inputFormat: 'doc', conversion: { from: 'doc', to: 'docx' } })
})
describe('inputFormat on failures after detection', () => {
  const doc = () => cfb({ WordDocument: fib(false) })
  it('keeps the original input format when the converter throws, returns junk or a detached buffer', async () => {
    const detached = new Uint8Array(8)
    structuredClone(detached.buffer, { transfer: [detached.buffer] })
    for (const convert of [
      (async () => {
        throw new Error('boom')
      }) as Converter,
      (async () => 'nope') as unknown as Converter,
      (async () => detached) as Converter,
    ]) {
      const r = asFailure(await extract(doc(), { convert }))
      expect(r).toMatchObject({ format: 'doc', inputFormat: 'doc', error: { code: 'CONVERSION_FAILED' } })
      expect(Object.keys(r).slice(0, 3)).toEqual(['status', 'format', 'inputFormat'])
    }
  })
  it('keeps the original input format when the converter returns a file of the wrong format', async () => {
    const convert: Converter = async () => buildPptx({ slides: [{ shapes: '' }] })
    const r = asFailure(await extract(doc(), { convert }))
    expect(r).toMatchObject({
      format: 'doc',
      inputFormat: 'doc',
      conversion: { from: 'doc', to: 'docx' },
      error: { code: 'CONVERSION_FAILED' },
    })
  })
  it('keeps the original input format when the converter returns null', async () => {
    const r = asFailure(await extract(doc(), { convert: async () => null }))
    expect(r).toMatchObject({ format: 'doc', inputFormat: 'doc', error: { code: 'UNSUPPORTED_FORMAT' } })
  })
  it('names the input format on a CORRUPT or LIMIT_EXCEEDED result of a native read', async () => {
    const bad = zip({
      '[Content_Types].xml': ctFor('word/document.xml', DOCX_MAIN.replace('document.main', 'template.main')),
      'word/document.xml': '<w:document',
    })
    expect(asFailure(await extract(bad))).toMatchObject({
      format: 'docx',
      inputFormat: 'dotx',
      error: { code: 'CORRUPT' },
    })
    const limited = await extract(minimalDocx(), { limits: { maxXmlDepth: 2 } })
    expect(limited).toMatchObject({ status: 'error', error: { code: 'LIMIT_EXCEEDED', limit: 'maxXmlDepth' } })
    expect(limited).toHaveProperty('inputFormat', 'docx')
  })
  it('gives pdf, a plain zip and unknown bytes no inputFormat key', async () => {
    for (const bytes of [enc('%PDF-1.4'), zip({ a: 'b' }), enc('plain text')])
      expect('inputFormat' in (await extract(bytes))).toBe(false)
  })
})
it('A5: the result never reflects options or hooks', async () => {
  const r = await runExtract(
    buildPptx({ slides: [{ shapes: '' }] }),
    { convert: async () => null, include: { hidden: true } },
    R,
    'js-officeparser',
  )
  expect(Object.keys(r).sort()).toEqual([
    'blocks',
    'format',
    'hidden',
    'inputFormat',
    'metadata',
    'stats',
    'status',
    'text',
    'version',
    'warnings',
  ])
})
it('readSecondary rolls back skipped parts, treats StopReading as done, never skips ZIP-structural or limit errors', async () => {
  const out = new ResultBuilder('pptx', resolveOptions({}))
  const para = (text: string) => ({
    kind: 'paragraph' as const,
    text,
    path: [],
    source: { format: 'pptx' as const, slide: 1, hidden: false, part: 'slide' as const },
  })
  expect(
    await readSecondary(out, 'p0', async () => {
      out.add(para('kalır'))
    }),
  ).toBe(true)
  expect(
    await readSecondary(out, 'p1', async () => {
      out.add(para('yarım'))
      throw new DocError('CORRUPT', 'bad xml', { part: 'p1' })
    }),
  ).toBe(false)
  expect(
    await readSecondary(out, 'p4', async () => {
      throw new StopReading()
    }),
  ).toBe(true)
  await expect(
    readSecondary(out, 'p2', async () => {
      throw new DocError('CORRUPT', 'overlap', { part: 'p2', format: 'zip' })
    }),
  ).rejects.toMatchObject({ format: 'zip' })
  await expect(
    readSecondary(out, 'p3', async () => {
      throw new DocError('LIMIT_EXCEEDED', 'x', { limit: 'maxEntryBytes' })
    }),
  ).rejects.toMatchObject({ code: 'LIMIT_EXCEEDED' })
  const s2 = new ResultBuilder('pptx', resolveOptions({ limits: { maxBlocks: 1 } }))
  s2.add(para('a'))
  s2.add(para('b'))
  const fn = vi.fn(async () => {})
  expect(await readSecondary(s2, 'pX', fn)).toBe(true)
  expect(fn).not.toHaveBeenCalled() // once the output has stopped, no part is read
  const r = out.finish({})
  expect(r.text).toBe('kalır')
  expect(r.warnings).toEqual([{ code: 'PART_SKIPPED', message: expect.stringContaining('bad xml'), part: 'p1' }])
})
it('readSecondary rejects with signal.reason once the signal is aborted, whatever the part threw', async () => {
  const c = new AbortController()
  const reason = new Error('timeout')
  const out = new ResultBuilder('pptx', resolveOptions({ signal: c.signal }))
  await expect(
    readSecondary(out, 'p1', async () => {
      c.abort(reason)
      throw new DocError('CORRUPT', 'bad xml', { part: 'p1' })
    }),
  ).rejects.toBe(reason)
  expect(out.finish({}).warnings).toEqual([])
})
it('readRelsOrSkip turns an unreadable rels part into Rels.EMPTY and one PART_SKIPPED; other errors pass through', async () => {
  const c = ctx()
  const bytes = buildPptx({
    slides: [{ shapes: '' }, { shapes: '' }],
    extra: { 'ppt/slides/_rels/slide2.xml.rels': '<broken' },
  })
  const pkg = await openPackage(await readZip(await toSource(bytes, 1e9), c), c)
  const out = new ResultBuilder('pptx', c.opts)
  // The layout relationship is not followed: only its Id is kept.
  expect((await readRelsOrSkip(pkg, out, 'ppt/slides/slide1.xml')).length).toBe(1)
  expect(await readRelsOrSkip(pkg, out, 'ppt/slides/slide2.xml')).toBe(Rels.EMPTY)
  expect(await readRelsOrSkip(pkg, out, 'ppt/slides/slide2.xml')).toBe(Rels.EMPTY)
  expect(await readRelsOrSkip(pkg, out, 'ppt/slides/slide9.xml')).toBe(Rels.EMPTY) // no rels part: nothing to skip
  const r = out.finish({})
  expect([r.status, r.warnings.map((w) => [w.code, w.part])]).toEqual([
    'partial',
    [['PART_SKIPPED', 'ppt/slides/_rels/slide2.xml.rels']],
  ])
  // A security limit is never skipped.
  const deep = `<Relationships xmlns="http://schemas.openxmlformats.org/package/2006/relationships">${'<x>'.repeat(600)}${'</x>'.repeat(600)}</Relationships>`
  const tooDeep = buildPptx({ slides: [{ shapes: '' }], extra: { 'ppt/slides/_rels/slide1.xml.rels': deep } })
  const limited = await openPackage(await readZip(await toSource(tooDeep, 1e9), c), c)
  await expect(
    readRelsOrSkip(limited, new ResultBuilder('pptx', c.opts), 'ppt/slides/slide1.xml'),
  ).rejects.toMatchObject({
    code: 'LIMIT_EXCEEDED',
    limit: 'maxXmlDepth',
  })
})
it('claim holds a part only when the archive has it or its rels part: a part with neither is attempted each time', async () => {
  const c = ctx()
  const bytes = buildPptx({
    slides: [{ shapes: '' }],
    extra: { 'ppt/slides/_rels/slide7.xml.rels': '<x/>', 'ppt/slides/_rels/slideΣ.rels': '<x/>' },
  })
  const pkg = await openPackage(await readZip(await toSource(bytes, 1e9), c), c)
  const seen = new Set<string>()
  // In the archive: held, whatever the spelling it is named by again.
  expect([claim(pkg, 'ppt/slides/slide1.xml', seen), claim(pkg, '/PPT/Slides/Slide1.XML', seen)]).toEqual([true, false])
  // Missing, but its rels part is in the archive (reading it may read them): held as well.
  expect([claim(pkg, 'ppt/slides/slide7.xml', seen), claim(pkg, 'ppt/slides/slide7.xml', seen)]).toEqual([true, false])
  // Neither: no attempt can read it, so none is held, and each attempt fails alike.
  expect([claim(pkg, 'ppt/slides/slide9.xml', seen), claim(pkg, 'ppt/slides/slide9.xml', seen)]).toEqual([true, true])
  expect([...seen]).toEqual(['ppt/slides/slide1.xml', 'ppt/slides/slide7.xml'])
  // A probe holds what it reads in `probed`: later probes skip it, a read into the output does not.
  const probed = new Set<string>()
  expect([
    claim(pkg, 'ppt/slides/slide1.xml', seen, probed),
    claim(pkg, 'ppt/presentation.xml', seen, probed),
    claim(pkg, 'ppt/presentation.xml', seen, probed),
    claim(pkg, 'ppt/slides/slide9.xml', seen, probed),
    claim(pkg, 'ppt/presentation.xml', seen),
  ]).toEqual([false, true, false, true, true])
  expect([[...probed], seen.has('ppt/presentation.xml')]).toEqual([['ppt/presentation.xml'], true])
  // Names that share a key may not share their rels part's key (toLowerCase maps a capital sigma by its context): the
  // spelling without a rels part is not held, the one with it is.
  const sigma = new Set<string>()
  expect([
    claim(pkg, 'ppt/slides/slideς', sigma),
    claim(pkg, 'ppt/slides/slideΣ', sigma),
    claim(pkg, 'ppt/slides/slideς', sigma),
  ]).toEqual([true, true, false])
  expect([...sigma]).toEqual(['ppt/slides/slideς'])
})
it('maps pdf, encrypted and unknown inputs', async () => {
  expect(asFailure(await runExtract(enc('%PDF-1.4'), {}, R, 'js-officeparser')).error).toMatchObject({
    code: 'UNSUPPORTED_FORMAT',
  })
  expect(
    await runExtract(
      cfb({ EncryptionInfo: new Uint8Array(4), EncryptedPackage: new Uint8Array(4) }),
      {},
      R,
      'js-officeparser',
    ),
  ).toMatchObject({ format: 'encrypted-ooxml', error: { code: 'ENCRYPTED' } })
  expect(await runExtract(new Uint8Array([1, 2, 3]), {}, R, 'js-officeparser')).toMatchObject({
    format: 'unknown',
    error: { code: 'UNSUPPORTED_FORMAT', message: 'Unrecognized file format.' },
  })
})
it('maps every convertible format to its natural target', () => {
  expect(NATURAL_TARGET).toEqual({
    doc: 'docx',
    rtf: 'docx',
    odt: 'docx',
    xls: 'xlsx',
    xlsb: 'xlsx',
    ods: 'xlsx',
    ppt: 'pptx',
    odp: 'pptx',
  })
})
describe('convert hook', () => {
  const ppt = () => pptFile(false)
  it('calls the converter once with the natural target and maxBytes', async () => {
    const convert = vi.fn<Converter>(async () => buildPptx({ slides: [{ shapes: '' }] }))
    const r = await runExtract(ppt(), { convert }, R, 'js-officeparser')
    expect(convert).toHaveBeenCalledTimes(1)
    expect(convert.mock.calls[0]?.[0]).toMatchObject({ from: 'ppt', to: 'pptx', maxBytes: 104857600 })
    expect(r).toMatchObject({ status: 'ok', format: 'pptx', conversion: { from: 'ppt', to: 'pptx' } })
  })
  it('passes the original bytes, native: false when the format has no native reader, and the signal only when one is given', async () => {
    const input = ppt()
    const convert = vi.fn<Converter>(async () => null)
    await runExtract(input, { convert }, R, 'js-officeparser')
    const signal = new AbortController().signal
    await runExtract(input, { convert, signal }, R, 'js-officeparser')
    const [first, second] = convert.mock.calls.map(([file]) => file)
    expect(Object.keys(first ?? {})).toEqual(['bytes', 'from', 'to', 'maxBytes', 'native'])
    expect(Object.keys(second ?? {})).toEqual(['bytes', 'from', 'to', 'maxBytes', 'signal', 'native'])
    expect(first).toMatchObject({ bytes: input, native: false })
    expect(second?.signal).toBe(signal)
  })
  it('rejects a signal without removeEventListener with a TypeError, and leaves no unhandled rejection', async () => {
    const seen: unknown[] = []
    const onUnhandled = (e: unknown) => seen.push(e)
    process.on('unhandledRejection', onUnhandled)
    try {
      const convert: Converter = async () => new Uint8Array(0)
      const signal = { aborted: false, addEventListener() {} } as unknown as AbortSignal
      await expect(extract(ppt(), { signal, convert })).rejects.toThrow(TypeError)
      await new Promise((r) => setTimeout(r, 20))
      expect(seen).toEqual([])
    } finally {
      process.off('unhandledRejection', onUnhandled)
    }
  })
  describe('D04: the converter races the signal', () => {
    it('rejects with signal.reason while a converter that ignores the signal still runs', async () => {
      const c = new AbortController()
      const reason = new Error('stop')
      const convert = vi.fn<Converter>(() => {
        setTimeout(() => c.abort(reason), 10)
        return new Promise<never>(() => {})
      })
      await expect(runExtract(ppt(), { convert, signal: c.signal }, R, 'js-officeparser')).rejects.toBe(reason)
      expect(convert).toHaveBeenCalledTimes(1)
    })
    it('leaves no unhandled rejection when the converter fails after the abort', async () => {
      const c = new AbortController()
      const reason = new Error('stop')
      let fail = () => {}
      const convert: Converter = () =>
        new Promise((_, reject) => {
          fail = () => reject(new Error('late'))
          setTimeout(() => c.abort(reason), 10)
        })
      await expect(runExtract(ppt(), { convert, signal: c.signal }, R, 'js-officeparser')).rejects.toBe(reason)
      fail()
      await new Promise((r) => setTimeout(r, 20)) // vitest fails the run on an unhandled rejection
    })
    it('still maps a converter that throws synchronously to CONVERSION_FAILED', async () => {
      const boom = new Error('sync')
      const convert = (() => {
        throw boom
      }) as Converter
      const signal = new AbortController().signal
      const r = asFailure(await runExtract(ppt(), { convert, signal }, R, 'js-officeparser'))
      expect(r.error.code).toBe('CONVERSION_FAILED')
      expect(r.error.cause).toBe(boom)
    })
  })
  it('D19: a converter returning a view of a detached buffer gives CONVERSION_FAILED, not INTERNAL', async () => {
    const convert: Converter = async () => {
      const out = buildPptx({ slides: [{ shapes: '' }] })
      const buffer = out.buffer as ArrayBuffer
      structuredClone(buffer, { transfer: [buffer] })
      return out
    }
    const r = asFailure(await runExtract(ppt(), { convert }, R, 'js-officeparser'))
    expect(r).toMatchObject({
      format: 'ppt',
      conversion: { from: 'ppt', to: 'pptx' },
      error: { code: 'CONVERSION_FAILED', message: 'The converter returned a detached buffer.' },
    })
  })
  it.each([
    ['null', async () => null, { code: 'UNSUPPORTED_FORMAT' }, 'ppt'],
    [
      'throws',
      async () => {
        throw new Error('soffice died')
      },
      { code: 'CONVERSION_FAILED' },
      'ppt',
    ],
    ['wrong format', async () => minimalDocx(), { code: 'CONVERSION_FAILED' }, 'ppt'],
    ['corrupt output', async () => buildPptx({ slides: [{ shapes: '' }] }).subarray(0, 50), { code: 'CORRUPT' }, 'zip'],
  ])('maps converter result: %s', async (_, convert, error, format) => {
    const r = await runExtract(ppt(), { convert }, R, 'js-officeparser')
    expect(r).toMatchObject({ status: 'error', format, error })
    if (error.code === 'UNSUPPORTED_FORMAT') expect(r).not.toHaveProperty('conversion')
    else expect(r).toMatchObject({ conversion: { from: 'ppt', to: 'pptx' } })
  })
  it('keeps the error the converter threw as a hidden cause', async () => {
    const died = new Error('soffice died')
    const r = asFailure(
      await runExtract(
        ppt(),
        {
          convert: async () => {
            throw died
          },
        },
        R,
        'js-officeparser',
      ),
    )
    expect(r.error.cause).toBe(died)
    expect(Object.keys(r.error)).not.toContain('cause')
    expect(JSON.stringify(r)).not.toContain('soffice died')
  })
  it('fails the conversion when the converter returns something other than bytes or null', async () => {
    const convert = async () => undefined as unknown as null
    const r = asFailure(await runExtract(ppt(), { convert }, R, 'js-officeparser'))
    expect(r).toMatchObject({
      format: 'ppt',
      error: { code: 'CONVERSION_FAILED' },
      conversion: { from: 'ppt', to: 'pptx' },
    })
    expect(r.error.cause).toBeInstanceOf(TypeError)
  })
  it('fails the conversion when the converter returns another format, with no cause', async () => {
    const r = asFailure(await runExtract(ppt(), { convert: async () => minimalDocx() }, R, 'js-officeparser'))
    expect(r).toMatchObject({
      format: 'ppt',
      error: {
        code: 'CONVERSION_FAILED',
        message: "The converter returned a file that is not PPTX (detected format: 'docx').",
      },
      conversion: { from: 'ppt', to: 'pptx' },
    })
    expect('cause' in r.error).toBe(false)
  })
  it('rejects converter output larger than maxInputBytes', async () => {
    const input = ppt()
    const convert = vi.fn<Converter>(async () => new Uint8Array(input.length + 1))
    const r = await runExtract(input, { convert, limits: { maxInputBytes: input.length } }, R, 'js-officeparser')
    expect(convert).toHaveBeenCalledTimes(1)
    expect(convert.mock.calls[0]?.[0].maxBytes).toBe(input.length)
    // The converted bytes go through toSource like any input: an oversized one is not detected, so 'unknown'.
    expect(r).toMatchObject({
      status: 'error',
      format: 'unknown',
      error: { code: 'LIMIT_EXCEEDED', limit: 'maxInputBytes' },
      conversion: { from: 'ppt', to: 'pptx' },
    })
  })
  it('reads the converted file with a fresh byte budget', async () => {
    const input = ppt()
    const pptx = buildPptx({ slides: [{ shapes: '' }] })
    const cfbNeeds = await leastBudget(input)
    const pptxNeeds = await leastBudget(pptx)
    expect(Math.min(cfbNeeds, pptxNeeds)).toBeGreaterThan(0)
    // A shared budget would need the sum of both.
    const maxTotalBytes = Math.max(cfbNeeds, pptxNeeds)
    const r = await runExtract(input, { convert: async () => pptx, limits: { maxTotalBytes } }, R, 'js-officeparser')
    expect(r.status).toBe('ok')
  })
  it('never converts encrypted legacy files or targets the entry cannot read', async () => {
    const convert = vi.fn<Converter>(async () => null)
    expect(
      asFailure(await runExtract(cfb({ WordDocument: fib(true) }), { convert }, R, 'js-officeparser')).error.code,
    ).toBe('ENCRYPTED')
    for (const writeProtect of [undefined, 'before', 'after'] as const)
      expect(
        asFailure(await runExtract(cfb({ Workbook: xlsWb(true, writeProtect) }), { convert }, R, 'js-officeparser')),
      ).toMatchObject({ format: 'xls', error: { code: 'ENCRYPTED' } })
    expect(
      asFailure(await runExtract(cfb({ WordDocument: fib(false) }), { convert }, R, 'js-officeparser/pptx')).error,
    ).toMatchObject({
      code: 'UNSUPPORTED_FORMAT',
      message: 'DOC files are converted to DOCX, which this entry point cannot read.',
    })
    expect(
      asFailure(await runExtract(cfb({ WordDocument: fib(false) }), { convert }, R, 'js-officeparser')).error.message,
    ).toBe(
      'DOC files are converted to DOCX, which this entry point cannot read. Native DOC support is planned for 2.6.0.',
    )
    expect(convert).not.toHaveBeenCalled()
  })
  it.each([
    ['PPT', () => pptFile(true), 'ppt'],
    ['ODP', () => encryptedOdf('application/vnd.oasis.opendocument.presentation'), 'odp'],
  ])('never converts an encrypted %s, though the entry reads its target', async (_, input, format) => {
    const convert = vi.fn<Converter>()
    const r = await runExtract(input(), { convert }, R, 'js-officeparser')
    expect(r).toMatchObject({ status: 'error', format, error: { code: 'ENCRYPTED' } })
    expect(r).not.toHaveProperty('conversion')
    expect(convert).not.toHaveBeenCalled()
  })
  it('rejects with signal.reason when the converter throws after an abort', async () => {
    const c = new AbortController()
    const reason = new Error('timeout')
    const convert = vi.fn<Converter>(async () => {
      c.abort(reason)
      throw new DOMException('aborted', 'AbortError')
    })
    await expect(runExtract(ppt(), { convert, signal: c.signal }, R, 'js-officeparser')).rejects.toBe(reason)
  })
  it('rejects with signal.reason when aborted while the converter runs', async () => {
    const c = new AbortController()
    const reason = new Error('timeout')
    const convert = vi.fn<Converter>(async () => {
      c.abort(reason)
      return buildPptx({ slides: [{ shapes: '' }] })
    })
    await expect(runExtract(ppt(), { convert, signal: c.signal }, R, 'js-officeparser')).rejects.toBe(reason)
  })
  it('never starts the converter when aborted while the input is read for it', async () => {
    const c = new AbortController()
    const reason = new Error('timeout')
    const blob = new Blob([ppt()])
    const slice = blob.slice.bind(blob)
    // Detection reads ranges; only the converter's argument is the whole file. That read finishes after the abort.
    vi.spyOn(blob, 'slice').mockImplementation((start, end) => {
      const part = slice(start, end)
      if (start !== 0 || end !== blob.size) return part
      return {
        arrayBuffer: async () => {
          c.abort(reason)
          return part.arrayBuffer()
        },
      } as unknown as Blob
    })
    const convert = vi.fn<Converter>(async () => null)
    await expect(runExtract(blob, { convert, signal: c.signal }, R, 'js-officeparser')).rejects.toBe(reason)
    expect(convert).not.toHaveBeenCalled()
  })
  it('rejects with signal.reason when aborted while the converter runs, even when it returns null', async () => {
    const c = new AbortController()
    const reason = new Error('timeout')
    const convert = vi.fn<Converter>(async () => {
      c.abort(reason)
      return null
    })
    await expect(runExtract(ppt(), { convert, signal: c.signal }, R, 'js-officeparser')).rejects.toBe(reason)
  })
})
it('extractText throws ExtractError on failure', async () => {
  await expect(runExtractText(enc('%PDF-1.4'), {}, R, 'js-officeparser')).rejects.toMatchObject({
    name: 'ExtractError',
    code: 'UNSUPPORTED_FORMAT',
    format: 'pdf',
  })
  expect(await runExtractText(buildPptx({ slides: [{ shapes: '' }] }), {}, R, 'js-officeparser')).toBe(
    'ppt/presentation.xml',
  )
})
it('the root entry point exposes extract and extractText', async () => {
  expect(await extract(enc('%PDF-1.4'))).toMatchObject({
    status: 'error',
    format: 'pdf',
    error: {
      code: 'UNSUPPORTED_FORMAT',
      message: 'PDF is not supported. js-officeparser reads DOCX, XLSX and PPTX files.',
    },
  })
  await expect(extractText(enc('%PDF-1.4'))).rejects.toMatchObject({ name: 'ExtractError', format: 'pdf' })
})
it('a DOC converted to DOCX is read at the root (convert hook)', async () => {
  const convert = vi.fn<Converter>(async () => buildDocx({ body: w.para('Çevrildi') }))
  expect(await extract(cfb({ WordDocument: fib(false) }), { convert })).toMatchObject({
    status: 'ok',
    text: 'Çevrildi',
    conversion: { from: 'doc', to: 'docx' },
  })
  expect(convert).toHaveBeenCalledWith(expect.objectContaining({ from: 'doc', to: 'docx' }))
})
it.each([
  ['DOC', () => cfb({ WordDocument: fib(false) }), '2.6.0'],
  ['RTF', () => enc('{\\rtf1 x}'), '2.10.0'],
  [
    'ODT',
    () => zip({ mimetype: 'application/vnd.oasis.opendocument.text', 'content.xml': '<x/>' }, { level: 0 }),
    '2.9.0',
  ],
] as const)('a %s without convert gets the a2 message and its native hint at the root', async (f, input, v) => {
  expect(asFailure(await extract(input())).error).toEqual({
    code: 'UNSUPPORTED_FORMAT',
    message: `${A2(f)} Native ${f} support is planned for ${v}.`,
  })
})
it.each([
  [{ pptx: fakeReader }, 'js-officeparser/pptx', 'PDF is not supported. js-officeparser/pptx reads PPTX files.'],
  [
    { xlsx: fakeReader, pptx: fakeReader },
    'js-officeparser',
    'PDF is not supported. js-officeparser reads XLSX and PPTX files.',
  ],
  [
    { pptx: fakeReader, docx: fakeReader },
    'js-officeparser',
    'PDF is not supported. js-officeparser reads DOCX and PPTX files.',
  ],
  [
    { pptx: fakeReader, xlsx: fakeReader, docx: fakeReader },
    'js-officeparser',
    'PDF is not supported. js-officeparser reads DOCX, XLSX and PPTX files.',
  ],
  [
    { docx: fakeReader, xlsx: fakeReader, pptx: fakeReader },
    'js-officeparser',
    'PDF is not supported. js-officeparser reads DOCX, XLSX and PPTX files.',
  ],
] as const)('the PDF message names the formats the entry point reads (%#)', async (readers, entry, message) => {
  expect(asFailure(await runExtract(enc('%PDF-1.4'), {}, readers, entry)).error.message).toBe(message)
})
it('parallel calls share no state', async () => {
  const inputs = Array.from({ length: 8 }, () => buildPptx({ slides: [{ shapes: '' }] }))
  const rs = await Promise.all(inputs.map((i) => runExtract(i, {}, R, 'js-officeparser')))
  expect(new Set(rs.map((r) => JSON.stringify(r))).size).toBe(1)
})

describe('native support hints (roadmap §5.2)', () => {
  it.each([
    ['xls', ' Native XLS support is planned for 2.5.0.'],
    ['doc', ' Native DOC support is planned for 2.6.0.'],
    ['ppt', ' Native PPT support is planned for 2.7.0.'],
    ['ods', ' Native ODS support is planned for 2.8.0.'],
    ['odt', ' Native ODT support is planned for 2.9.0.'],
    ['odp', ' Native ODP support is planned for 2.9.0.'],
    ['rtf', ' Native RTF support is planned for 2.10.0.'],
  ] as const)('at the root, %s', (from, hint) => expect(nativeHint(from, 'js-officeparser')).toBe(hint))
  it('is empty on a subpath and for a format the map no longer lists', () => {
    expect(nativeHint('ppt', 'js-officeparser/pptx')).toBe('')
    expect(nativeHint('ppt', 'js-officeparser', {})).toBe('')
  })
  it('case b gives the native hint at the root, and names the root as native reader on a subpath', () => {
    expect(targetUnreadableMessage('xls', 'js-officeparser')).toBe(
      'XLS files are converted to XLSX, which this entry point cannot read. Native XLS support is planned for 2.5.0.',
    )
    expect(targetUnreadableMessage('xls', 'js-officeparser', {})).toBe(
      'XLS files are converted to XLSX, which this entry point cannot read.',
    )
    expect(targetUnreadableMessage('xls', 'js-officeparser/pptx')).toBe(
      'XLS files are converted to XLSX, which this entry point cannot read.',
    )
    expect(targetUnreadableMessage('xls', 'js-officeparser/pptx', {})).toBe(
      'XLS files are converted to XLSX, which this entry point cannot read. The js-officeparser entry point reads them natively.',
    )
  })
})
const ALL = { pptx: fakeReader, docx: fakeReader, xlsx: fakeReader }
const A2 = (f: string) =>
  `This is a legacy or OpenDocument file (${f}). Pass options.convert to read it, for example with the LibreOffice converter from js-officeparser/libreoffice.`
it.each([
  ['PPT', () => pptFile(false), 'js-officeparser', ' Native PPT support is planned for 2.7.0.'],
  ['PPT', () => pptFile(false), 'js-officeparser/pptx', ''],
  ['DOC', () => cfb({ WordDocument: fib(false) }), 'js-officeparser', ' Native DOC support is planned for 2.6.0.'],
  ['DOC', () => cfb({ WordDocument: fib(false) }), 'js-officeparser/docx', ''],
  ['XLS', () => cfb({ Workbook: xlsWb(false) }), 'js-officeparser', ' Native XLS support is planned for 2.5.0.'],
  ['XLS', () => cfb({ Workbook: xlsWb(false) }), 'js-officeparser/xlsx', ''],
] as const)('a2 (2.3.0): %s at %s without convert', async (f, input, entry, native) => {
  const r = asFailure(await runExtract(input(), {}, ALL, entry))
  expect(r.error).toMatchObject({ code: 'UNSUPPORTED_FORMAT', message: A2(f) + native })
})

describe('native XLSB at the root (a3)', () => {
  const XLSB = minimalXlsb()
  const XLS = cfb({ Workbook: xlsWb(false) })
  it.each([
    [
      viaXlsx,
      XLSB,
      undefined,
      'This entry point (js-officeparser/xlsx) reads XLSB files only through options.convert; the js-officeparser entry point reads them natively.',
    ],
    [
      viaPptx,
      XLSB,
      undefined,
      'XLSB files are converted to XLSX, which this entry point cannot read. The js-officeparser entry point reads them natively.',
    ],
    [
      viaDocx,
      XLSB,
      undefined,
      'XLSB files are converted to XLSX, which this entry point cannot read. The js-officeparser entry point reads them natively.',
    ],
    [viaXlsx, XLSB, async () => null, 'The converter could not convert the XLSB file.'],
    [
      viaXlsx,
      XLS,
      undefined,
      'This is a legacy or OpenDocument file (XLS). Pass options.convert to read it, for example with the LibreOffice converter from js-officeparser/libreoffice.',
    ],
    [
      extract,
      XLS,
      undefined,
      'This is a legacy or OpenDocument file (XLS). Pass options.convert to read it, for example with the LibreOffice converter from js-officeparser/libreoffice. Native XLS support is planned for 2.5.0.',
    ],
    [viaPptx, XLS, undefined, 'XLS files are converted to XLSX, which this entry point cannot read.'],
  ] as const)('message %#', async (fn, input, convert, message) => {
    const r = asFailure(await fn(input, convert === undefined ? {} : { convert }))
    expect(r.error).toEqual({ code: 'UNSUPPORTED_FORMAT', message })
  })
  it('the root PDF message still names only DOCX, XLSX and PPTX', async () => {
    expect(asFailure(await extract(enc('%PDF-1.4'))).error.message).toBe(
      'PDF is not supported. js-officeparser reads DOCX, XLSX and PPTX files.',
    )
  })
  it('NATIVE_PLANNED no longer lists xlsb', () => expect('xlsb' in NATIVE_PLANNED).toBe(false))
})
