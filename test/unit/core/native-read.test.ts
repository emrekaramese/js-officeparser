import { beforeEach, describe, expect, it, vi } from 'vitest'
import { DocError } from '../../../src/api/errors.ts'
import { DEFAULT_LIMITS } from '../../../src/api/limits.ts'
import type { Converter, ExtractOptions } from '../../../src/api/types.ts'
import { StopReading, type TextBlock } from '../../../src/core/result.ts'
import { type DocumentReader, type EntryName, opcReader, type Readers, runExtract } from '../../../src/core/run.ts'
import { asFailure, asSuccess, minimalDocx, minimalXlsb, minimalXlsx } from '../../helpers/common.ts'

const PARA = (text: string): TextBlock =>
  ({
    kind: 'paragraph',
    text,
    path: [],
    source: { format: 'xlsx', sheet: 'S', sheetNumber: 1, hidden: false, part: 'drawing' },
  }) as TextBlock

const order: string[] = []
const native: DocumentReader = {
  async metadata() {
    order.push('metadata')
    return { title: 'yerel' }
  },
  async content(_input, out) {
    order.push('content')
    out.add(PARA('yerel okuma'))
  },
}
const xlsx = opcReader(async (_pkg, main, out) => {
  out.add(PARA(`dönüştürülmüş ${main}`))
})
const ROOT: Readers = { xlsx, xlsb: native }
const SUB: Readers = { xlsx }
const run = (readers: Readers, opts?: ExtractOptions, entry: EntryName = 'js-officeparser') =>
  runExtract(minimalXlsb(), opts, readers, entry)

beforeEach(() => {
  order.length = 0
})

const corrupt: DocumentReader = {
  ...native,
  async content() {
    throw new DocError('CORRUPT', 'bozuk', { part: 'xl/workbook.bin' })
  },
}
const BROKEN: Readers = { xlsx, xlsb: corrupt }
const transfers: Converter = async (file) => {
  const buffer = file.bytes.buffer as ArrayBuffer
  structuredClone(buffer, { transfer: [buffer] })
  return null
}
const NO_FILE: ReadonlyArray<readonly [string, Converter, string]> = [
  ['returns null', async () => null, 'The converter returned no file.'],
  [
    'throws',
    async () => {
      throw new Error('soffice')
    },
    'The converter failed: soffice',
  ],
  [
    'returns neither a file nor null',
    (async () => 42) as unknown as Converter,
    'The converter returned neither a file nor null.',
  ],
  [
    'returns a file of another format',
    async () => minimalDocx(),
    "The converter returned a file that is not XLSX (detected format: 'docx').",
  ],
]

describe('converter rule v2', () => {
  it('row 2: reads natively and never calls the converter', async () => {
    const convert = vi.fn<Converter>(async () => minimalXlsx())
    const r = asSuccess(await run(ROOT, { convert }))
    expect(convert).not.toHaveBeenCalled()
    expect(order).toEqual(['metadata', 'content'])
    expect(r).toMatchObject({ status: 'ok', format: 'xlsx', inputFormat: 'xlsb', text: 'yerel okuma', warnings: [] })
    expect('conversion' in r).toBe(false)
  })
  it('row 2a: a CORRUPT native failure goes to the converter once, with native: false; the result is partial and says why', async () => {
    const convert = vi.fn<Converter>(async () => minimalXlsx())
    const r = await run(BROKEN, { convert })
    expect(convert).toHaveBeenCalledOnce()
    expect(convert.mock.calls[0]?.[0]).toMatchObject({
      from: 'xlsb',
      to: 'xlsx',
      native: false,
      maxBytes: DEFAULT_LIMITS.maxInputBytes,
    })
    expect(r).toMatchObject({
      status: 'partial',
      format: 'xlsx',
      inputFormat: 'xlsb',
      text: 'dönüştürülmüş xl/workbook.xml',
      conversion: { from: 'xlsb', to: 'xlsx' },
      warnings: [
        {
          code: 'PART_SKIPPED',
          part: 'xl/workbook.bin',
          message:
            'The file could not be read natively (bozuk); it was read through options.convert instead, so content may be missing',
        },
      ],
    })
  })
  it.each(NO_FILE)(
    'row 2a: a converter that %s leaves the native failure as the result, with a warning',
    async (_how, convert, reason) => {
      const r = asFailure(await run(BROKEN, { convert }))
      expect(r).toMatchObject({
        status: 'error',
        format: 'xlsb',
        inputFormat: 'xlsb',
        error: { code: 'CORRUPT', message: 'bozuk', part: 'xl/workbook.bin' },
        warnings: [{ code: 'CONVERSION_SKIPPED', message: reason }],
      })
      expect('conversion' in r).toBe(false)
    },
  )
  it('row 2b: a native failure that is not CORRUPT never reaches the converter', async () => {
    const convert = vi.fn<Converter>(async () => minimalXlsx())
    for (const code of ['LIMIT_EXCEEDED', 'ENCRYPTED'] as const) {
      const failing: DocumentReader = {
        ...native,
        async content() {
          throw new DocError(code, 'x', { part: 'p' })
        },
      }
      expect(asFailure(await run({ xlsx, xlsb: failing }, { convert })).error.code).toBe(code)
    }
    expect(asFailure(await run(BROKEN)).error.code).toBe('CORRUPT')
    expect(convert).not.toHaveBeenCalled()
  })
  it('row 3: convertFirst calls the converter first, with native: true, and reads its file', async () => {
    const convert = vi.fn<Converter>(async () => minimalXlsx())
    const r = await run(ROOT, { convert, convertFirst: true })
    expect(convert.mock.calls[0]?.[0]).toMatchObject({ native: true })
    expect(r).toMatchObject({
      status: 'ok',
      text: 'dönüştürülmüş xl/workbook.xml',
      conversion: { from: 'xlsb', to: 'xlsx' },
      warnings: [],
    })
    expect(order).toEqual([])
  })
  it.each([
    ...NO_FILE,
    ['transfers its input and returns null', transfers, 'The converter returned no file.'],
    [
      'clears file.bytes and returns null',
      (async (file: { bytes?: unknown }) => {
        file.bytes = undefined
        return null
      }) as unknown as Converter,
      'The converter returned no file.',
    ],
  ] as const)(
    'row 3: a converter that %s leaves the file to the native reader, with a warning',
    async (_how, convert, reason) => {
      const r = asSuccess(await run(ROOT, { convert, convertFirst: true }))
      expect(r).toMatchObject({
        status: 'ok',
        format: 'xlsx',
        inputFormat: 'xlsb',
        text: 'yerel okuma',
        warnings: [{ code: 'CONVERSION_SKIPPED', message: reason }],
      })
      expect('conversion' in r).toBe(false)
      expect(order).toEqual(['metadata', 'content'])
    },
  )
  it('row 3: when the native reader then fails, its failure keeps the warning', async () => {
    const r = asFailure(await run(BROKEN, { convert: async () => null, convertFirst: true }))
    expect(r).toMatchObject({
      status: 'error',
      format: 'xlsb',
      inputFormat: 'xlsb',
      error: { code: 'CORRUPT', message: 'bozuk', part: 'xl/workbook.bin' },
      warnings: [{ code: 'CONVERSION_SKIPPED', message: 'The converter returned no file.' }],
    })
    expect('conversion' in r).toBe(false)
  })
  it('row 4: without a native reader the converter decides, as before; a null leaves a warning', async () => {
    const declines = vi.fn<Converter>(async () => null)
    const none = asFailure(await run(SUB, { convert: declines }, 'js-officeparser/xlsx'))
    expect(declines.mock.calls[0]?.[0]).toMatchObject({ native: false })
    expect(none).toMatchObject({
      format: 'xlsb',
      inputFormat: 'xlsb',
      error: { code: 'UNSUPPORTED_FORMAT', message: 'The converter could not convert the XLSB file.' },
      warnings: [{ code: 'CONVERSION_SKIPPED', message: 'The converter returned no file.' }],
    })
    const failed = asFailure(
      await run(
        SUB,
        {
          convert: async () => {
            throw new Error('soffice')
          },
        },
        'js-officeparser/xlsx',
      ),
    )
    expect(failed).toMatchObject({
      error: { code: 'CONVERSION_FAILED' },
      conversion: { from: 'xlsb', to: 'xlsx' },
      warnings: [],
    })
    expect(await run(SUB, { convert: async () => minimalXlsx() }, 'js-officeparser/xlsx')).toMatchObject({
      status: 'ok',
      text: 'dönüştürülmüş xl/workbook.xml',
      conversion: { from: 'xlsb', to: 'xlsx' },
    })
  })
  it('N-14: an entry point that reads the file natively reads it whatever target it lacks', async () => {
    const convert = vi.fn<Converter>(async () => minimalXlsx())
    for (const convertFirst of [false, true])
      expect(await run({ xlsb: native }, { convert, convertFirst })).toMatchObject({
        status: 'ok',
        text: 'yerel okuma',
      })
    expect(convert).not.toHaveBeenCalled()
  })
  it('StopReading from the native reader is a normal end', async () => {
    const stops: DocumentReader = {
      ...native,
      async content(_i, out) {
        out.add(PARA('ilk'))
        throw new StopReading()
      },
    }
    expect(await run({ xlsx, xlsb: stops }, { convert: async () => null })).toMatchObject({
      status: 'ok',
      text: 'ilk',
      warnings: [],
    })
  })
  it('an abort during the converter rejects with the reason in every row', async () => {
    for (const [readers, convertFirst] of [
      [BROKEN, false],
      [ROOT, true],
      [SUB, false],
    ] as const) {
      const c = new AbortController()
      const reason = new Error('timeout')
      const convert: Converter = async () => {
        c.abort(reason)
        return null
      }
      await expect(
        runExtract(minimalXlsb(), { convert, convertFirst, signal: c.signal }, readers, 'js-officeparser'),
      ).rejects.toBe(reason)
    }
  })
})
