import { beforeEach, describe, expect, it, vi } from 'vitest'
import { DocError } from '../../../src/api/errors.ts'
import { DEFAULT_LIMITS } from '../../../src/api/limits.ts'
import type { Converter, ExtractOptions } from '../../../src/api/types.ts'
import { StopReading, type TextBlock } from '../../../src/core/result.ts'
import { type DocumentReader, type EntryName, opcReader, type Readers, runExtract } from '../../../src/core/run.ts'
import { asFailure, asSuccess, minimalXlsb, minimalXlsx } from '../../helpers/common.ts'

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

describe('D5: converter first, null falls back to the native reader', () => {
  it('reads natively without a converter: metadata first, no conversion field', async () => {
    const r = asSuccess(await run(ROOT))
    expect(order).toEqual(['metadata', 'content'])
    expect(r).toMatchObject({
      status: 'ok',
      format: 'xlsx',
      inputFormat: 'xlsb',
      text: 'yerel okuma',
      metadata: { title: 'yerel' },
    })
    expect('conversion' in r).toBe(false)
  })

  it('calls the converter first, once, with native: true, and reads natively when it returns null', async () => {
    const convert = vi.fn<Converter>(async () => {
      order.push('convert')
      return null
    })
    const r = await run(ROOT, { convert })
    expect(order).toEqual(['convert', 'metadata', 'content'])
    expect(convert).toHaveBeenCalledOnce()
    expect(convert.mock.calls[0]?.[0]).toMatchObject({
      from: 'xlsb',
      to: 'xlsx',
      native: true,
      maxBytes: DEFAULT_LIMITS.maxInputBytes,
    })
    expect(r).toMatchObject({ status: 'ok', format: 'xlsx', inputFormat: 'xlsb', text: 'yerel okuma' })
    expect('conversion' in r).toBe(false)
  })

  it('reads the converted file with the conversion field and never calls the native reader', async () => {
    const r = await run(ROOT, { convert: async () => minimalXlsx() })
    expect(r).toMatchObject({
      status: 'ok',
      format: 'xlsx',
      inputFormat: 'xlsb',
      text: 'dönüştürülmüş xl/workbook.xml',
      conversion: { from: 'xlsb', to: 'xlsx' },
    })
    expect(order).toEqual([])
  })

  it.each([
    [
      'throws',
      async () => {
        throw new Error('soffice')
      },
    ],
    ['returns neither a file nor null', async () => 42],
  ])('a converter that %s fails with CONVERSION_FAILED, never reaching the native reader', async (_, convert) => {
    const r = await run(ROOT, { convert: convert as unknown as Converter })
    expect(r).toMatchObject({
      status: 'error',
      format: 'xlsb',
      inputFormat: 'xlsb',
      error: { code: 'CONVERSION_FAILED' },
      conversion: { from: 'xlsb', to: 'xlsx' },
    })
    expect(order).toEqual([])
  })

  it('without a native reader the converter gets native: false and null gives message d', async () => {
    const convert = vi.fn<Converter>(async () => null)
    const r = await run(SUB, { convert }, 'js-officeparser/xlsx')
    expect(convert.mock.calls[0]?.[0]).toMatchObject({ native: false })
    expect(r).toMatchObject({
      status: 'error',
      format: 'xlsb',
      inputFormat: 'xlsb',
      error: { code: 'UNSUPPORTED_FORMAT', message: 'The converter could not convert the XLSB file.' },
    })
  })

  it('an entry point that cannot read the target never calls the converter, even with a native reader (§5.2 b)', async () => {
    const convert = vi.fn<Converter>(async () => minimalXlsx())
    const r = asFailure(await run({ xlsb: native }, { convert }))
    expect([convert.mock.calls.length, order, r.error.code]).toEqual([0, [], 'UNSUPPORTED_FORMAT'])
    // the tail is native(F), which a later task changes
    expect(r.error.message.startsWith('XLSB files are converted to XLSX, which this entry point cannot read.')).toBe(
      true,
    )
  })

  it('StopReading from the native reader is a normal end; other errors pass through with format xlsb', async () => {
    const stops: DocumentReader = {
      ...native,
      async content(_i, out) {
        out.add(PARA('ilk'))
        throw new StopReading()
      },
    }
    expect(await run({ xlsx, xlsb: stops })).toMatchObject({ status: 'ok', text: 'ilk' })
    const fails: DocumentReader = {
      ...native,
      async content() {
        throw new DocError('CORRUPT', 'bozuk', { part: 'xl/workbook.bin' })
      },
    }
    expect(await run({ xlsx, xlsb: fails })).toMatchObject({
      status: 'error',
      format: 'xlsb',
      inputFormat: 'xlsb',
      error: { code: 'CORRUPT', part: 'xl/workbook.bin' },
    })
  })

  it('without a converter and an unreadable target, the native reader still reads the file (step 3)', async () => {
    const r = await run({ xlsb: native })
    expect(r).toMatchObject({ status: 'ok', format: 'xlsx', inputFormat: 'xlsb', text: 'yerel okuma' })
    expect(order).toEqual(['metadata', 'content'])
  })

  it('an abort during a converter that returns null rejects with the reason before the native reader runs', async () => {
    const c = new AbortController()
    const reason = new Error('timeout')
    const convert: Converter = async () => {
      c.abort(reason)
      return null
    }
    await expect(runExtract(minimalXlsb(), { convert, signal: c.signal }, ROOT, 'js-officeparser')).rejects.toBe(reason)
    expect(order).toEqual([])
  })

  it('a converter that transfers its input and returns null fails with CONVERSION_FAILED, not a corrupt read', async () => {
    const convert: Converter = async (file) => {
      const buffer = file.bytes.buffer as ArrayBuffer
      structuredClone(buffer, { transfer: [buffer] })
      return null
    }
    const r = await run(ROOT, { convert })
    expect(r).toMatchObject({
      status: 'error',
      format: 'xlsb',
      inputFormat: 'xlsb',
      error: { code: 'CONVERSION_FAILED', message: 'The converter transferred the buffer of its input.' },
      conversion: { from: 'xlsb', to: 'xlsx' },
    })
    expect(order).toEqual([])
  })

  it('a converter that transfers its input and returns null on a format without a native reader is a plain null', async () => {
    const transfer: Converter = async (file) => {
      const buffer = file.bytes.buffer as ArrayBuffer
      structuredClone(buffer, { transfer: [buffer] })
      return null
    }
    const plain: Converter = async () => null
    const readers: Readers = { xlsx }
    const withTransfer = await run(readers, { convert: transfer })
    const withNull = await run(readers, { convert: plain })
    expect(withTransfer).toMatchObject({
      status: 'error',
      error: { code: 'UNSUPPORTED_FORMAT', message: 'The converter could not convert the XLSB file.' },
    })
    expect(withTransfer).not.toHaveProperty('conversion')
    expect(withTransfer).toEqual(withNull)
  })
})
