import { describe, expect, it, vi } from 'vitest'
import type { ExtractOptions } from '../../../../src/api/types.ts'
import {
  MAX_RECORD_BYTES,
  RECORDS_PER_TICK,
  type RecordData,
  readBinPart,
  readRecords,
} from '../../../../src/formats/xlsb/records.ts'
import { toSource } from '../../../../src/io/source.ts'
import { openPackage } from '../../../../src/opc/package.ts'
import { readZip } from '../../../../src/zip/archive.ts'
import { concat, ctx, utf16le } from '../../../helpers/common.ts'
import { zip } from '../../../helpers/zip.ts'

/** The shortest BIFF12 variable-length encoding of `n`: 7 bits a byte, low bits first, bit 7 set on all but the last. */
const varint = (n: number): number[] => {
  const out: number[] = []
  let rest = n
  do {
    const low = rest & 0x7f
    rest >>>= 7
    out.push(rest > 0 ? low | 0x80 : low)
  } while (rest > 0)
  return out
}
/** A record of `type` holding `payload`, with the shortest header. */
const r = (type: number, payload: Uint8Array = new Uint8Array(0)): Uint8Array =>
  concat(Uint8Array.from([...varint(type), ...varint(payload.length)]), payload)
const u32 = (n: number): Uint8Array => {
  const b = new Uint8Array(4)
  new DataView(b.buffer).setUint32(0, n, true)
  return b
}
async function* fromArray(chunks: readonly Uint8Array[]): AsyncGenerator<Uint8Array> {
  for (const chunk of chunks) yield chunk
}
/** Views of `b`, `n` bytes each (the last may be shorter). */
const split = (b: Uint8Array, n: number): Uint8Array[] => {
  const out: Uint8Array[] = []
  for (let i = 0; i < b.length; i += n) out.push(b.subarray(i, i + n))
  return out
}
const repeat = (b: Uint8Array, k: number): Uint8Array => concat(...Array.from({ length: k }, () => b))
/** An XLWideString: u32 cch, then cch UTF-16LE code units. */
const wide = (s: string): Uint8Array => concat(u32(s.length), utf16le(s, false))

/** What `read` returned, or the error it threw. */
const outcome = (read: () => unknown): unknown => {
  try {
    return read()
  } catch (e) {
    return e
  }
}
const corrupt = (message: string) =>
  expect.objectContaining({ name: 'DocError', code: 'CORRUPT', message, part: 'p.bin' })

const walk = async (chunks: Uint8Array[], opts?: ExtractOptions) => {
  const seen: Array<[number, number]> = []
  await readRecords(fromArray(chunks), 'p.bin', ctx(opts), (t, d) => {
    seen.push([t, d.size])
    return true
  })
  return seen
}

const bytes = concat(
  r(1),
  r(145, Uint8Array.of(1, 2, 3)),
  r(550, new Uint8Array(200)),
  r(2, new Uint8Array(20000)),
  r(6, wide('çğ😀')),
)

describe('readRecords', () => {
  it('decodes one- and two-byte types and one- to three-byte sizes', async () => {
    expect(await walk([bytes])).toEqual([
      [1, 0],
      [145, 3],
      [550, 200],
      [2, 20000],
      [6, 4 + 2 * 'çğ😀'.length],
    ])
  })

  it('decodes four-byte sizes, padded ones too', async () => {
    expect(await walk([Uint8Array.of(0x01, 0x83, 0x80, 0x80, 0x00, 7, 8, 9)])).toEqual([[1, 3]])
    expect(await walk(split(concat(r(999, new Uint8Array(2 ** 21)), r(1)), 65536))).toEqual([
      [999, 2 ** 21],
      [1, 0],
    ])
    // A padded type is valid as well: 0x81 0x00 is type 1.
    expect(await walk([Uint8Array.of(0x81, 0x00, 0x80, 0x00)])).toEqual([[1, 0]])
  })

  it('delivers a record of exactly MAX_RECORD_BYTES with its payload', async () => {
    const last: number[] = []
    await readRecords(fromArray(split(r(2, new Uint8Array(MAX_RECORD_BYTES)), 65536)), 'p.bin', ctx(), (_t, d) => {
      last.push(d.u8(MAX_RECORD_BYTES - 1))
      return true
    })
    expect(last).toEqual([0])
  })

  it('passes the largest four-byte size without allocating it and fails when its bytes are missing', async () => {
    const errors: unknown[] = []
    const walking = readRecords(fromArray([Uint8Array.of(0x01, 0xff, 0xff, 0xff, 0x7f)]), 'p.bin', ctx(), (t, d) => {
      expect([t, d.size]).toEqual([1, 2 ** 28 - 1])
      try {
        d.u8(0)
      } catch (e) {
        errors.push(e)
      }
      return true
    })
    await expect(walking).rejects.toMatchObject({
      code: 'CORRUPT',
      message: 'A BIFF12 record runs past the end of the part',
      part: 'p.bin',
    })
    expect(errors).toEqual([
      expect.objectContaining({ code: 'CORRUPT', message: 'A BIFF12 record is too large to read' }),
    ])
  })

  it('copies a large record split into small chunks in linear time', { timeout: 10_000 }, async () => {
    expect(await walk(split(r(2, new Uint8Array(MAX_RECORD_BYTES)), 16))).toEqual([[2, MAX_RECORD_BYTES]])
  })

  it('collects a split record in a buffer bounded by its size and by the bytes that arrived', async () => {
    // Every copy goes through Uint8Array.prototype.set: the bytes copied, and the largest buffer copied into.
    const copies = async (chunks: Uint8Array[]) => {
      const set = vi.spyOn(Uint8Array.prototype, 'set')
      let copied = 0
      let largest = 0
      try {
        await walk(chunks)
      } catch {
        // The bounds are what this test checks.
      } finally {
        set.mock.calls.forEach(([source], i) => {
          copied += (source as ArrayLike<number>).length
          largest = Math.max(largest, (set.mock.contexts[i] as Uint8Array).length)
        })
        set.mockRestore()
      }
      return { copied, largest }
    }
    const size = MAX_RECORD_BYTES - 5
    const { copied, largest } = await copies(split(r(2, new Uint8Array(size)), 16))
    expect(largest).toBe(size)
    expect(copied).toBeLessThan(2 * size)
    // A record that declares 1 MiB but brings 100 bytes before the part ends: the buffer stays at its 64 KiB minimum.
    expect(await copies(split(Uint8Array.of(0x01, 0x80, 0x80, 0x40, ...new Uint8Array(100)), 50))).toEqual({
      copied: 100,
      largest: 65536,
    })
  })

  it('delivers the same records whatever the chunk boundaries', async () => {
    const original = bytes.slice()
    const texts = async (chunks: Uint8Array[]) => {
      const seen: Array<string | undefined> = []
      await readRecords(fromArray(chunks), 'p.bin', ctx(), (t, d) => {
        if (t === 6) seen.push(d.wideString(0).text)
        return true
      })
      return seen
    }
    const whole = await walk([bytes])
    for (const n of [1, 2, 3, 7]) {
      expect(await walk(split(bytes, n))).toEqual(whole)
      expect(await texts(split(bytes, n))).toEqual(['çğ😀'])
    }
    // The chunks may be read-only views: the reader never writes into them.
    expect(bytes).toEqual(original)
  })

  it('keeps a leading U+FEFF, astral characters and empty strings', async () => {
    const texts: Array<string | undefined> = []
    await readRecords(
      fromArray([r(6, concat(wide('\uFEFFa😀'), wide(''), u32(0xffffffff)))]),
      'p.bin',
      ctx(),
      (_t, d) => {
        const a = d.wideString(0)
        const b = d.wideString(a.end)
        texts.push(a.text, b.text, d.nullableWideString(b.end).text)
        return true
      },
    )
    expect(texts).toEqual(['\uFEFFa😀', '', undefined])
  })

  it('reads little-endian fields and gives each string the offset after it', async () => {
    const f64 = new Uint8Array(8)
    new DataView(f64.buffer).setFloat64(0, -1.5, true)
    const payload = concat(Uint8Array.of(0xfe, 0x34, 0x12), u32(0xfffffffe), f64, wide('ab'), u32(0xffffffff))
    const read: unknown[] = []
    await readRecords(fromArray([r(9, payload)]), 'p.bin', ctx(), (_t, d) => {
      read.push(d.u8(0), d.u16(1), d.u32(3), d.f64(7), d.wideString(15), d.nullableWideString(23), d.size)
      return true
    })
    expect(read).toEqual([0xfe, 0x1234, 0xfffffffe, -1.5, { text: 'ab', end: 23 }, { text: undefined, end: 27 }, 27])
  })

  it.each([
    [[0x01, 100, 1, 2, 3], 'A BIFF12 record runs past the end of the part'],
    [[0x01], 'A BIFF12 record runs past the end of the part'],
    [[0x26, 0x00], 'A BIFF12 AC block end has no matching begin'],
    [[0x25, 0x00], 'The part ends inside a BIFF12 AC block'],
  ])('rejects %j as CORRUPT', async (b, message) => {
    await expect(walk([Uint8Array.from(b)])).rejects.toMatchObject({ code: 'CORRUPT', message, part: 'p.bin' })
  })

  it('rejects a record the part ends inside when its header is split across chunks', async () => {
    await expect(walk([r(1), Uint8Array.of(0x81), Uint8Array.of(0x01, 0x83)])).rejects.toMatchObject({
      code: 'CORRUPT',
      message: 'A BIFF12 record runs past the end of the part',
      part: 'p.bin',
    })
  })

  it('ignores the high bit of the last header byte allowed: the second of a type, the fourth of a size ([MS-XLSB] 2.1.4)', async () => {
    // Type B4 90 → 52 | (16 << 7) = 2100; size 83 80 80 80 → 3.
    const record = Uint8Array.of(0xb4, 0x90, 0x83, 0x80, 0x80, 0x80, 1, 2, 3)
    for (const n of [1, 2, 9])
      expect(await walk(split(concat(record, r(1)), n))).toEqual([
        [2100, 3],
        [1, 0],
      ])
    expect(await walk([Uint8Array.of(0x80, 0x80, 0x01, 0x00)])).toEqual([[0, 1]])
  })

  it('gives nobody the records inside FRT blocks; one left open fails the part (XLSB-10)', async () => {
    const frt = concat(r(1), r(35, new Uint8Array(8)), r(6, wide('x')), r(35), r(0), r(36), r(36), r(2), r(36), r(3))
    const out: string[] = []
    await readRecords(
      fromArray(split(frt, 3)),
      'p.bin',
      ctx(),
      (t) => out.push(`out ${t}`) > 0,
      (t) => out.push(`ac ${t}`) > 0,
    )
    expect(out).toEqual(['out 1', 'out 2', 'out 3'])
    // Inside an AC block too, and an AC block inside an FRT block.
    expect(await walk([concat(r(37), r(35), r(44), r(36), r(38), r(35), r(37), r(44), r(38), r(36), r(4))])).toEqual([
      [4, 0],
    ])
    await expect(walk([concat(r(1), r(35), r(6, wide('x')))])).rejects.toMatchObject({
      code: 'CORRUPT',
      message: 'The part ends inside a BIFF12 FRT block',
      part: 'p.bin',
    })
    const nested = concat(repeat(r(35), 600), repeat(r(36), 600))
    await expect(walk([nested])).rejects.toMatchObject({
      code: 'LIMIT_EXCEEDED',
      message: 'BIFF12 FRT blocks are nested deeper than maxXmlDepth (512)',
      limit: 'maxXmlDepth',
    })
  })

  it('rejects fields and strings that run past their record without allocating them', async () => {
    // Record 1: size 4 holding cch 0x7fffffff. Record 2: size 8 holding cch 3 and only two code units.
    const records = [r(6, u32(0x7fffffff)), r(6, concat(u32(3), utf16le('ab', false)))]
    const reads: Array<Array<(d: RecordData) => unknown>> = [
      [(d) => d.wideString(0), (d) => d.nullableWideString(0), (d) => d.u32(4), (d) => d.u32(1), (d) => d.u8(4)],
      [(d) => d.wideString(0), (d) => d.nullableWideString(0), (d) => d.u16(7), (d) => d.f64(1), (d) => d.u16(6)],
    ]
    const outcomes: unknown[] = []
    const decode = vi.spyOn(TextDecoder.prototype, 'decode')
    let decoded: number
    try {
      let i = 0
      await readRecords(fromArray(records), 'p.bin', ctx(), (_t, d) => {
        for (const read of reads[i++] ?? []) outcomes.push(outcome(() => read(d)))
        outcomes.push(outcome(() => d.u8(-1)))
        return true
      })
    } finally {
      decoded = decode.mock.calls.length
      decode.mockRestore()
    }
    const string = corrupt('A BIFF12 string runs past the end of its record')
    const field = corrupt('A BIFF12 record field runs past the end of its record')
    // u16(6) is the last code unit, 'b'.
    expect(outcomes).toEqual([string, string, field, field, field, field, string, string, field, field, 0x62, field])
    // Neither cch reached the decoder.
    expect(decoded).toBe(0)
  })

  it('skips AC blocks with what they hold and counts their depth against maxXmlDepth', async () => {
    const ac = concat(r(37), r(6, wide('x')), r(37), r(7, u32(0)), r(38), r(38), r(1))
    expect(await walk([ac])).toEqual([[1, 0]])
    // Whatever the chunk boundaries, and for records split across chunks or over MAX_RECORD_BYTES inside the block.
    const big = concat(
      r(37),
      r(6, new Uint8Array(70000)),
      r(37, new Uint8Array(MAX_RECORD_BYTES + 1)),
      r(38),
      r(38),
      r(2),
    )
    for (const n of [1, 5, 4096]) {
      expect(await walk(split(ac, n))).toEqual([[1, 0]])
    }
    expect(await walk(split(big, 4096))).toEqual([[2, 0]])

    const nested = concat(repeat(r(37), 600), repeat(r(38), 600))
    await expect(walk([nested])).rejects.toMatchObject({
      name: 'DocError',
      code: 'LIMIT_EXCEEDED',
      message: 'BIFF12 AC blocks are nested deeper than maxXmlDepth (512)',
      limit: 'maxXmlDepth',
      part: 'p.bin',
    })
    expect(await walk([nested], { limits: { maxXmlDepth: 600 } })).toEqual([])
    await expect(walk([nested], { limits: { maxXmlDepth: 599 } })).rejects.toMatchObject({
      code: 'LIMIT_EXCEEDED',
      message: 'BIFF12 AC blocks are nested deeper than maxXmlDepth (599)',
      limit: 'maxXmlDepth',
      part: 'p.bin',
    })
  })

  it('gives the records inside AC blocks to inAc when it is given, at any depth, and never the AC records themselves', async () => {
    const ac = concat(r(1), r(37), r(44, wide('x')), r(37), r(7, u32(0)), r(38), r(38), r(2))
    for (const n of [1, 5, 4096]) {
      const out: string[] = []
      await readRecords(
        fromArray(split(ac, n)),
        'p.bin',
        ctx(),
        (t, d) => out.push(`out ${t}/${d.size}`) > 0,
        (t, d) => out.push(`ac ${t}/${d.size}`) > 0,
      )
      expect(out).toEqual(['out 1/0', 'ac 44/6', 'ac 7/4', 'out 2/0'])
    }
    // A record too large to read comes without its payload, as outside; inAc stops the walk as onRecord does.
    const big = concat(r(37), r(44, new Uint8Array(MAX_RECORD_BYTES + 1)), r(38), r(2))
    const seen: unknown[] = []
    await readRecords(
      fromArray(split(big, 65536)),
      'p.bin',
      ctx(),
      () => true,
      (t, d) => {
        seen.push(
          t,
          d.size,
          outcome(() => d.u8(0)),
        )
        return false
      },
    )
    expect(seen).toEqual([44, MAX_RECORD_BYTES + 1, corrupt('A BIFF12 record is too large to read')])
  })

  it('passes a record over MAX_RECORD_BYTES without its payload and skips its bytes', async () => {
    const seen: Array<[number, number]> = []
    const errors: unknown[] = []
    const large = concat(r(999, new Uint8Array(MAX_RECORD_BYTES + 1)), r(1))
    await readRecords(fromArray(split(large, 65536)), 'p.bin', ctx(), (t, d) => {
      seen.push([t, d.size])
      if (t === 999) {
        const reads: Array<(data: RecordData) => unknown> = [
          (x) => x.u8(0),
          (x) => x.u16(0),
          (x) => x.u32(0),
          (x) => x.f64(0),
          (x) => x.wideString(0),
          (x) => x.nullableWideString(0),
        ]
        for (const read of reads) errors.push(outcome(() => read(d)))
      }
      return true
    })
    expect(seen).toEqual([
      [999, MAX_RECORD_BYTES + 1],
      [1, 0],
    ])
    expect(errors).toEqual(Array.from({ length: 6 }, () => corrupt('A BIFF12 record is too large to read')))
  })

  it('stops when onRecord returns false', async () => {
    let pulled = 0
    let closed = false
    async function* chunks(): AsyncGenerator<Uint8Array> {
      try {
        pulled++
        // Records 1, 2 and 3, then an AC block that never ends and a record cut short.
        yield concat(r(1), r(2), r(3), r(37), Uint8Array.of(0x01, 100, 1))
        pulled++
        yield Uint8Array.of(2)
      } finally {
        closed = true
      }
    }
    const calls: number[] = []
    await expect(
      readRecords(chunks(), 'p.bin', ctx(), (t) => {
        calls.push(t)
        return t !== 2
      }),
    ).resolves.toBeUndefined()
    expect(calls).toEqual([1, 2])
    expect([pulled, closed]).toEqual([1, true])

    // A stop on the record that completes a split payload ends the walk as well.
    const stopped: number[] = []
    await readRecords(fromArray(split(concat(r(5, new Uint8Array(100)), r(1), r(1)), 30)), 'p.bin', ctx(), (t) => {
      stopped.push(t)
      return false
    })
    expect(stopped).toEqual([5])
  })

  it('yields every RECORDS_PER_TICK records, as often as the XML readers while the clock stands still', async () => {
    // Plan 16, the implementation decision after decision 27: 1,024 records took twice the work of a tick of the XML
    // parser (PARSE_SLICE), so an XLSB file gave the event loop a turn half as often where performance.now() stands
    // still.
    expect(RECORDS_PER_TICK).toBe(512)
    const c = ctx()
    const tick = vi.spyOn(c.scheduler, 'tick')
    await readRecords(fromArray([repeat(r(1), 5000)]), 'p.bin', c, () => true)
    expect(tick).toHaveBeenCalledTimes(9)

    // Records inside AC blocks count too: 2 + 1022 records.
    const inside = ctx()
    const insideTick = vi.spyOn(inside.scheduler, 'tick')
    await readRecords(fromArray([concat(r(37), repeat(r(1), 1022), r(38))]), 'p.bin', inside, () => true)
    expect(insideTick).toHaveBeenCalledTimes(2)

    // No tick per chunk: 500 records in 1000 chunks.
    const chunked = ctx()
    const chunkedTick = vi.spyOn(chunked.scheduler, 'tick')
    await readRecords(fromArray(split(repeat(r(1), 500), 1)), 'p.bin', chunked, () => true)
    expect(chunkedTick).not.toHaveBeenCalled()

    // A header cut by a chunk boundary counts once, as a whole one does: 1024 records in chunks of 3 bytes.
    const cut = ctx()
    const cutTick = vi.spyOn(cut.scheduler, 'tick')
    await readRecords(fromArray(split(repeat(r(1), 1024), 3)), 'p.bin', cut, () => true)
    expect(cutTick).toHaveBeenCalledTimes(2)
  })

  it('rejects with the abort reason while walking records', async () => {
    const ac = new AbortController()
    const reason = new Error('dur')
    const c = ctx({ signal: ac.signal })
    let n = 0
    await expect(
      readRecords(fromArray([repeat(r(1), 5000)]), 'p.bin', c, () => {
        if (++n === 2000) ac.abort(reason)
        return true
      }),
    ).rejects.toBe(reason)
    // The walk stopped at the next yield, after record 2047.
    expect(n).toBe(2047)
  })
})

describe('readBinPart', () => {
  it('readBinPart reads a ZIP entry and reports a missing one as CORRUPT', async () => {
    const c = ctx()
    const pkg = await openPackage(
      await readZip(
        await toSource(
          zip({ 'xl/x.bin': concat(r(1), r(145, Uint8Array.of(1, 2))), 'cut.bin': Uint8Array.of(0x01) }),
          1e9,
        ),
        c,
      ),
      c,
    )
    const seen: Array<[number, number]> = []
    await readBinPart(pkg, 'xl/x.bin', (t, d) => {
      seen.push([t, d.size])
      return true
    })
    expect(seen).toEqual([
      [1, 0],
      [145, 2],
    ])
    await expect(readBinPart(pkg, 'nope.bin', () => true)).rejects.toMatchObject({
      name: 'DocError',
      code: 'CORRUPT',
      message: 'Part not found',
      part: 'nope.bin',
    })
    // Errors name the entry as stored, however the part was asked for.
    await expect(readBinPart(pkg, 'CUT.BIN', () => true)).rejects.toMatchObject({
      code: 'CORRUPT',
      message: 'A BIFF12 record runs past the end of the part',
      part: 'cut.bin',
    })
  })
})

it('a runtime whose TextDecoder has no utf-16le gives UNSUPPORTED_RUNTIME at the first string read (XLSB-11)', async () => {
  const Real = TextDecoder
  // biome-ignore lint/complexity/useArrowFunction: the stub is called with new, which an arrow function cannot take
  vi.stubGlobal('TextDecoder', function (label = 'utf-8', options?: object) {
    if (/^utf-16/i.test(label)) throw new RangeError('not supported')
    return new Real(label, options as never)
  })
  // The decoder is created once per module: a fresh copy of the module has none yet.
  vi.resetModules()
  try {
    const fresh = await import('../../../../src/formats/xlsb/records.ts')
    const seen: unknown[] = []
    await fresh.readRecords(fromArray([r(6, wide('ab'))]), 'p.bin', ctx(), (_t, d) => {
      seen.push(outcome(() => d.wideString(0)))
      return true
    })
    expect(seen).toEqual([
      expect.objectContaining({
        name: 'DocError',
        code: 'UNSUPPORTED_RUNTIME',
        message: "This runtime's TextDecoder has no utf-16le decoder, which XLSB files need",
        part: 'p.bin',
      }),
    ])
  } finally {
    vi.unstubAllGlobals()
    vi.resetModules()
  }
})
