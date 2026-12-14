import { describe, expect, it } from 'vitest'
import { readRecords } from '../../../../src/formats/xlsb/records.ts'
import { readWorkbook, WorkbookRecords, type XlsbSheetEntry } from '../../../../src/formats/xlsb/workbook.ts'
import { MAX_HELD_CHARS, MAX_HELD_SHEETS } from '../../../../src/formats/xlsx/workbook.ts'
import { toSource } from '../../../../src/io/source.ts'
import { openPackage } from '../../../../src/opc/package.ts'
import { readZip } from '../../../../src/zip/archive.ts'
import { concat, ctx } from '../../../helpers/common.ts'
import { MiB, retainedBytes } from '../../../helpers/heap.ts'
import { brt, pkgOf, rec, xlsbFiles } from '../../../helpers/xlsb.ts'
import { zip } from '../../../helpers/zip.ts'

/** A BrtBundleSh: hsState, iTabID, strRelID, strName. */
const sh = (state: number, id: string | undefined, name: string) =>
  rec(156, brt.u32(state), brt.u32(1), brt.nullableWide(id), brt.wide(name))
/** readWorkbook of a part `w.bin` holding BrtBeginBook, `records`, BrtEndBook. */
const book = async (...records: Uint8Array[]) =>
  readWorkbook(await pkgOf({ 'w.bin': concat(rec(131), ...records, rec(132)) }), 'w.bin')

it('reads sheet names, relationship ids, hidden states and the 1904 flag', async () => {
  const wb = rec(131),
    end = rec(132)
  const p = await pkgOf({
    'w.bin': concat(
      wb,
      rec(153, brt.u32(1)),
      rec(143),
      sh(0, 'rId1', 'Görünür'),
      sh(1, 'rId2', 'Gizli'),
      sh(2, undefined, 'Çok gizli'),
      rec(144),
      end,
    ),
  })
  expect(await readWorkbook(p, 'w.bin')).toEqual({
    date1904: true,
    count: 3,
    sheets: [
      { name: 'Görünür', relId: 'rId1', hidden: false },
      { name: 'Gizli', relId: 'rId2', hidden: true },
      { name: 'Çok gizli', relId: undefined, hidden: true },
    ],
  })
})

it.each([
  ['a second sheet list', [rec(143), rec(144), rec(143), rec(144)], 'A BIFF12 block is opened twice'],
  ['a stray end', [rec(144)], 'A BIFF12 end record has no matching begin record'],
  ['an unclosed list', [rec(143)], 'The part ends inside a BIFF12 block'],
])('rejects %s as CORRUPT', async (_, records, message) => {
  await expect(book(...records)).rejects.toMatchObject({ name: 'DocError', code: 'CORRUPT', message, part: 'w.bin' })
})

it('rejects a sheet list opened inside itself and an end after the list closed as CORRUPT', async () => {
  for (const [records, message] of [
    [[rec(143), rec(143), rec(144)], 'A BIFF12 block is opened twice'],
    [[rec(143), rec(144), rec(144)], 'A BIFF12 end record has no matching begin record'],
  ] as const)
    await expect(book(...records)).rejects.toMatchObject({ code: 'CORRUPT', message, part: 'w.bin' })
})

it('reads only the sheets inside the sheet list, and every record of the part', async () => {
  // A BrtBundleSh before or after BUNDLESHS is not a sheet; a BrtWbProp anywhere is read, the last one counting.
  const wb = await book(
    sh(0, 'rId9', 'önce'),
    rec(153, brt.u32(1)),
    rec(143),
    sh(0, 'rId1', 'A'),
    rec(144),
    sh(0, 'rId8', 'sonra'),
    rec(153, brt.u32(0xfffffffe)),
  )
  expect(wb).toEqual({ date1904: false, count: 1, sheets: [{ name: 'A', relId: 'rId1', hidden: false }] })
})

it('reads the 1904 flag from bit 0 of BrtWbProp only, and any non-zero state as hidden', async () => {
  expect(await book(rec(153, brt.u32(0xffffffff)), rec(143), sh(3, '', ''), rec(144))).toEqual({
    date1904: true,
    count: 1,
    sheets: [{ name: '', relId: '', hidden: true }],
  })
  expect(await book(rec(143), rec(144))).toEqual({ date1904: false, count: 0, sheets: [] })
})

it('reads the workbook part the helper builds', async () => {
  const files = xlsbFiles({
    date1904: true,
    sheets: [
      { name: 'A' },
      { name: 'B', state: 2, kind: 'chartsheet' },
      { name: 'C', relId: null },
      { name: 'D', relId: 'x' },
    ],
  })
  expect(await readWorkbook(await pkgOf(files), 'xl/workbook.bin')).toEqual({
    date1904: true,
    count: 4,
    sheets: [
      { name: 'A', relId: 'rId1', hidden: false },
      { name: 'B', relId: 'rId2', hidden: true },
      { name: 'C', relId: undefined, hidden: false },
      { name: 'D', relId: 'x', hidden: false },
    ],
  })
})

it('WorkbookRecords reads a walk that its caller drives, with chunks and a context of its own', async () => {
  // As readXlsb walks the part again: readRecords over the caller's chunks, onSheet as each sheet is read.
  const listed = concat(rec(131), rec(153, brt.u32(1)), rec(143), sh(0, 'rId1', 'A'), sh(2, undefined, 'B'))
  async function* chunks(bytes: Uint8Array) {
    for (let at = 0; at < bytes.length; at += 5) yield bytes.subarray(at, at + 5)
  }
  const seen: XlsbSheetEntry[] = []
  const records = new WorkbookRecords('w.bin', (s) => seen.push(s))
  await readRecords(chunks(concat(listed, rec(144), rec(132))), 'w.bin', ctx(), records.onRecord)
  expect(records.finish()).toEqual({ sheets: undefined, count: 2, date1904: true })
  expect(seen).toEqual([
    { name: 'A', relId: 'rId1', hidden: false },
    { name: 'B', relId: undefined, hidden: true },
  ])
  // Without onSheet the sheets are held; finish() throws while the sheet list is open.
  const held = new WorkbookRecords('w.bin')
  await readRecords(chunks(concat(rec(143), sh(0, 'rId1', 'A'), rec(144))), 'w.bin', ctx(), held.onRecord)
  expect(held.finish().sheets).toEqual([{ name: 'A', relId: 'rId1', hidden: false }])
  const open = new WorkbookRecords('w.bin', () => {})
  await readRecords(chunks(listed), 'w.bin', ctx(), open.onRecord)
  let error: unknown
  try {
    open.finish()
  } catch (err) {
    error = err
  }
  expect(error).toMatchObject({ code: 'CORRUPT', message: 'The part ends inside a BIFF12 block', part: 'w.bin' })
})

it('rejects a sheet record cut short with the record reader’s CORRUPT', async () => {
  await expect(book(rec(143), rec(156, brt.u32(0), brt.u32(1), brt.u32(4)), rec(144))).rejects.toMatchObject({
    code: 'CORRUPT',
    message: 'A BIFF12 string runs past the end of its record',
    part: 'w.bin',
  })
})

describe('the sheets held (Plan 3 F8: as the XLSX WorkbookReader)', () => {
  const list = (...sheets: Uint8Array[]) => book(rec(143), ...sheets, rec(144))
  const many = (n: number, name = 'S', id: string | undefined = 'rId1') =>
    Array.from({ length: n }, () => sh(0, id, name))

  it('holds up to 1,024 sheets and 65,536 characters of names and ids; past that holds none but counts them', async () => {
    expect([MAX_HELD_SHEETS, MAX_HELD_CHARS]).toEqual([1024, 65_536])
    const held = await list(...many(1024))
    expect([held.sheets?.length, held.count, held.sheets?.[1023]]).toEqual([
      1024,
      1024,
      { name: 'S', relId: 'rId1', hidden: false },
    ])
    expect(await list(...many(1025))).toEqual({ sheets: undefined, count: 1025, date1904: false })
    // 'rId1' and a name: 65,536 characters in all, then 65,537; a sheet without an id adds its name only.
    expect((await list(sh(0, 'rId1', 'x'.repeat(65_532)))).sheets).toHaveLength(1)
    expect(await list(sh(0, 'rId1', 'x'.repeat(65_533)))).toEqual({ sheets: undefined, count: 1, date1904: false })
    expect((await list(sh(0, undefined, 'x'.repeat(65_536)))).sheets).toHaveLength(1)
    expect((await list(sh(0, undefined, 'x'.repeat(65_535)), sh(0, undefined, 'xy'))).sheets).toBeUndefined()
    // Once none is held, a later short sheet does not start holding again.
    expect(await list(...many(1025), sh(0, 'rId1', 'son'))).toEqual({ sheets: undefined, count: 1026, date1904: false })
  })

  it('gives each sheet to onSheet as it is read, in order, and holds none', async () => {
    const p = await pkgOf({
      'w.bin': concat(
        rec(131),
        sh(0, 'rId0', 'dışarıda'),
        rec(143),
        sh(0, 'rId1', 'A'),
        sh(1, undefined, 'B'),
        rec(144),
      ),
    })
    const seen: XlsbSheetEntry[] = []
    expect(await readWorkbook(p, 'w.bin', (s) => seen.push(s))).toEqual({
      sheets: undefined,
      count: 2,
      date1904: false,
    })
    expect(seen).toEqual([
      { name: 'A', relId: 'rId1', hidden: false },
      { name: 'B', relId: undefined, hidden: true },
    ])
    const all: string[] = []
    const wb = await readWorkbook(
      await pkgOf({ 'w.bin': concat(rec(143), ...many(3000, 'n'), rec(144)) }),
      'w.bin',
      (s) => all.push(s.name),
    )
    expect([wb.sheets, wb.count, all.length]).toEqual([undefined, 3000, 3000])
  })

  it('20,000 long sheet entries are not held while the part is read', { timeout: 60_000 }, async () => {
    // Held one each (a name of 400 characters and an id of 300), they would take some 15 to 28 MiB. The twin of the
    // XLSX test through the whole reader (heldWhileReading) needs the root entry point to read XLSB: Task 12.
    const id = (i: number) => `rIdX${i}`.padEnd(300, 'x')
    const name = (i: number) => `Sayfa ${i}`.padEnd(400, 's')
    const part = () => concat(rec(131), rec(143), ...Array.from({ length: 20_000 }, (_, i) => sh(0, id(i), name(i))))
    const bytes = zip({ 'w.bin': concat(part(), rec(144), rec(132)) })
    // The JS heap still in use after a full garbage collection, sampled at every 16th check of the signal (once per
    // chunk and per 1,024 records). External memory is left out: freed backing stores of the bytes built above leave
    // it late, and the decoded strings are on the heap.
    const heap = () => {
      retainedBytes()
      return process.memoryUsage().heapUsed
    }
    let checks = 0
    let held = 0
    const base = heap()
    const signal = {
      reason: undefined,
      addEventListener() {},
      removeEventListener() {},
      get aborted() {
        if (++checks % 16 === 0) held = Math.max(held, heap() - base)
        return false
      },
    }
    const c = ctx({ signal: signal as unknown as AbortSignal })
    const pkg = await openPackage(await readZip(await toSource(bytes, 1e9), c), c)
    const wb = await readWorkbook(pkg, 'w.bin')
    expect([wb.sheets, wb.count, checks > 16 * 64]).toEqual([undefined, 20_000, true])
    expect(held).toBeLessThan(4 * MiB)
  })
})
