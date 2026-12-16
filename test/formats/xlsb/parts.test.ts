import { describe, expect, it, vi } from 'vitest'
import type { ExtractOptions, ExtractSuccess } from '../../../src/api/types.ts'
import { ByteBudget } from '../../../src/core/budget.ts'
import { ResultBuilder, StopReading } from '../../../src/core/result.ts'
import { readXlsb } from '../../../src/formats/xlsb/read.ts'
import { EDGE_LIMITS } from '../../../src/index.ts'
import { toSource } from '../../../src/io/source.ts'
import { openPackage } from '../../../src/opc/package.ts'
import { readZip } from '../../../src/zip/archive.ts'
import { asSuccess, concat, ctx, tt } from '../../helpers/common.ts'
import { heldWhileReading, MiB } from '../../helpers/heap.ts'
import {
  asXlsx,
  brt,
  buildXlsb,
  expectParity,
  firstTable,
  join,
  pkgOf,
  REL,
  readXlsbFile,
  rec,
  type XlsbSpec,
  xlsbFiles,
} from '../../helpers/xlsb.ts'
import { zip } from '../../helpers/zip.ts'

// spec §5.3; the XLSX outcome recorded in Task 1, Step 2 (b) is the reference.
const ONE: XlsbSpec = { sst: ['a'], sheets: [{ name: 'S', rows: [{ r: 1, cells: [{ c: 1, t: 'isst', v: 0 }] }] }] }
const TWO: XlsbSpec = {
  sheets: [
    { name: 'A', rows: [{ r: 1, cells: [{ c: 1, t: 'st', v: 'a' }] }] },
    { name: 'B', rows: [{ r: 1, cells: [{ c: 1, t: 'st', v: 'b' }] }] },
  ],
}
const SKIPPED = 'The part could not be read and was skipped: '
/** The source of each table block of `r`. */
const tables = (r: ExtractSuccess) =>
  r.blocks.flatMap((b) => (b.kind === 'table' && b.source.format === 'xlsx' ? [b.source] : []))

it.each([
  // detected through [Content_Types].xml
  ['the workbook', { omit: ['xl/workbook.bin'] }, 'xl/workbook.bin', 'Part not found'],
  [
    'the shared strings',
    { extra: { 'xl/sharedStrings.bin': rec(159) } },
    'xl/sharedStrings.bin',
    'The part ends inside a BIFF12 block',
  ],
  ['a missing shared strings', { omit: ['xl/sharedStrings.bin'] }, 'xl/sharedStrings.bin', 'Part not found'],
])('an unreadable %s part fails the document with CORRUPT', async (_, change, part, message) => {
  expect(await readXlsbFile(buildXlsb({ ...ONE, ...change }))).toMatchObject({
    status: 'error',
    format: 'xlsb',
    inputFormat: 'xlsb',
    error: { code: 'CORRUPT', part, message },
  })
})

it('a workbook rels part that is missing or malformed is CORRUPT, as in XLSX', async () => {
  for (const change of [
    { omit: ['xl/_rels/workbook.bin.rels'] },
    { extra: { 'xl/_rels/workbook.bin.rels': '<Relationships' } },
  ]) {
    const spec: XlsbSpec = { ...ONE, ...change }
    expect(await readXlsbFile(buildXlsb(spec))).toMatchObject({
      status: 'error',
      format: 'xlsb',
      error: { code: 'CORRUPT', part: 'xl/_rels/workbook.bin.rels' },
    })
    expect(await readXlsbFile(asXlsx(spec))).toMatchObject({
      status: 'error',
      format: 'xlsx',
      error: { code: 'CORRUPT', part: 'xl/_rels/workbook.xml.rels' },
    })
  }
  // the missing one
  const missing: XlsbSpec = { ...ONE, omit: ['xl/_rels/workbook.bin.rels'] }
  for (const bytes of [buildXlsb(missing), asXlsx(missing)])
    expect(await readXlsbFile(bytes)).toMatchObject({
      error: { code: 'CORRUPT', message: 'The workbook has no relationships part' },
    })
})

it('a workbook without sheets needs no rels part', async () => {
  const r = await readXlsbFile(buildXlsb({ sheets: [], omit: ['xl/_rels/workbook.bin.rels'] }))
  expect(r).toMatchObject({ status: 'empty', format: 'xlsx', inputFormat: 'xlsb', warnings: [] })
})

it('an unreadable styles part is skipped: dates stay raw numbers', async () => {
  const spec: XlsbSpec = {
    xfs: [0, 14],
    sheets: [{ name: 'S', rows: [{ r: 1, cells: [{ c: 1, t: 'real', v: 45000, s: 1 }] }] }],
    // an unclosed CellXFs block
    extra: { 'xl/styles.bin': rec(617) },
  }
  const r = asSuccess(await readXlsbFile(buildXlsb(spec)))
  expect([r.status, firstTable(r).rows, r.warnings]).toEqual([
    'partial',
    [[45000]],
    [
      {
        code: 'PART_SKIPPED',
        part: 'xl/styles.bin',
        message: `${SKIPPED}The part ends inside a BIFF12 block`,
      },
    ],
  ])
})

it('a skipped styles part of a workbook leaves nothing charged', async () => {
  const spec: XlsbSpec = {
    xfs: Array.from({ length: 100 }, () => 0),
    sheets: [{ name: 'S', rows: [{ r: 1, cells: [{ c: 1, t: 'rk', v: 1 }] }] }],
  }
  // Without its last 6 bytes, BrtEndCellXFs and BrtEndStyleSheet (3 each), the part ends inside the CellXFs block:
  // CORRUPT, after its 100 XFs were charged. Without BrtEndStyleSheet alone it would still be read.
  const cut = (xlsbFiles(spec)['xl/styles.bin'] as Uint8Array).subarray(0, -6)
  const pkg = await pkgOf(xlsbFiles({ ...spec, extra: { 'xl/styles.bin': cut } }))
  const out = new ResultBuilder('xlsx', pkg.ctx.opts)
  await readXlsb(pkg, 'xl/workbook.bin', out)
  expect(pkg.ctx.held.bytes).toBe(0)
  expect(out.finish({}).warnings).toEqual([
    {
      code: 'PART_SKIPPED',
      message: 'The part could not be read and was skipped: The part ends inside a BIFF12 block',
      part: 'xl/styles.bin',
    },
  ])
})

it('an external styles relationship is not used, as in XLSX', async () => {
  const spec: XlsbSpec = {
    xfs: [0, 14],
    sheets: [{ name: 'S', rows: [{ r: 1, cells: [{ c: 1, t: 'real', v: 45000, s: 1 }] }] }],
    rels: [
      { id: 'rId1', type: `${REL}worksheet`, target: 'worksheets/sheet1.bin' },
      { id: 'rIdStyles', type: `${REL}styles`, target: 'https://example.com/styles.bin', external: true },
    ],
  }
  const r = asSuccess(await readXlsbFile(buildXlsb(spec)))
  expect([r.status, firstTable(r).rows, r.warnings]).toEqual(['ok', [[45000]], []])
  await expectParity(spec)
})

it('reads the first internal shared strings and styles relationships, as in XLSX', async () => {
  const spec: XlsbSpec = {
    sst: ['a'],
    xfs: [0, 14],
    sheets: [
      {
        name: 'S',
        rows: [
          {
            r: 1,
            cells: [
              { c: 1, t: 'isst', v: 0 },
              { c: 2, t: 'real', v: 45000, s: 1 },
            ],
          },
        ],
      },
    ],
    rels: [
      { id: 'rIdX', type: `${REL}sharedStrings`, target: 'https://example.com/sst.bin', external: true },
      { id: 'rId1', type: `${REL}worksheet`, target: 'worksheets/sheet1.bin' },
      { id: 'rIdSst', type: `${REL}sharedStrings`, target: 'sharedStrings.bin' },
      { id: 'rIdStyles', type: `${REL}styles`, target: 'styles.bin' },
      { id: 'rIdSst2', type: `${REL}sharedStrings`, target: 'yok.bin' },
      { id: 'rIdStyles2', type: `${REL}styles`, target: 'yok.bin' },
    ],
  }
  const r = asSuccess(await readXlsbFile(buildXlsb(spec)))
  expect([r.status, firstTable(r).rows, r.warnings]).toEqual(['ok', [['a', '2023-03-15']], []])
  await expectParity(spec)
})

it('an unreadable sheet is skipped and the other sheets are read', async () => {
  const spec: XlsbSpec = {
    sheets: [
      { name: 'A', bin: rec(145) },
      { name: 'B', rows: [{ r: 1, cells: [{ c: 1, t: 'st', v: 'b' }] }] },
    ],
  }
  expect(await readXlsbFile(buildXlsb(spec))).toMatchObject({
    status: 'partial',
    text: 'B\n\nb',
    stats: { sheets: 1 },
    warnings: [
      {
        code: 'PART_SKIPPED',
        part: 'xl/worksheets/sheet1.bin',
        message: `${SKIPPED}The part ends inside a BIFF12 block`,
      },
    ],
  })
})

it('a sheet whose part is missing is skipped, as in XLSX', async () => {
  const spec: XlsbSpec = { ...TWO, omit: ['xl/worksheets/sheet1.bin'] }
  expect(await readXlsbFile(buildXlsb(spec))).toMatchObject({
    status: 'partial',
    text: 'B\n\nb',
    warnings: [{ code: 'PART_SKIPPED', part: 'xl/worksheets/sheet1.bin', message: `${SKIPPED}Part not found` }],
  })
  await expectParity(spec)
})

it('skips sheets without an id or whose relationship is missing or external, and reads a repeated part once, as in XLSX', async () => {
  const spec: XlsbSpec = {
    sheets: [
      { name: 'Yok', relId: 'rId9' },
      { name: 'Dış', relId: 'rId2' },
      { name: 'A', relId: 'rId1', rows: [{ r: 1, cells: [{ c: 1, t: 'st', v: 'a' }] }] },
      { name: 'Tekrar', relId: 'rId1' },
      { name: 'Kimliksiz', relId: null },
    ],
    rels: [
      { id: 'rId1', type: `${REL}worksheet`, target: 'worksheets/sheet3.bin' },
      { id: 'rId2', type: `${REL}worksheet`, target: 'https://example.com/x.bin', external: true },
    ],
  }
  const r = asSuccess(await readXlsbFile(buildXlsb(spec)))
  expect(r).toMatchObject({
    status: 'partial',
    stats: { sheets: 1 },
    warnings: [{ code: 'PART_SKIPPED', part: 'xl/_rels/workbook.bin.rels' }],
  })
  expect(r.warnings).toHaveLength(1)
  expect(tables(r).map((s) => s.sheetNumber)).toEqual([3])
  await expectParity(spec)
})

it('reads a part once whatever names it again, a hidden sheet included, as in XLSX', async () => {
  const cellOf = (v: string) => [{ r: 1, cells: [{ c: 1, t: 'st' as const, v }] }]
  // Sheet 2 names sheet 1's part while hidden: excluded, it only probes the part, which sheet 3 reads again.
  const spec: XlsbSpec = {
    sheets: [
      { name: 'H', state: 1, rows: cellOf('h') },
      { name: 'H2', state: 1, relId: 'rId1' },
      { name: 'V', relId: 'rId1' },
      { name: 'V2', relId: 'rId1' },
      { name: 'W', rows: cellOf('w') },
    ],
  }
  for (const opts of [undefined, { include: { hidden: true } }]) {
    const r = asSuccess(await readXlsbFile(buildXlsb(spec), opts))
    expect(tables(r).map((s) => [s.sheet, s.sheetNumber])).toEqual(
      opts === undefined
        ? [
            ['V', 3],
            ['W', 5],
          ]
        : [
            ['H', 1],
            ['W', 5],
          ],
    )
    await expectParity(spec, opts)
  }
})

describe('the sheet list: held while it is short, else walked again and read as it comes (M3)', () => {
  /** `files` with `n` more BrtBundleSh entries named `name` whose strRelID is `relId`, after the sheets listed. */
  const withEntries = (
    files: Record<string, string | Uint8Array>,
    n: number,
    relId: string,
    name = 'P',
  ): Record<string, string | Uint8Array> => {
    const book = files['xl/workbook.bin'] as Uint8Array
    const entry = rec(156, brt.u32(0), brt.u32(999), brt.nullableWide(relId), brt.wide(name))
    // The part ends with BrtEndBundleShs and BrtEndBook, three bytes each.
    const entries = new Uint8Array(entry.length * n)
    for (let i = 0; i < n; i++) entries.set(entry, i * entry.length)
    return { ...files, 'xl/workbook.bin': concat(book.subarray(0, -6), entries, book.subarray(-6)) }
  }
  /**
   * Reads the workbook `files` with readXlsb: its text and warnings, how often the workbook part was walked (each walk
   * charges a budget of its own; only the first one counts toward the limits) and the parts charged to the
   * extraction's budget, in order.
   */
  const reading = async (files: Record<string, string | Uint8Array>, opts?: ExtractOptions) => {
    const c = ctx(opts)
    const pkg = await openPackage(await readZip(await toSource(zip(files), 1e9), c), c)
    const size = pkg.zip.get('xl/workbook.bin')?.uncompressedSize ?? 0
    const charge = vi.spyOn(ByteBudget.prototype, 'charge')
    const out = new ResultBuilder('xlsx', pkg.ctx.opts)
    const calls: Array<{ part: string; delta: number; budget: unknown }> = []
    try {
      await readXlsb(pkg, 'xl/workbook.bin', out).catch((err: unknown) => {
        if (!(err instanceof StopReading)) throw err
      })
    } finally {
      const { mock } = charge
      mock.calls.forEach(([part, , delta], i) => {
        calls.push({ part, delta, budget: mock.contexts[i] })
      })
      charge.mockRestore()
    }
    const book = calls.filter((call) => call.part === 'xl/workbook.bin')
    expect(book.filter((call) => call.budget === pkg.ctx.bytes).reduce((n, call) => n + call.delta, 0)).toBe(size)
    const parts: string[] = []
    for (const { part, budget } of calls) if (budget === pkg.ctx.bytes && parts.at(-1) !== part) parts.push(part)
    const r = out.finish({})
    // What the second walk, if any, charged to its own budget.
    const again = book.filter((call) => call.budget !== pkg.ctx.bytes).reduce((n, call) => n + call.delta, 0)
    const walks = new Set(book.map((call) => call.budget)).size
    return { text: r.text, warnings: r.warnings, walks, parts, again, size }
  }

  it('holds up to 1,024 sheets and 65,536 characters of names and ids; past that walks the workbook again', async () => {
    // The entries after sheet S name its part again, which is read once.
    const files = xlsbFiles({ sheets: [{ name: 'S', rows: [{ r: 1, cells: [{ c: 1, t: 'st', v: 'a' }] }] }] })
    const result = (walks: number) => ({ text: 'S\n\na', warnings: [], walks })
    expect(await reading(withEntries(files, 1023, 'rId1'))).toMatchObject(result(1))
    expect(await reading(withEntries(files, 1024, 'rId1'))).toMatchObject(result(2))
    // 'S' and 'rId1' (5 characters), then a name and 'rId1' again: 65,536 characters in all, then 65,537.
    expect(await reading(withEntries(files, 1, 'rId1', 'x'.repeat(65_527)))).toMatchObject(result(1))
    expect(await reading(withEntries(files, 1, 'rId1', 'x'.repeat(65_528)))).toMatchObject(result(2))
  })

  it('a list too long to be held still needs the rels part', async () => {
    const files = xlsbFiles({ sheets: [{ name: 'S', rows: [{ r: 1, cells: [{ c: 1, t: 'st', v: 'a' }] }] }] })
    const { 'xl/_rels/workbook.bin.rels': _, ...withoutRels } = withEntries(files, 1100, 'rId1')
    expect(await readXlsbFile(zip(withoutRels))).toMatchObject({
      status: 'error',
      format: 'xlsb',
      error: { code: 'CORRUPT', message: 'The workbook has no relationships part', part: 'xl/_rels/workbook.bin.rels' },
    })
  })

  it('reads every sheet in order, and the parts in the same order either way', async () => {
    const files = xlsbFiles({
      sst: ['a'],
      xfs: [0],
      sheets: [
        { name: 'A', rows: [{ r: 1, cells: [{ c: 1, t: 'isst', v: 0 }] }] },
        { name: 'Gizli', state: 1, rows: [{ r: 1, cells: [{ c: 1, t: 'st', v: 'g' }] }] },
        { name: 'D', kind: 'dialogsheet' },
        {
          name: 'B',
          rows: [
            {
              r: 1,
              cells: [
                { c: 1, t: 'st', v: 'b' },
                { c: 2, t: 'rk', v: 2 },
              ],
            },
          ],
        },
      ],
    })
    const held = await reading(files)
    // 1,100 entries that name sheet B's part again.
    const again = await reading(withEntries(files, 1100, 'rId4'))
    expect([held.walks, again.walks]).toEqual([1, 2])
    expect(held.parts).toEqual([
      'xl/workbook.bin',
      'xl/_rels/workbook.bin.rels',
      'xl/sharedStrings.bin',
      'xl/styles.bin',
      'xl/worksheets/sheet1.bin',
      'xl/worksheets/sheet2.bin',
      'xl/worksheets/sheet4.bin',
    ])
    expect([held.text, held.warnings]).toEqual([tt('A\n\na\n\nB\n\nb | 2'), []])
    expect([again.parts, again.text, again.warnings]).toEqual([held.parts, held.text, held.warnings])
  })

  it('reads no sheet once the output has stopped, and stops walking the list', async () => {
    const files = xlsbFiles({
      sheets: ['A', 'B', 'C'].map((name) => ({
        name,
        rows: [{ r: 1, cells: [{ c: 1, t: 'st', v: name.toLowerCase() }] }],
      })),
    })
    // Heading and table of A fill maxBlocks 2: B's heading stops the output.
    for (const [list, walks] of [
      [files, 1],
      [withEntries(files, 5000, '', 'P'.repeat(25)), 2],
    ] as const) {
      const r = await reading(list, { limits: { maxBlocks: 2 } })
      expect(r.walks).toBe(walks)
      // The list walked again (5,000 entries, some 340 kB) ends with the chunk where the output stopped.
      if (walks === 2) expect(r.again).toBeLessThan(r.size / 2)
      expect([r.text, r.parts.filter((part) => part.startsWith('xl/worksheets/'))]).toEqual([
        'A\n\na',
        ['xl/worksheets/sheet1.bin', 'xl/worksheets/sheet2.bin'],
      ])
      expect(r.warnings.map((w) => w.code)).toEqual(['OUTPUT_TRUNCATED'])
    }
  })

  it('checks the signal before each sheet, even one that reads no part, either way', async () => {
    const files = xlsbFiles({
      sheets: [{ name: 'S', relId: 'rIdYok', rows: [{ r: 1, cells: [{ c: 1, t: 'st', v: 'a' }] }] }],
    })
    for (const list of [withEntries(files, 5, 'rIdYok'), withEntries(files, 3000, 'rIdYok')]) {
      const controller = new AbortController()
      const reason = new Error('stop')
      const c = ctx({ signal: controller.signal })
      const pkg = await openPackage(await readZip(await toSource(zip(list), 1e9), c), c)
      const out = new ResultBuilder('xlsx', pkg.ctx.opts)
      // The first sheet warns; the next one checks the signal before it does anything.
      const skip = vi.spyOn(out, 'skipPart').mockImplementation(() => controller.abort(reason))
      await expect(readXlsb(pkg, 'xl/workbook.bin', out)).rejects.toBe(reason)
      expect(skip).toHaveBeenCalledTimes(1)
    }
  })

  it('reads a long list through the whole reader, as the XLSX reader reads it', async () => {
    const spec: XlsbSpec = {
      sheets: Array.from({ length: 1100 }, (_, i) => ({
        name: `S${i}`,
        ...(i % 7 === 3 ? { state: 1 as const } : {}),
        rows: [{ r: 1, cells: [{ c: 1, t: 'st' as const, v: `v${i}` }] }],
      })),
    }
    const r = asSuccess(await readXlsbFile(buildXlsb(spec)))
    const numbers = tables(r).map((source) => source.sheetNumber)
    expect([numbers.length, numbers.at(0), numbers.at(-1)]).toEqual([1100 - 157, 1, 1100])
    expect(r.hidden.sheets).toBe(157)
    await expectParity(spec)
  })

  it('20,000 sheets that lead nowhere are not held while the workbook is read; one warning names the first', {
    timeout: 60_000,
  }, async () => {
    // The twin of Plan 3's XLSX test, through the root entry point. Held one each until the sheets were read (a name
    // of 400 characters and an id of 300), they would take some 16 MiB or more here. The list is walked again once
    // the relationships are known, and each sheet is read as it comes: only those of one chunk are held at a time.
    // The part is UTF-16, twice the XML's 14 MB: EDGE_LIMITS' 16 MiB entry limit is raised to read it.
    const id = (i: number) => `rIdX${i}`.padEnd(300, 'x')
    const name = (i: number) => `Sayfa ${i}`.padEnd(400, 's')
    const entry = (i: number, relId: string, sheetName: string) =>
      rec(156, brt.u32(0), brt.u32(i), brt.nullableWide(relId), brt.wide(sheetName))
    const list = Array.from({ length: 20_000 }, (_, i) => entry(i + 2, id(i), name(i)))
    const files = xlsbFiles({ sheets: [{ name: 'S', rows: [{ r: 1, cells: [{ c: 1, t: 'st', v: 'a' }] }] }] })
    files['xl/workbook.bin'] = join([rec(131), rec(143), ...list, entry(1, 'rId1', 'S'), rec(144), rec(132)])
    const bytes = zip(files)
    const limits = { ...EDGE_LIMITS, maxEntryBytes: 32 * MiB }
    const { held, kept, checks, r } = await heldWhileReading(bytes, { limits })
    expect(checks).toBeGreaterThan(64 * 4)
    expect(Math.max(held, kept)).toBeLessThan(8 * MiB)
    expect([r.status, r.text, r.blocks[0]?.source, r.warnings]).toEqual([
      'partial',
      'S\n\na',
      { format: 'xlsx', sheet: 'S', sheetNumber: 20_001, hidden: false, part: 'sheet-name' },
      [
        {
          code: 'PART_SKIPPED',
          part: 'xl/_rels/workbook.bin.rels',
          message: `${SKIPPED}Relationship ${id(0).slice(0, 40)}… not found or not a sheet`,
        },
      ],
    ])
  })
})
