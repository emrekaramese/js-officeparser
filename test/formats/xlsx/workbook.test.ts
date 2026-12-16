import fc from 'fast-check'
import { inflateSync } from 'fflate'
import type { ExtractOptions, ExtractResult, TableBlock } from '../../../src/api/types.ts'
import { ByteBudget } from '../../../src/core/budget.ts'
import { ResultBuilder, StopReading } from '../../../src/core/result.ts'
import { readXlsx } from '../../../src/formats/xlsx/read.ts'
import { EDGE_LIMITS } from '../../../src/index.ts'
import { toSource } from '../../../src/io/source.ts'
import { openPackage } from '../../../src/opc/package.ts'
import { readZip } from '../../../src/zip/archive.ts'
import { asFailure, asSuccess, ctx, minimalXlsx, tt } from '../../helpers/common.ts'
import { heldWhileReading, MiB } from '../../helpers/heap.ts'
import { CORE } from '../../helpers/pptx.ts'
import { pkgOf } from '../../helpers/xlsb.ts'
import {
  book,
  buildXlsx,
  type CellInput,
  readBook,
  type SheetSpec,
  type XlsxSpec,
  xlsxApp,
  xlsxFiles,
} from '../../helpers/xlsx.ts'
import { zip } from '../../helpers/zip.ts'

const X = 'xmlns="http://schemas.openxmlformats.org/spreadsheetml/2006/main"'
const src = (sheet: string, sheetNumber: number, part: 'sheet-name' | 'table', range?: number[]) => ({
  format: 'xlsx',
  sheet,
  sheetNumber,
  hidden: false,
  part,
  ...(range === undefined
    ? {}
    : { firstRow: range[0], lastRow: range[1], firstColumn: range[2], lastColumn: range[3] }),
})

it('reads each worksheet as its name heading and one table (XLSX-01, -09, -17)', async () => {
  const r = await book({
    sheets: [
      {
        name: 'Satış',
        rows: [
          ['Ürün', 'Adet'],
          ['Kalem', 3],
        ],
      },
      { name: 'Boş' },
    ],
  })
  expect(r.blocks).toEqual([
    { kind: 'heading', level: 1, text: 'Satış', path: [], source: src('Satış', 1, 'sheet-name') },
    {
      kind: 'table',
      text: tt('Ürün | Adet\nKalem | 3'),
      path: ['Satış'],
      source: src('Satış', 1, 'table', [1, 2, 1, 2]),
      rows: [
        ['Ürün', 'Adet'],
        ['Kalem', 3],
      ],
      rowNumbers: [1, 2],
      columnNumbers: [1, 2],
    },
  ])
  expect([r.format, r.status, r.stats.sheets, r.warnings]).toEqual(['xlsx', 'ok', 1, []])
})

it('numbers sheets by tab order; chart, dialog and macro sheets keep their number (XLSX-01, -13, -26)', async () => {
  const r = await book({
    sheets: [
      { name: 'A', rows: [['a']] },
      { name: 'Grafik', kind: 'chartsheet' },
      { name: 'Makro', kind: 'xlMacrosheet' },
      { name: 'İletişim', kind: 'dialogsheet' },
      { name: 'E', rows: [['e']] },
    ],
  })
  expect(
    r.blocks
      .filter((b) => b.kind === 'heading')
      .map((b) => [b.text, b.source.format === 'xlsx' && b.source.sheetNumber]),
  ).toEqual([
    ['A', 1],
    ['E', 5],
  ])
  expect(r.warnings).toEqual([
    {
      code: 'UNSUPPORTED_CONTENT',
      message: 'Charts are not extracted',
      part: 'xl/chartsheets/sheet2.xml',
      kind: 'chart',
      count: 1,
    },
  ])
})

it('places cells without r in the next row and column; a ref column wins over its digits (XLSX-03)', async () => {
  const r = await book({
    sheets: [
      {
        name: 'S',
        rows: [
          { r: null, cells: ['a', { r: null, v: '1' }, { r: 'D9', v: '2' }] },
          { r: null, cells: [{ r: 'b3', v: '3' }] },
        ],
      },
    ],
  })
  const t = r.blocks[1]
  // Column C holds no cell: it is left out.
  expect(t?.kind === 'table' && [t.rows, t.rowNumbers, t.columnNumbers]).toEqual([
    [
      ['a', 1, 2],
      [null, 3, null],
    ],
    [1, 2],
    [1, 2, 4],
  ])
})

it('reads Strict OOXML and absolute relationship targets alike (XLSX-39)', async () => {
  const spec = { sheets: [{ name: 'S', rows: [['a', 1]] }] }
  const plain = await book(spec)
  expect((await book({ ...spec, strict: true })).blocks).toEqual(plain.blocks)
  expect((await book({ ...spec, absoluteTargets: true })).blocks).toEqual(plain.blocks)
})

it('reads the four content types of the family and the standard-path fallback (XLSX-38)', async () => {
  for (const contentType of [
    'application/vnd.openxmlformats-officedocument.spreadsheetml.sheet.main+xml',
    'application/vnd.openxmlformats-officedocument.spreadsheetml.template.main+xml',
    'application/vnd.ms-excel.sheet.macroEnabled.main+xml',
    'application/vnd.ms-excel.template.macroEnabled.main+xml',
  ])
    expect((await book({ sheets: [{ name: 'S', rows: [['a']] }], contentType })).text).toBe('S\n\na')
  const noTypes = await readBook(
    buildXlsx({ sheets: [{ name: 'S', rows: [['a']] }], extra: { '[Content_Types].xml': null } }),
  )
  expect([noTypes.format, asSuccess(noTypes).text]).toEqual(['xlsx', 'S\n\na'])
})

it('reads the core and extended properties (metadata)', async () => {
  const r = await book({
    sheets: [{ name: 'S', rows: [['a']] }],
    core: CORE('Bütçe 2025', 'Ayşe'),
    app: xlsxApp('Microsoft Excel'),
  })
  expect(r.metadata).toEqual({ title: 'Bütçe 2025', author: 'Ayşe', application: 'Microsoft Excel' })
})

it('a workbook without sheets is empty', async () => {
  const r = asSuccess(await readBook(minimalXlsx()))
  expect([r.status, r.blocks, r.stats.sheets]).toEqual(['empty', [], 0])
})

it('reads workbook.xml as Excel 365 writes it: absPath, revision data and defined names give nothing', async () => {
  const R = 'http://schemas.openxmlformats.org/officeDocument/2006/relationships'
  const MC = 'http://schemas.openxmlformats.org/markup-compatibility/2006'
  const workbook =
    `<workbook ${X} xmlns:r="${R}" xmlns:mc="${MC}" mc:Ignorable="x15 xr xr6 xr10 xr2"` +
    ' xmlns:x15="http://schemas.microsoft.com/office/spreadsheetml/2010/11/main"' +
    ' xmlns:xr="http://schemas.microsoft.com/office/spreadsheetml/2014/revision"' +
    ' xmlns:xr6="http://schemas.microsoft.com/office/spreadsheetml/2016/revision6"' +
    ' xmlns:xr10="http://schemas.microsoft.com/office/spreadsheetml/2016/revision10"' +
    ' xmlns:xr2="http://schemas.microsoft.com/office/spreadsheetml/2015/revision2">' +
    '<fileVersion appName="xl" lastEdited="7" lowestEdited="7" rupBuild="27425"/><workbookPr defaultThemeVersion="202300"/>' +
    `<mc:AlternateContent xmlns:mc="${MC}"><mc:Choice Requires="x15">` +
    '<x15ac:absPath url="C:\\Users\\kullanici\\Belgeler\\" xmlns:x15ac="http://schemas.microsoft.com/office/spreadsheetml/2010/11/ac"/>' +
    '</mc:Choice></mc:AlternateContent>' +
    '<xr:revisionPtr revIDLastSave="0" documentId="8_{00000000-0000-0000-0000-000000000000}" xr6:coauthVersionLast="47"' +
    ' xr6:coauthVersionMax="47" xr10:uidLastSave="{00000000-0000-0000-0000-000000000000}"/>' +
    '<bookViews><workbookView xWindow="0" yWindow="0" windowWidth="28800" windowHeight="12300" xr2:uid="{00000000-000D-0000-FFFF-FFFF00000000}"/></bookViews>' +
    '<sheets><sheet name="S" sheetId="1" r:id="rIdS1"/></sheets>' +
    '<definedNames><definedName name="_xlnm._FilterDatabase" localSheetId="0" hidden="1">S!$A$1:$B$2</definedName></definedNames>' +
    '<calcPr calcId="191029"/></workbook>'
  const r = await book({ sheets: [{ name: 'S', rows: [['a', 1]] }], extra: { 'xl/workbook.xml': workbook } })
  expect([r.text, r.warnings]).toEqual([tt('S\n\na | 1'), []])
})

describe('part policy (XLSX-35)', () => {
  const one = { name: 'S', rows: [['a', 1]] }
  it('the workbook part and the shared strings part are the main part: CORRUPT', async () => {
    const cases = [
      [
        { extra: { 'xl/workbook.xml': `<worksheet ${X}/>` } },
        'Unexpected root element <x:worksheet>',
        'xl/workbook.xml',
      ],
      [
        { extra: { 'xl/_rels/workbook.xml.rels': null } },
        'The workbook has no relationships part',
        'xl/_rels/workbook.xml.rels',
      ],
      [{ extra: { 'xl/sharedStrings.xml': null } }, 'Part not found', 'xl/sharedStrings.xml'],
      [{ extra: { 'xl/sharedStrings.xml': '<sst' } }, expect.stringMatching(/./), 'xl/sharedStrings.xml'],
    ] as const
    for (const [patch, message, part] of cases) {
      const f = asFailure(await readBook(buildXlsx({ sheets: [one], ...patch })))
      expect(f.error).toMatchObject({ code: 'CORRUPT', message, part })
      expect(f.format).toBe('xlsx')
    }
  })
  it('a styles part that cannot be read is skipped; every cell is General', async () => {
    const r = await book({
      sheets: [{ name: 'S', rows: [[{ v: '45306', s: 1 }]] }],
      styles: { xfs: [0, 14] },
      extra: { 'xl/styles.xml': '<styleSheet' },
    })
    expect([r.status, r.text, r.warnings.map((w) => [w.code, w.part])]).toEqual([
      'partial',
      'S\n\n45306',
      [['PART_SKIPPED', 'xl/styles.xml']],
    ])
  })
  it('a skipped styles part of a workbook leaves nothing charged', async () => {
    const styles = `<styleSheet ${X}><cellXfs>${'<xf/>'.repeat(100)}</cellXfs><broken`
    const pkg = await pkgOf(xlsxFiles({ styles, sheets: [{ name: 'S', rows: [[1]] }] }))
    const out = new ResultBuilder('xlsx', pkg.ctx.opts)
    await readXlsx(pkg, 'xl/workbook.xml', out)
    expect(pkg.ctx.held.bytes).toBe(0)
    expect(out.finish({}).warnings).toEqual([expect.objectContaining({ code: 'PART_SKIPPED', part: 'xl/styles.xml' })])
  })
  it('a worksheet that cannot be read is skipped with its blocks; the others keep their numbers', async () => {
    const r = await book({
      sheets: [
        { name: 'A', xml: `<sheetData ${X}/>` },
        { name: 'B', rows: [['b']] },
        { name: 'C', xml: '<worksheet' },
      ],
    })
    expect(r.blocks.map((b) => [b.kind, b.source.format === 'xlsx' && b.source.sheetNumber])).toEqual([
      ['heading', 2],
      ['table', 2],
    ])
    expect(r.warnings.map((w) => [w.code, w.part])).toEqual([
      ['PART_SKIPPED', 'xl/worksheets/sheet1.xml'],
      ['PART_SKIPPED', 'xl/worksheets/sheet3.xml'],
    ])
    expect(r.warnings[0]?.message).toBe(
      'The part could not be read and was skipped: Unexpected root element <x:sheetData>',
    )
  })
  it('a sheet whose relationship is missing is skipped on the rels part (one warning per part); a shared part is read once', async () => {
    const r = await book({
      sheets: [
        { name: 'A', relId: 'rIdYok', rows: [['a']] },
        { name: 'B', relId: '', rows: [['b']] },
        { name: 'C', rows: [['c']] },
        { name: 'D', relId: 'rIdS3' },
      ],
    })
    expect(r.blocks.filter((b) => b.kind === 'heading').map((b) => b.text)).toEqual(['C'])
    // skipPart names a part once: the empty id of B adds no second warning (as in readPptx).
    expect(r.warnings.map((w) => [w.code, w.part, w.message])).toEqual([
      [
        'PART_SKIPPED',
        'xl/_rels/workbook.xml.rels',
        'The part could not be read and was skipped: Relationship rIdYok not found or not a sheet',
      ],
    ])
    const empty = await book({ sheets: [{ name: 'B', relId: '', rows: [['b']] }] })
    expect(empty.warnings.map((w) => w.message)).toEqual([
      'The part could not be read and was skipped: A sheet has no relationship id',
    ])
  })
})

const NS_X = 'http://schemas.openxmlformats.org/spreadsheetml/2006/main'
const skipped = (reason: string) => `The part could not be read and was skipped: ${reason}`
const tableOf = (r: { blocks: readonly unknown[] }) => (r.blocks as TableBlock[]).find((b) => b.kind === 'table')
/** A worksheet part whose sheetData holds `rows` (XML written as given). */
const worksheet = (rows: string, after = '') => `<worksheet ${X}><sheetData>${rows}</sheetData>${after}</worksheet>`

/** `files` with `entries` (x:sheet elements, written as given) added at the end of the workbook's sheet list. */
const withEntries = (
  files: Record<string, string | Uint8Array>,
  entries: string,
): Record<string, string | Uint8Array> => ({
  ...files,
  'xl/workbook.xml': (files['xl/workbook.xml'] as string).replace('</sheets>', `${entries}</sheets>`),
})
/** `n` x:sheet elements named `name` whose r:id is `relId`, hidden or not. */
const entries = (n: number, relId: string, o: { name?: string; hidden?: boolean } = {}) =>
  `<sheet name="${o.name ?? 'P'}" sheetId="999"${o.hidden ? ' state="hidden"' : ''} r:id="${relId}"/>`.repeat(n)

describe('the sheet list: held while it is short, else parsed again and read as it comes (F8)', () => {
  const open = async (bytes: Uint8Array, opts?: ExtractOptions) => {
    const c = ctx(opts)
    return openPackage(await readZip(await toSource(bytes, 1e9), c), c)
  }
  /**
   * Reads the workbook `files` with readXlsx: its text and warnings, how often the workbook part was parsed (each parse
   * charges a budget of its own; only the first one counts toward the limits) and the parts charged to the
   * extraction's budget, in order.
   */
  const reading = async (files: Record<string, string | Uint8Array>, opts?: ExtractOptions) => {
    const pkg = await open(zip(files), opts)
    const size = pkg.zip.get('xl/workbook.xml')?.uncompressedSize
    const charge = vi.spyOn(ByteBudget.prototype, 'charge')
    const out = new ResultBuilder('xlsx', pkg.ctx.opts)
    const calls: Array<{ part: string; delta: number; budget: unknown }> = []
    try {
      await readXlsx(pkg, 'xl/workbook.xml', out).catch((err: unknown) => {
        if (!(err instanceof StopReading)) throw err
      })
    } finally {
      const { mock } = charge
      mock.calls.forEach(([part, , delta], i) => {
        calls.push({ part, delta, budget: mock.contexts[i] })
      })
      charge.mockRestore()
    }
    const book = calls.filter((call) => call.part === 'xl/workbook.xml')
    const charged = book.filter((call) => call.budget === pkg.ctx.bytes).reduce((n, call) => n + call.delta, 0)
    expect(charged).toBe(size)
    const parts: string[] = []
    for (const { part, budget } of calls) if (budget === pkg.ctx.bytes && parts.at(-1) !== part) parts.push(part)
    const r = out.finish({})
    // What the second parse, if any, charged to its own budget.
    const again = book.filter((call) => call.budget !== pkg.ctx.bytes).reduce((n, call) => n + call.delta, 0)
    const parses = new Set(book.map((call) => call.budget)).size
    return { text: r.text, warnings: r.warnings, parses, parts, again, size: size ?? 0 }
  }

  it('holds up to 1,024 sheets and 65,536 characters of names and ids; past that parses the workbook again', async () => {
    // The entries after sheet S name its part again, which is read once.
    const files = xlsxFiles({ sheets: [{ name: 'S', rows: [['a']] }] })
    const result = (parses: number) => ({ text: 'S\n\na', warnings: [], parses })
    expect(await reading(withEntries(files, entries(1023, 'rIdS1')))).toMatchObject(result(1))
    expect(await reading(withEntries(files, entries(1024, 'rIdS1')))).toMatchObject(result(2))
    // 'S' and 'rIdS1' (6 characters), then a name and 'rIdS1' again: 65,536 characters in all, then 65,537.
    expect(await reading(withEntries(files, entries(1, 'rIdS1', { name: 'x'.repeat(65_525) })))).toMatchObject(
      result(1),
    )
    expect(await reading(withEntries(files, entries(1, 'rIdS1', { name: 'x'.repeat(65_526) })))).toMatchObject(
      result(2),
    )
  })

  it('reads the parts in the same order either way: workbook, relationships, shared strings, styles, sheets', async () => {
    const files = xlsxFiles({
      sheets: [
        { name: 'A', rows: [['a']] },
        { name: 'B', rows: [['b', 2]] },
      ],
    })
    const held = await reading(files)
    const again = await reading(withEntries(files, entries(1100, 'rIdS2')))
    expect([held.parses, again.parses]).toEqual([1, 2])
    expect(held.parts).toEqual([
      'xl/workbook.xml',
      'xl/_rels/workbook.xml.rels',
      'xl/sharedStrings.xml',
      'xl/styles.xml',
      'xl/worksheets/sheet1.xml',
      'xl/worksheets/sheet2.xml',
    ])
    expect([again.parts, again.text, again.warnings]).toEqual([held.parts, tt('A\n\na\n\nB\n\nb | 2'), []])
  })

  it('reads no sheet once the output has stopped, and stops parsing the list', async () => {
    const files = xlsxFiles({ sheets: ['A', 'B', 'C'].map((name) => ({ name, rows: [[name.toLowerCase()]] })) })
    // Heading and table of A fill maxBlocks 2: B's heading stops the output.
    for (const [list, parses] of [
      [files, 1],
      [withEntries(files, entries(5000, '')), 2],
    ] as const) {
      const r = await reading(list, { limits: { maxBlocks: 2 } })
      expect(r.parses).toBe(parses)
      // The list parsed again (5,000 entries, some 270 kB) ends with the chunk where the output stopped.
      if (parses === 2) expect(r.again).toBeLessThan(r.size / 2)
      expect([r.text, r.parts.filter((part) => part.startsWith('xl/worksheets/'))]).toEqual([
        'A\n\na',
        ['xl/worksheets/sheet1.xml', 'xl/worksheets/sheet2.xml'],
      ])
      expect(r.warnings.map((w) => w.code)).toEqual(['OUTPUT_TRUNCATED'])
    }
  })

  it('calls an inflateRaw option with the same arguments when it parses the workbook again', async () => {
    const files = withEntries(xlsxFiles({ sheets: [{ name: 'S', rows: [['a']] }] }), entries(1100, 'rIdS1'))
    const size = new TextEncoder().encode(files['xl/workbook.xml'] as string).length
    const inflateRaw = vi.fn((c: Uint8Array, n: number, _max: number) => inflateSync(c, { out: new Uint8Array(n + 1) }))
    // Below maxEntryBytes, what is left of maxTotalBytes is the maxBytes of each call.
    const r = asSuccess(await readBook(zip(files), { inflateRaw, limits: { maxTotalBytes: 10_000_000 } }))
    expect([r.text, r.warnings]).toEqual(['S\n\na', []])
    const calls = inflateRaw.mock.calls.filter(([, n]) => n === size).map(([, n, max]) => [n, max])
    expect(calls).toHaveLength(2)
    expect(calls[1]).toEqual(calls[0])
    expect(calls[0]?.[1]).toBeLessThan(10_000_000)
  })

  it('checks the signal before each sheet, even one that reads no part, either way', async () => {
    const files = xlsxFiles({ sheets: [{ name: 'S', relId: 'rIdYok', rows: [['a']] }] })
    for (const list of [withEntries(files, entries(5, 'rIdYok')), withEntries(files, entries(3000, 'rIdYok'))]) {
      const controller = new AbortController()
      const reason = new Error('stop')
      const pkg = await open(zip(list), { signal: controller.signal })
      const out = new ResultBuilder('xlsx', pkg.ctx.opts)
      // The first sheet warns; the next one checks the signal before it does anything.
      const skip = vi.spyOn(out, 'skipPart').mockImplementation(() => controller.abort(reason))
      await expect(readXlsx(pkg, 'xl/workbook.xml', out)).rejects.toBe(reason)
      expect(skip).toHaveBeenCalledTimes(1)
    }
  })

  it('gives the same result either way', async () => {
    const cell: fc.Arbitrary<CellInput> = fc.oneof(
      fc.constantFrom('a', 'b', ' ', 'Ürün'),
      fc.integer({ min: -5, max: 99 }),
      fc.constant(null),
    )
    const sheet = (count: number): fc.Arbitrary<SheetSpec> =>
      fc.record(
        {
          name: fc.constantFrom('S', 'Gizli', '', 'Uzun ad'),
          kind: fc.constantFrom('worksheet', 'worksheet', 'worksheet', 'chartsheet', 'dialogsheet', 'xlMacrosheet'),
          state: fc.constantFrom('visible', 'hidden', 'veryHidden'),
          relId: fc.oneof(
            fc.constantFrom('rIdYok', ''),
            fc.integer({ min: 1, max: count }).map((n) => `rIdS${n}`),
          ),
          rows: fc.array(fc.array(cell, { maxLength: 4 }), { maxLength: 4 }),
          xml: fc.constantFrom('<worksheet', `<sheetData ${X}/>`),
        },
        { requiredKeys: ['name', 'kind', 'state', 'rows'] },
      ) as fc.Arbitrary<SheetSpec>
    const spec = fc
      .integer({ min: 1, max: 5 })
      .chain((count) => fc.array(sheet(count), { minLength: count, maxLength: count }))
    const options = fc.record({
      include: fc.record({ hidden: fc.boolean() }),
      limits: fc.record({
        maxBlocks: fc.constantFrom(1, 2, 3, 5, 1_000_000),
        maxOutputChars: fc.constantFrom(3, 12, 20_000_000),
        maxCells: fc.constantFrom(1, 3, 5_000_000),
      }),
      onOutputLimit: fc.constantFrom('truncate', 'error'),
    }) as fc.Arbitrary<ExtractOptions>
    const plain = (r: ExtractResult) => JSON.parse(JSON.stringify(r)) as unknown
    await fc.assert(
      fc.asyncProperty(spec, options, async (sheets, opts) => {
        const files = xlsxFiles({ sheets })
        // Entries that name what the first sheet names, hidden as it is: whatever it does, they do nothing.
        const first = sheets[0] as SheetSpec
        const like = { hidden: first.state !== undefined && first.state !== 'visible' }
        const relId = first.relId ?? 'rIdS1'
        const held = plain(await readBook(zip(files), opts))
        for (const padding of [entries(1100, relId, like), entries(1, relId, { ...like, name: 'x'.repeat(65_536) })])
          expect(plain(await readBook(zip(withEntries(files, padding)), opts))).toEqual(held)
      }),
      { numRuns: 150 },
    )
  })

  it('20,000 sheets that lead nowhere are not held while the workbook is read; one warning names the first', {
    timeout: 60_000,
  }, async () => {
    // Held one each until the sheets were read (about 1.4 kB for a name of 400 characters and an id of 300), they
    // would take some 28 MiB here. The list is parsed again once the relationships are known, and each sheet is read
    // as it comes: only those of one chunk are held at a time.
    const id = (i: number) => `rIdX${i}`.padEnd(300, 'x')
    const name = (i: number) => `Sayfa ${i}`.padEnd(400, 's')
    const list = Array.from(
      { length: 20_000 },
      (_, i) => `<sheet name="${name(i)}" sheetId="${i + 2}" r:id="${id(i)}"/>`,
    )
    const files = withEntries(xlsxFiles({ sheets: [] }), `${list.join('')}<sheet name="S" sheetId="1" r:id="rIdS1"/>`)
    const real = xlsxFiles({ sheets: [{ name: 'S', rows: [['a']] }] })
    for (const part of [
      'xl/_rels/workbook.xml.rels',
      'xl/worksheets/sheet1.xml',
      'xl/sharedStrings.xml',
      '[Content_Types].xml',
    ])
      files[part] = real[part] as string
    const { held, kept, checks, r } = await heldWhileReading(zip(files), { limits: EDGE_LIMITS })
    expect(checks).toBeGreaterThan(64 * 4)
    expect(Math.max(held, kept)).toBeLessThan(8 * MiB)
    expect([r.status, r.text, r.blocks[0]?.source, r.warnings]).toEqual([
      'partial',
      'S\n\na',
      { format: 'xlsx', sheet: 'S', sheetNumber: 20_001, hidden: false, part: 'sheet-name' },
      [
        {
          code: 'PART_SKIPPED',
          part: 'xl/_rels/workbook.xml.rels',
          message: skipped(`Relationship ${id(0).slice(0, 40)}… not found or not a sheet`),
        },
      ],
    ])
  })
})

describe('worksheet cells (XLSX-03)', () => {
  const rowsOf = async (xml: string, spec: Partial<XlsxSpec> = {}) => {
    const t = tableOf(await book({ ...spec, sheets: [{ name: 'S', xml }] }))
    return t === undefined ? undefined : { rows: t.rows, rowNumbers: t.rowNumbers, columnNumbers: t.columnNumbers }
  }
  const c = (r: string | null, v: string, attrs = '') => `<c${r === null ? '' : ` r="${r}"`}${attrs}><v>${v}</v></c>`

  it('a row is its r when that is a positive integer, else the row before plus one', async () => {
    const row = (r: string | null, v: string) => `<row${r === null ? '' : ` r="${r}"`}>${c(null, v)}</row>`
    const xml = worksheet(
      row('3', '3') +
        row(null, '4') +
        row('0', '5') +
        row('abc', '6') +
        row(' 8 ', '8') +
        row('+9', '9') +
        row('1.5', '10') +
        row('-1', '11') +
        row('', '12'),
    )
    expect((await rowsOf(xml))?.rowNumbers).toEqual([3, 4, 5, 6, 8, 9, 10, 11, 12])
    // A row past the last one Excel has is out of the sheet, and so are the rows numbered after it.
    const far = worksheet(row('1048576', '1') + row(null, '2') + row('99999999999999999999', '3'))
    expect((await rowsOf(far))?.rowNumbers).toEqual([1_048_576])
  })

  it('a column is that of the leading letters of r, else the cell before plus one; past XFD the cell is dropped', async () => {
    const cells = [
      c('c1', '3'),
      c(null, '4'),
      c('1A', '5'),
      c('Ç1', '6'),
      c('', '7'),
      c('AAAA1', '8'),
      c('XFE1', '9'),
      // A cell without r after one past XFD is past it too, as the rows after a row past the last one are.
      c(null, '10'),
      c('L', '12'),
      c('n$7', '14'),
    ].join('')
    // Columns 8–11 and 13 hold no cell: they are left out.
    expect(await rowsOf(worksheet(`<row r="1">${cells}</row>`))).toMatchObject({
      columnNumbers: [3, 4, 5, 6, 7, 12, 14],
      rows: [[3, 4, 5, 6, 7, 12, 14]],
    })
    // Each row starts again at column 1; the last column is XFD.
    const rows = `<row r="1">${c('XFD1', '1')}</row><row r="2">${c(null, '2')}${c('XFD2', '3')}${c(null, '4')}</row>`
    const t = await rowsOf(worksheet(rows))
    expect([t?.rows, t?.columnNumbers]).toEqual([
      [
        [null, 1],
        [2, 3],
      ],
      [1, 16_384],
    ])
  })

  it('a cell without a value gives nothing but keeps its place', async () => {
    const cells = `<c r="A1"/><c><v></v></c><c r="C1"><f>1+1</f></c>${c(null, '4')}`
    expect(await rowsOf(worksheet(`<row r="1">${cells}</row>`))).toMatchObject({
      rows: [[4]],
      columnNumbers: [4],
    })
  })

  it('a number is a finite XSD double of at most 64 characters, trimmed; anything else stays text', async () => {
    const values = [' 1.5E3 ', '+.5', '5.', '-0.25e-2', `${'1'.repeat(64)}`, `${'1'.repeat(65)}`]
    // The last one, blank, is no filled cell.
    const more = ['INF', 'NaN', '-INF', '1e400', '1,5', '0x10', '1e', '.', ' ']
    const cells = [...values, ...more].map((v) => c(null, v)).join('')
    expect((await rowsOf(worksheet(`<row r="1">${cells}</row>`)))?.rows[0]).toEqual([
      1500,
      0.5,
      5,
      -0.0025,
      Number('1'.repeat(64)),
      '1'.repeat(65),
      'INF',
      'NaN',
      '-INF',
      '1e400',
      '1,5',
      '0x10',
      '1e',
      '.',
    ])
  })

  it('a shared string is named by a trimmed integer index; any other is no cell', async () => {
    const sst = `<sst xmlns="${NS_X}"><si><t>sıfır</t></si><si><t>bir</t></si><si><t>  </t></si></sst>`
    const indexes = [' 1 ', '+0', '0', '2', '3', '-1', '1.0', 'x', '', '99999999999999999999']
    const cells = indexes.map((v) => c(null, v, ' t="s"')).join('') + c(null, '1', ' t=" s "')
    const t = await rowsOf(worksheet(`<row r="1">${cells}</row>`), { sst })
    // Index 2 names a blank string, which is no filled cell; columns 4–10 hold none and are left out.
    expect([t?.rows, t?.columnNumbers]).toEqual([[['bir', 'sıfır', 'sıfır', 'bir']], [1, 2, 3, 11]])
    // Without a shared strings part no index names a string: the sheet is empty.
    expect(await rowsOf(worksheet(`<row r="1">${c(null, '0', ' t="s"')}</row>`))).toBeUndefined()
  })

  it('a cell style is s, 0 when absent; one that names no style is General', async () => {
    const cells = [
      c(null, '45306'),
      c(null, '45306', ' s="1"'),
      c(null, '45306', ' s=" 2 "'),
      c(null, '45306', ' s="3"'),
      c(null, '45306', ' s="x"'),
      c(null, '45306', ' s="-1"'),
    ].join('')
    const styles = { xfs: [14, 0, 9] }
    expect((await rowsOf(worksheet(`<row r="1">${cells}</row>`), { styles }))?.rows[0]).toEqual([
      '2024-01-15',
      45306,
      45306,
      45306,
      45306,
      45306,
    ])
    const t = tableOf(await book({ styles, sheets: [{ name: 'S', rows: [[{ v: '0.5', s: 2 }]] }] }))
    expect(t?.text).toBe('50%')
  })

  it('reads x:v only in a cell of a row of sheetData, and only its own text', async () => {
    const xml = worksheet(
      `<row r="1"><c r="A1"><v>1<x:b xmlns:x="${NS_X}">9</x:b>2</v></c><c r="B1" t="b"><v>1</v></c>` +
        `<c r="C1" t="str"><v> a </v></c><x r="D1"><v>4</v></x><c r="E1"><foo><v>5</v></foo></c></row>` +
        `<c r="A2"><v>6</v></c><foo><c r="F1"><v>8</v></c></foo>`,
      `<foo><row r="3"><c r="A3"><v>7</v></c></row></foo>`,
    )
    expect(await rowsOf(xml)).toMatchObject({ rows: [[12, true, ' a ']], rowNumbers: [1] })
  })

  it('reads the dates of the 1904 date system when workbookPr says so (XLSX-30)', async () => {
    const date = async (date1904?: '1' | 'true' | '0') =>
      tableOf(
        await book({ ...(date1904 && { date1904 }), styles: { xfs: [14] }, sheets: [{ name: 'S', rows: [[1]] }] }),
      )?.rows[0]?.[0]
    expect([await date(), await date('0'), await date('1'), await date('true')]).toEqual([
      '1900-01-01',
      '1900-01-01',
      '1904-01-02',
      '1904-01-02',
    ])
  })
})

describe('sheets the loop reads, skips or only counts', () => {
  it('an excluded hidden sheet is counted at its first filled cell and read no further', async () => {
    // The part breaks after its first filled cell: only a reading past that cell finds it broken.
    const xml = `<worksheet ${X}><sheetData><row r="1"><c r="A1"/><c r="B1"><v>1</v></c><c r="C1"><v>2</v></c></row>`
    for (const state of ['hidden', 'veryHidden', ' hidden '] as const) {
      const sheets: SheetSpec[] = [
        { name: 'Gizli', state: state as NonNullable<SheetSpec['state']>, xml },
        { name: 'S', rows: [['a']] },
      ]
      const r = await book({ sheets })
      expect([r.text, r.status, r.hidden.sheets, r.hidden.found, r.stats.sheets]).toEqual(['S\n\na', 'ok', 1, true, 1])
      const included = await book({ sheets }, { include: { hidden: true } })
      expect([included.text, included.hidden.sheets, included.warnings.map((w) => w.part)]).toEqual([
        'S\n\na',
        0,
        ['xl/worksheets/sheet1.xml'],
      ])
    }
    const visible = await book({
      sheets: [{ name: 'G', state: 'HIDDEN' as NonNullable<SheetSpec['state']>, rows: [['g']] }],
    })
    expect([visible.text, visible.hidden.sheets]).toEqual(['G\n\ng', 0])
  })

  it('an included hidden sheet is read with its hidden flag; an empty hidden sheet is not counted', async () => {
    const sheets: SheetSpec[] = [
      { name: 'G', state: 'hidden', rows: [['g']] },
      { name: 'B', state: 'hidden' },
    ]
    const r = await book({ sheets }, { include: { hidden: true } })
    expect([r.text, r.blocks.map((b) => b.source.format === 'xlsx' && b.source.hidden), r.hidden.sheets]).toEqual([
      'G\n\ng',
      [true, true],
      1,
    ])
    expect((await book({ sheets })).hidden.sheets).toBe(1)
  })

  it('an excluded hidden chart sheet gives no warning', async () => {
    const sheets: SheetSpec[] = [{ name: 'Grafik', kind: 'chartsheet', state: 'hidden' }]
    expect((await book({ sheets })).warnings).toEqual([])
    expect((await book({ sheets }, { include: { hidden: true } })).warnings.map((w) => w.kind)).toEqual(['chart'])
  })

  it('a part counted for an excluded hidden sheet is read again for a visible one, not for another hidden one', async () => {
    const sheets: SheetSpec[] = [
      { name: 'Gizli', state: 'hidden', rows: [['a']] },
      { name: 'Gizli 2', state: 'hidden', relId: 'rIdS1' },
      { name: 'Açık', relId: 'rIdS1' },
      { name: 'Gizli 3', state: 'hidden', relId: 'rIdS1' },
      { name: 'Açık 2', relId: 'rIdS1' },
    ]
    const r = await book({ sheets })
    expect([r.text, r.blocks[0]?.source.format === 'xlsx' && r.blocks[0].source.sheetNumber]).toEqual(['Açık\n\na', 3])
    expect(r.hidden.sheets).toBe(1)
    // A chart sheet named again warns once.
    const charts = await book({
      sheets: [
        { name: 'G', kind: 'chartsheet' },
        { name: 'G2', relId: 'rIdS1' },
      ],
    })
    expect(charts.warnings.map((w) => [w.kind, w.count])).toEqual([['chart', 1]])
  })

  it('a relationship of another kind, or an external one, names no sheet; a dialog or macro sheet is passed over', async () => {
    const REL = 'http://schemas.openxmlformats.org/officeDocument/2006/relationships/'
    const sheets: SheetSpec[] = [
      { name: 'Tema', relId: 'rIdTheme' },
      { name: 'Dış', relId: 'rIdOut' },
      { name: 'İletişim', kind: 'dialogsheet', rows: [['d']] },
      { name: 'S', rows: [['a']] },
    ]
    const workbookRels = [
      { id: 'rIdTheme', type: `${REL}theme`, target: 'worksheets/sheet4.xml' },
      { id: 'rIdOut', type: `${REL}worksheet`, target: 'worksheets/sheet4.xml', external: true },
    ]
    const r = await book({ sheets, workbookRels })
    expect([r.text, r.warnings.map((w) => w.message)]).toEqual([
      'S\n\na',
      [skipped('Relationship rIdTheme not found or not a sheet')],
    ])
    // A worksheet relationship to a dialog sheet's part reads it as a worksheet: the kind is the relationship's.
    const dialog = await book({
      sheets: [
        { name: 'D', kind: 'dialogsheet', rows: [['d']] },
        { name: 'W', relId: 'rIdW' },
      ],
      workbookRels: [{ id: 'rIdW', type: `${REL}worksheet`, target: 'dialogsheets/sheet1.xml' }],
    })
    expect([dialog.text, dialog.warnings.map((w) => w.message)]).toEqual([
      '',
      [skipped('Unexpected root element <x:dialogsheet>')],
    ])
  })

  it('a worksheet part that is missing is skipped on its own name', async () => {
    const r = await book({
      sheets: [
        { name: 'A', rows: [['a']] },
        { name: 'B', rows: [['b']] },
      ],
      extra: { 'xl/worksheets/sheet1.xml': null },
    })
    expect([r.text, r.warnings.map((w) => [w.part, w.message])]).toEqual([
      'B\n\nb',
      [['xl/worksheets/sheet1.xml', skipped('Part not found')]],
    ])
  })

  it('a sheet cut at maxCells gives the rows before the cut; the later cells are skipped and no sheet follows', async () => {
    const r = await book(
      {
        sheets: [
          {
            name: 'A',
            rows: [
              ['a', 'b'],
              ['c', 'd'],
              ['e', 'f'],
            ],
          },
          { name: 'B', rows: [['x']] },
        ],
      },
      { limits: { maxCells: 4 } },
    )
    expect([r.status, r.text, tableOf(r)?.source]).toEqual([
      'partial',
      tt('A\n\na | b\nc | d'),
      {
        format: 'xlsx',
        sheet: 'A',
        sheetNumber: 1,
        hidden: false,
        part: 'table',
        firstRow: 1,
        lastRow: 2,
        firstColumn: 1,
        lastColumn: 2,
      },
    ])
    expect(r.warnings.map((w) => [w.code, w.limit])).toEqual([['OUTPUT_TRUNCATED', 'maxCells']])
  })

  it('a sheet whose blocks stop the output is the last one read', async () => {
    const r = await book(
      {
        sheets: [
          { name: 'A', rows: [['a'], ['b']] },
          { name: 'B', rows: [['x']] },
        ],
      },
      { limits: { maxOutputChars: 5 } },
    )
    expect([r.status, r.text, r.stats.sheets]).toEqual(['partial', 'A\n\na', 1])
    expect(r.warnings.map((w) => [w.code, w.limit])).toEqual([['OUTPUT_TRUNCATED', 'maxOutputChars']])
  })
})

describe('the workbook part', () => {
  it('reads only x:sheets/x:sheet of the root; a sheet without a name has a table and no heading', async () => {
    const R = 'http://schemas.openxmlformats.org/officeDocument/2006/relationships'
    const workbook =
      `<workbook ${X} xmlns:r="${R}"><sheet name="Kök" r:id="rIdS1"/><foo><sheets><sheet name="İç" r:id="rIdS1"/></sheets></foo>` +
      '<sheets><sheet r:id="rIdS1"/><x><sheet name="Derin" r:id="rIdS1"/></x></sheets>' +
      '<bookViews><sheet name="Görünüm" r:id="rIdS2"/></bookViews></workbook>'
    const sheets = [
      { name: 'S', rows: [['a']] },
      { name: 'T', rows: [['b']] },
    ]
    const r = await book({ sheets, extra: { 'xl/workbook.xml': workbook } })
    expect(r.blocks).toMatchObject([{ kind: 'table', text: 'a', path: [], source: { sheet: '', sheetNumber: 1 } }])
  })

  it('without a relationships part, any listed sheet is CORRUPT, even one without an r:id', async () => {
    const corrupt = {
      code: 'CORRUPT',
      part: 'xl/_rels/workbook.xml.rels',
      message: 'The workbook has no relationships part',
    }
    for (const relId of ['', 'rIdS1', 'rIdYok']) {
      const f = asFailure(
        await readBook(buildXlsx({ sheets: [{ name: 'S', relId }], extra: { 'xl/_rels/workbook.xml.rels': null } })),
      )
      expect(f.error).toEqual(corrupt)
    }
    // So is a list too long to be held, of sheets without an r:id.
    const long = withEntries(xlsxFiles({ sheets: [] }), entries(1100, ''))
    delete long['xl/_rels/workbook.xml.rels']
    expect(asFailure(await readBook(zip(long))).error).toEqual(corrupt)
    const none = asSuccess(await readBook(buildXlsx({ sheets: [], extra: { 'xl/_rels/workbook.xml.rels': null } })))
    expect([none.status, none.warnings]).toEqual(['empty', []])
    // The workbook part is read first: a wrong root fails the document whether the rels part is missing or broken.
    const root = `<worksheet ${X}/>`
    for (const rels of [null, '<broken'])
      expect(
        asFailure(
          await readBook(
            buildXlsx({
              sheets: [{ name: 'S' }],
              extra: { 'xl/workbook.xml': root, 'xl/_rels/workbook.xml.rels': rels },
            }),
          ),
        ).error,
      ).toMatchObject({ part: 'xl/workbook.xml' })
  })

  it('the relationships part is the main part: broken, it is CORRUPT even without sheets', async () => {
    for (const sheets of [[], [{ name: 'S', rows: [[1]] }]]) {
      const f = asFailure(await readBook(buildXlsx({ sheets, extra: { 'xl/_rels/workbook.xml.rels': '<broken' } })))
      expect(f.error).toMatchObject({ code: 'CORRUPT', part: 'xl/_rels/workbook.xml.rels' })
    }
  })

  it('reads the first internal shared strings relationship; without one there are no shared strings', async () => {
    const REL = 'http://schemas.openxmlformats.org/officeDocument/2006/relationships/'
    const sst = (text: string) => `<sst xmlns="${NS_X}"><si><t>${text}</t></si></sst>`
    const r = await book({
      sheets: [{ name: 'S', rows: [[{ t: 's', v: '0' }]] }],
      sst: sst('ilk'),
      workbookRels: [{ id: 'rIdSst2', type: `${REL}sharedStrings`, target: 'other.xml' }],
      extra: { 'xl/other.xml': sst('ikinci') },
    })
    expect(r.text).toBe('S\n\nilk')
    const external = await book({
      sheets: [{ name: 'S', rows: [[{ t: 's', v: '0' }, 1]] }],
      workbookRels: [
        { id: 'rIdSst2', type: `${REL}sharedStrings`, target: 'https://example.com/sst.xml', external: true },
      ],
    })
    // The string cell names nothing: the table keeps the one column its row uses.
    expect(external.text).toBe('S\n\n1')
  })
})
