// The adversarial set of Plan 3 (roadmap §8.2, XLSX row; spec §9), through the root entry point.
import type { TableBlock } from '../../src/api/types.ts'
import { extract } from '../../src/index.ts'
import { asFailure, asSuccess } from '../helpers/common.ts'
import { heldWhileReading, MiB } from '../helpers/heap.ts'
import { buildXlsx, colName, type XlsxSpec } from '../helpers/xlsx.ts'

const NS = 'http://schemas.openxmlformats.org/spreadsheetml/2006/main'
const read = async (spec: XlsxSpec, opts = {}) => asSuccess(await extract(buildXlsx(spec), opts))
const sheetXml = (rows: string, after = '', before = '') =>
  `<worksheet xmlns="${NS}">${before}<sheetData>${rows}</sheetData>${after}</worksheet>`
const tableOf = (r: { blocks: readonly unknown[] }) => (r.blocks as TableBlock[]).find((b) => b.kind === 'table')

it('far-cell in every row: 10,000 rows of A and XFD are read whole, as two columns', {
  timeout: 60_000,
}, async () => {
  const rows = Array.from(
    { length: 10_000 },
    (_, k) => `<row r="${k + 1}"><c r="A${k + 1}"><v>1</v></c><c r="XFD${k + 1}"><v>2</v></c></row>`,
  ).join('')
  const r = await read({ sheets: [{ name: 'S', xml: sheetXml(rows) }] })
  const t = tableOf(r)
  expect([t?.rows.length, t?.rowNumbers?.at(-1), t?.source, r.status, r.warnings.map((w) => w.limit)]).toMatchObject([
    10_000,
    10_000,
    { firstRow: 1, lastRow: 10_000, firstColumn: 1, lastColumn: 16384 },
    'ok',
    [],
  ])
  expect(t?.columnNumbers).toEqual([1, 16384])
})

it('a far cell on the last of 20,000 narrow rows cuts at that row, never materializing the width (XLSX-20)', {
  timeout: 60_000,
}, async () => {
  const rows = Array.from(
    { length: 20_000 },
    (_, k) =>
      `<row r="${k + 1}"><c r="A${k + 1}"><v>1</v></c>${k + 1 === 20_000 ? '<c r="XFD20000"><v>2</v></c>' : ''}</row>`,
  ).join('')
  const r = await read({ sheets: [{ name: 'S', xml: sheetXml(rows) }] }, { limits: { maxCells: 30_000 } })
  const t = tableOf(r)
  expect([t?.rows.length, t?.source, r.status, r.warnings.map((w) => w.limit)]).toMatchObject([
    19_999,
    { firstRow: 1, lastRow: 19_999, firstColumn: 1, lastColumn: 1 },
    'partial',
    ['maxCells'],
  ])
})

it('a diagonal sheet is still cut by maxCells: rows × kept columns stays within it', { timeout: 60_000 }, async () => {
  const rows = Array.from(
    { length: 3000 },
    (_, k) => `<row r="${k + 1}"><c r="${colName(k + 1)}${k + 1}"><v>1</v></c></row>`,
  ).join('')
  const r = await read({ sheets: [{ name: 'S', xml: sheetXml(rows) }] })
  const t = tableOf(r)
  expect([r.status, t?.rows.length, t?.columnNumbers?.length, r.warnings.map((w) => w.limit)]).toEqual([
    'partial',
    2236,
    2236,
    ['maxCells'],
  ])
})

it('300,000 hidden whole-width <col> ranges finish quickly', { timeout: 30_000 }, async () => {
  const cols = `<cols>${'<col min="1" max="16384" hidden="1"/>'.repeat(300_000)}</cols>`
  const xml = sheetXml('<row r="1"><c r="A1"><f>X()</f></c><c r="B1"><v>1</v></c></row>', '', cols)
  const bytes = buildXlsx({ sheets: [{ name: 'S', xml }] })
  const t0 = performance.now()
  const r = asSuccess(await extract(bytes))
  expect([r.status, r.blocks, r.hidden.columns, r.warnings, performance.now() - t0 < 2000]).toEqual([
    'empty',
    [],
    1,
    [],
    true,
  ])
})

it('a 1M-character shared string referenced by 20,000 cells is cut at maxOutputChars with bounded memory', {
  timeout: 60_000,
}, async () => {
  // Heading 'S' (1) + separator (2) + 4 rows (4,000,003) fit in 5,000,000; 5 rows (5,000,004) would not.
  const rows = Array.from(
    { length: 20_000 },
    (_, k) => `<row r="${k + 1}"><c r="A${k + 1}" t="s"><v>0</v></c></row>`,
  ).join('')
  const bytes = buildXlsx({
    sst: `<sst xmlns="${NS}"><si><t>${'a'.repeat(1_000_000)}</t></si></sst>`,
    sheets: [{ name: 'S', xml: sheetXml(rows) }],
  })
  // The archive is built before the measure starts; the check count keeps a reader that rarely checks the signal (and
  // so is rarely sampled) from passing with held ≈ 0, as in X6.
  const { held, checks, r } = await heldWhileReading(bytes, { limits: { maxOutputChars: 5_000_000 } })
  expect([r.status, tableOf(r)?.rows.length, r.warnings.map((w) => w.limit)]).toEqual([
    'partial',
    4,
    ['maxOutputChars'],
  ])
  expect(checks).toBeGreaterThan(64 * 4)
  expect(held).toBeLessThan(32 * MiB)
})

it('hidden rows and columns that reference a 4M-character shared string cost no time per character (default options)', {
  timeout: 120_000,
}, async () => {
  // Shared string 0 has 4,000,000 characters, 1 is 'x' and 2 is 'v'. Row 1 is hidden and has 150 cells; column B is
  // hidden and has a cell in each of rows 2–151, whose column A is 'v'. Every hidden cell references `ref`. A hidden
  // cell is left out without being charged to any limit, so testing whether it is filled must not read the whole
  // string (normalizing it costs some 300 × 4M characters). The baseline: the same workbook referencing 'x'.
  const sst = `<sst xmlns="${NS}"><si><t>${'a'.repeat(4_000_000)}</t></si><si><t>x</t></si><si><t>v</t></si></sst>`
  const workbook = (ref: number) => {
    const cells = Array.from({ length: 150 }, (_, k) => `<c r="${colName(k + 1)}1" t="s"><v>${ref}</v></c>`)
    const rows = Array.from(
      { length: 150 },
      (_, k) => `<row r="${k + 2}"><c r="A${k + 2}" t="s"><v>2</v></c><c r="B${k + 2}" t="s"><v>${ref}</v></c></row>`,
    )
    const cols = '<cols><col min="2" max="2" hidden="1"/></cols>'
    const xml = sheetXml(`<row r="1" hidden="1">${cells.join('')}</row>${rows.join('')}`, '', cols)
    return buildXlsx({ sst, sheets: [{ name: 'S', xml }] })
  }
  const timed = async (bytes: Uint8Array) => {
    const started = performance.now()
    const r = asSuccess(await extract(bytes))
    return { r, ms: performance.now() - started }
  }
  const small = workbook(1)
  const large = workbook(0)
  // Compiles the path first.
  await timed(small)
  const baseline = await timed(small)
  const probe = await timed(large)
  expect(probe.r).toEqual(baseline.r)
  expect([probe.r.status, tableOf(probe.r)?.rows.length, probe.r.hidden]).toMatchObject([
    'ok',
    150,
    { rows: 1, columns: 1 },
  ])
  expect(probe.ms).toBeLessThan(5 * baseline.ms + 50)
})

it('a lying sst@count and out-of-range indexes give null cells and General formats', async () => {
  const r = await read({
    sst: `<sst xmlns="${NS}" count="4294967296" uniqueCount="4294967296"><si><t>tek</t></si></sst>`,
    styles: { xfs: [0, 14] },
    sheets: [
      {
        name: 'S',
        rows: [
          [
            { t: 's', v: '0' },
            { t: 's', v: '1' },
            { t: 's', v: '-1' },
            { t: 's', v: '0.5' },
            { v: '45306', s: '4294967296' },
            { v: '45306', s: 1 },
          ],
        ],
      },
    ],
  })
  // The cells of columns 2–4 are null: those columns hold no filled cell and are left out.
  expect([tableOf(r)?.rows, tableOf(r)?.columnNumbers]).toEqual([[['tek', 45306, '2024-01-15']], [1, 5, 6]])
})

it('100,000 overlapping whole-sheet merges finish quickly (merge visit bound)', async () => {
  const merges = `<mergeCells count="100000">${'<mergeCell ref="A1:XFD1048576"/>'.repeat(100_000)}</mergeCells>`
  const xml = sheetXml(
    '<row r="1"><c r="A1"><v>1</v></c><c r="B1"><v>2</v></c></row><row r="2"><c r="A2"><v>3</v></c></row>',
    merges,
  )
  const bytes = buildXlsx({ sheets: [{ name: 'S', xml }] })
  const t0 = performance.now()
  const r = asSuccess(await extract(bytes))
  expect([tableOf(r)?.rows, performance.now() - t0 < 2000]).toEqual([[[1]], true])
})

it('rows and cells out of order are dropped, not reordered; a repeated row element continues its row', async () => {
  const xml = sheetXml(
    '<row r="5"><c r="D5"><v>4</v></c><c r="B5"><v>2</v></c></row><row r="3"><c r="A3"><v>9</v></c></row>' +
      '<row r="5"><c r="E5"><v>5</v></c></row><row r="6"><c r="A6"><v>6</v></c></row>',
  )
  const t = tableOf(await read({ sheets: [{ name: 'S', xml }] }))
  expect([t?.rows, t?.rowNumbers, t?.columnNumbers]).toEqual([
    [
      [null, 4, 5],
      [6, null, null],
    ],
    [5, 6],
    [1, 4, 5],
  ])
})

it('a shared formula of 100,000 cells is never expanded: one warning with its count', { timeout: 30_000 }, async () => {
  const followers = Array.from(
    { length: 99_999 },
    (_, k) => `<row r="${k + 2}"><c r="A${k + 2}"><f t="shared" si="0"/></c></row>`,
  ).join('')
  const xml = sheetXml(
    `<row r="1"><c r="A1"><f t="shared" ref="A1:A100000" si="0">1+1</f><v>2</v></c></row>${followers}`,
  )
  const r = await read({ sheets: [{ name: 'S', xml }] })
  expect([tableOf(r)?.rows, r.warnings.map((w) => [w.code, w.count])]).toEqual([
    [[2]],
    [['FORMULA_RESULT_MISSING', 99_999]],
  ])
})

it('an excluded hidden sheet is inflated only to its first filled cell (maxTotalBytes)', {
  timeout: 30_000,
}, async () => {
  const rows = Array.from(
    { length: 100_000 },
    (_, k) => `<row r="${k + 1}"><c r="A${k + 1}" t="inlineStr"><is><t>gizli ${k}</t></is></c></row>`,
  ).join('')
  const spec: XlsxSpec = {
    sheets: [
      { name: 'V', rows: [['v']] },
      { name: 'H', state: 'hidden', xml: sheetXml(rows) },
    ],
  }
  const limits = { maxTotalBytes: 1024 * 1024 }
  const off = await read(spec, { limits })
  expect([off.text, off.hidden.sheets]).toEqual(['V\n\nv', 1])
  const on = asFailure(await extract(buildXlsx(spec), { limits, include: { hidden: true } }))
  expect(on.error).toMatchObject({ code: 'LIMIT_EXCEEDED', limit: 'maxTotalBytes' })
})

it('an excluded hidden sheet larger than maxEntryBytes is still only probed; read whole, it fails at once', {
  timeout: 30_000,
}, async () => {
  const rows = Array.from(
    { length: 100_000 },
    (_, k) => `<row r="${k + 1}"><c r="A${k + 1}" t="inlineStr"><is><t>gizli ${k}</t></is></c></row>`,
  ).join('')
  const spec: XlsxSpec = {
    sheets: [
      { name: 'V', rows: [['v']] },
      { name: 'H', state: 'hidden', xml: sheetXml(rows) },
    ],
  }
  const limits = { maxEntryBytes: 1024 * 1024 }
  const off = await read(spec, { limits })
  expect([off.text, off.hidden.sheets]).toEqual(['V\n\nv', 1])
  const on = asFailure(await extract(buildXlsx(spec), { limits, include: { hidden: true } }))
  expect(on.error).toMatchObject({ code: 'LIMIT_EXCEEDED', limit: 'maxEntryBytes', part: 'xl/worksheets/sheet2.xml' })
})

it('a worksheet nested past maxXmlDepth fails with LIMIT_EXCEEDED, never skipped', async () => {
  const deep = '<extLst>'.repeat(600) + '</extLst>'.repeat(600)
  const f = asFailure(await extract(buildXlsx({ sheets: [{ name: 'S', xml: sheetXml('', deep) }] })))
  expect(f.error).toMatchObject({ code: 'LIMIT_EXCEEDED', limit: 'maxXmlDepth', part: 'xl/worksheets/sheet1.xml' })
})

it('names like __proto__ are plain keys: sheet name, part name, relationship id', async () => {
  const r = await read({
    sheets: [
      { name: '__proto__', relId: '__proto__', relsId: '__proto__', rows: [['a']] },
      { name: 'constructor', rows: [['b']] },
    ],
    paths: { sheets: ['xl/worksheets/__proto__.xml', 'xl/worksheets/constructor.xml'] },
  })
  expect(r.text).toBe('__proto__\n\na\n\nconstructor\n\nb')
})

it('a workbook that names 1,500 missing sheet parts gives a bounded result (spec §9)', {
  timeout: 30_000,
}, async () => {
  const sheets = Array.from({ length: 1500 }, (_, k) => ({ name: `S${k}`, rows: [['x']] }))
  const extra = Object.fromEntries(sheets.map((_, k) => [`xl/worksheets/sheet${k + 1}.xml`, null]))
  const r = await read({ sheets, extra })
  expect([r.blocks, r.status, r.warnings.length, r.warnings.at(-1)?.message]).toEqual([
    [],
    'partial',
    1001,
    'More parts could not be read and were skipped; only the first 1,000 are named',
  ])
})

it('a relationship target of 1M characters named by 2,000 sheets costs no more time than a short one (CEK-1)', async () => {
  // 2.4.0 resolved the target again for each sheet, some 20 ms for each megabyte of it: 40 seconds here.
  const sheets = Array.from({ length: 2000 }, (_, i) => `<sheet name="S${i}" sheetId="${i + 1}" r:id="rIdS1"/>`)
  const workbook = `<workbook xmlns="${NS}" xmlns:r="http://schemas.openxmlformats.org/officeDocument/2006/relationships"><sheets>${sheets.join('')}</sheets></workbook>`
  const rels = (target: string) =>
    '<Relationships xmlns="http://schemas.openxmlformats.org/package/2006/relationships"><Relationship Id="rIdS1" ' +
    `Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/worksheet" Target="${target}"/></Relationships>`
  const book = (target: string) =>
    buildXlsx({
      sheets: [{ name: 'S', rows: [[1]] }],
      styles: null,
      extra: { 'xl/workbook.xml': workbook, 'xl/_rels/workbook.xml.rels': rels(target) },
    })
  const timed = async (bytes: Uint8Array) => {
    const started = performance.now()
    const r = asSuccess(await extract(bytes))
    return { r, ms: performance.now() - started }
  }
  // The baseline names a part that is not found, as the long target does once it is past the bound.
  const short = book('worksheets/missing.xml')
  const long = book(`${'a/../'.repeat(200_000)}worksheets/sheet1.xml`)
  await timed(short) // compiles the path first
  const baseline = await timed(short)
  const probe = await timed(long)
  expect([probe.r.status, probe.r.warnings.map((w) => w.code)]).toEqual(['partial', ['PART_SKIPPED']])
  expect(probe.ms).toBeLessThan(5 * baseline.ms + 500)
})
