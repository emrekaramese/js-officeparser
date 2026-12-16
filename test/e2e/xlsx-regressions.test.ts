// Ek A (spec §11): one regression test per XLSX item of the officeparser audit (X1–X11) and D11, through the root
// entry point, which reads XLSX since 2.2.0.
import type { TableBlock } from '../../src/api/types.ts'
import { extract } from '../../src/index.ts'
import { asSuccess, tt } from '../helpers/common.ts'
import { heldWhileReading, MiB } from '../helpers/heap.ts'
import { buildXlsx, type XlsxSpec, xdr, xlsxFiles } from '../helpers/xlsx.ts'
import { zip } from '../helpers/zip.ts'

const NS = 'http://schemas.openxmlformats.org/spreadsheetml/2006/main'
const read = async (spec: XlsxSpec, opts = {}) => asSuccess(await extract(buildXlsx(spec), opts))
const tableOf = (r: { blocks: readonly unknown[] }, i = 0) =>
  (r.blocks as TableBlock[]).filter((b) => b.kind === 'table')[i]

it('X1: numbers are written with 15 significant digits, percents as percents', async () => {
  const r = await read({
    styles: { xfs: [0, 9, 10] },
    sheets: [{ name: 'S', rows: [[0.30000000000000004, { v: '0.19', s: 1 }, { v: '0.1234', s: 2 }, 1 / 3]] }],
  })
  expect([tableOf(r)?.rows, tableOf(r)?.text]).toEqual([
    [[0.30000000000000004, 0.19, 0.1234, 1 / 3]],
    tt('0.3 | 19% | 12.34% | 0.333333333333333'),
  ])
})

it('X2: every sheet gets its name heading; empty cells keep the columns aligned', async () => {
  const r = await read({
    sheets: [
      {
        name: 'A',
        rows: [
          ['a', null, 'c'],
          [null, 'b'],
        ],
      },
      { name: 'B', rows: [['x']] },
    ],
  })
  expect(r.text).toBe('A\n\na\t\tc\n\tb\n\nB\n\nx')
})

it('X3: _xHHHH_ escapes are decoded once, in shared and inline strings', async () => {
  const r = await read({
    sheets: [{ name: 'S', rows: [['satır_x000D_\nsonu', { t: 'inlineStr', is: '<t>_x005F_x0041_ ve _x0041_</t>' }]] }],
  })
  expect(tableOf(r)?.rows).toEqual([['satır\nsonu', '_x0041_ ve A']])
})

it('X4: parts are found through relationships, whatever their names', async () => {
  const spec: XlsxSpec = {
    sheets: [
      { name: 'İlk', rows: [['a', 1]] },
      { name: 'İkinci', rows: [['b']] },
    ],
    styles: { xfs: [0] },
    paths: {
      workbook: 'xl/kitap.xml',
      sheets: ['xl/sayfalar/bir.xml', 'veri/iki.xml'],
      sst: 'xl/metinler.xml',
      styles: 'xl/bicim.xml',
    },
  }
  // No part is where Excel puts it: only the content type Override and the relationships name them.
  expect(Object.keys(xlsxFiles(spec)).filter((name) => !name.endsWith('.rels'))).toEqual([
    '[Content_Types].xml',
    'xl/kitap.xml',
    'xl/sayfalar/bir.xml',
    'veri/iki.xml',
    'xl/metinler.xml',
    'xl/bicim.xml',
  ])
  expect((await read(spec)).text).toBe(tt('İlk\n\na | 1\n\nİkinci\n\nb'))
})

it('X5: CJK and Thai built-in date formats are dates', async () => {
  const r = await read({
    styles: { xfs: [0, 27, 31, 50, 57, 71, 81] },
    sheets: [{ name: 'S', rows: [[1, 2, 3, 4, 5, 6].map((s) => ({ v: '45306', s }))] }],
  })
  expect(tableOf(r)?.rows).toEqual([Array(6).fill('2024-01-15')])
})

describe('X6: a large sheet is read with memory proportional to the output', () => {
  // 200,000 rows of a shared string, two numbers, a date and an inline string: about 30 MB of sheet XML.
  const bigSheet = (rows: number) => {
    const out: string[] = [`<worksheet xmlns="${NS}"><sheetData>`]
    for (let i = 1; i <= rows; i++)
      out.push(
        `<row r="${i}"><c r="A${i}" t="s"><v>${i % 1000}</v></c><c r="B${i}"><v>${i}</v></c><c r="C${i}"><v>${i / 7}</v></c>` +
          `<c r="D${i}" s="1"><v>${45000 + (i % 3000)}</v></c><c r="E${i}" t="inlineStr"><is><t>satır ${i}</t></is></c></row>`,
      )
    out.push('</sheetData></worksheet>')
    return out.join('')
  }
  const sst = `<sst xmlns="${NS}">${Array.from({ length: 1000 }, (_, k) => `<si><t>metin ${k}</t></si>`).join('')}</sst>`
  // Built on first use, so that running another test of the file (-t X1) does not build and compress 30 MB.
  let cached: Uint8Array | undefined
  const bytes = (): Uint8Array =>
    (cached ??= buildXlsx({ styles: { xfs: [0, 14] }, sst, sheets: [{ name: 'Büyük', xml: bigSheet(200_000) }] }))
  // heldWhileReading gets the archive already built: its measure starts once its arguments are evaluated. `held` is
  // sampled at every 64th check of the signal (one per chunk and per 65,536 tokens): the check counts keep a reader
  // that rarely checks from passing with held ≈ 0 (as in pptx-regressions: 64 × 10 for 2e7 characters, 64 × 50 for
  // 1e8).

  it('under the default limits: held under three times what the result keeps, plus 32 MiB', {
    timeout: 60_000,
  }, async () => {
    const { held, kept, checks, r } = await heldWhileReading(bytes())
    expect([r.status, tableOf(r)?.rows.length, tableOf(r)?.rows[199_999]?.[4]]).toEqual(['ok', 200_000, 'satır 200000'])
    expect(checks).toBeGreaterThan(64 * 10)
    expect(held).toBeLessThan(3 * kept + 32 * MiB)
  })
  it('with maxCells 50,000: held under 16 MiB, cut at a row', { timeout: 60_000 }, async () => {
    const { held, checks, r } = await heldWhileReading(bytes(), { limits: { maxCells: 50_000 } })
    expect([r.status, tableOf(r)?.rows.length, tableOf(r)?.source]).toMatchObject([
      'partial',
      10_000,
      { lastRow: 10_000 },
    ])
    expect(checks).toBeGreaterThan(64 * 10)
    expect(held).toBeLessThan(16 * MiB)
  })
  it('one inline cell of 100M characters is held only as far as an output could show it', {
    timeout: 60_000,
  }, async () => {
    // The 100 MB of sheet XML is a temporary of the build, not a local the measure's base could count and then lose.
    const huge = buildXlsx({
      sheets: [
        {
          name: 'S',
          xml: `<worksheet xmlns="${NS}"><sheetData><row r="1"><c r="A1" t="inlineStr"><is><t>${'a'.repeat(1e8)}</t></is></c></row></sheetData></worksheet>`,
        },
      ],
    })
    const { held, checks, r } = await heldWhileReading(huge)
    expect([r.status, r.text, r.warnings.map((w) => w.limit)]).toEqual(['partial', '', ['maxOutputChars']])
    expect(checks).toBeGreaterThan(64 * 50)
    expect(held).toBeLessThan(64 * MiB)
  })
})

it('X7: attributes are read by the tokenizer: single quotes everywhere, string indexes stay strings', async () => {
  // '007' is a numeric-looking shared string: read through t='s', it stays the string, never the index 1 or 7.
  const files = xlsxFiles({ sheets: [{ name: 'S', rows: [['metin', '007', 5]] }] })
  const single = Object.fromEntries(
    Object.entries(files).map(([name, data]) => [
      name,
      typeof data === 'string' ? data.replace(/="([^"]*)"/g, "='$1'") : data,
    ]),
  )
  expect(single['xl/worksheets/sheet1.xml']).toContain("<c r='B1' t='s'><v>1</v></c>")
  const r = asSuccess(await extract(zip(single)))
  expect([tableOf(r)?.rows, r.text]).toEqual([[['metin', '007', 5]], tt('S\n\nmetin | 007 | 5')])
})

it('X8: text boxes in drawings are read', async () => {
  const r = await read({ sheets: [{ name: 'S', rows: [['a']], drawing: xdr.textBox(['Kutu metni']) }] })
  expect(r.text).toBe('S\n\na\n\nKutu metni')
})

it('X9: inline strings keep their spaces in rows; CDATA and CR do not leak', async () => {
  const r = await read({
    sheets: [
      {
        name: 'S',
        rows: [
          [
            { t: 'inlineStr', is: '<t xml:space="preserve">  baş  </t>' },
            { t: 'inlineStr', is: '<t><![CDATA[a&b]]>&#13;</t>' },
          ],
        ],
      },
    ],
  })
  expect([tableOf(r)?.rows, tableOf(r)?.text]).toEqual([[['  baş  ', 'a&b\n']], tt('baş | a&b')])
})

it('X10: an IMAGE() cell gives its cached value and an UNSUPPORTED_CONTENT warning; rich-value parts are never read', async () => {
  // Both parts are linked from the workbook as Excel links them, and broken: reading either would add PART_SKIPPED.
  const r = await read({
    sheets: [{ name: 'S', rows: [[{ t: 'e', vm: 1, v: '#VALUE!' }]] }],
    workbookRels: [
      {
        id: 'rIdMeta',
        type: 'http://schemas.openxmlformats.org/officeDocument/2006/relationships/sheetMetadata',
        target: 'metadata.xml',
      },
      {
        id: 'rIdRv',
        type: 'http://schemas.microsoft.com/office/2017/06/relationships/rdRichValue',
        target: 'richData/rdrichvalue.xml',
      },
    ],
    extra: { 'xl/metadata.xml': '<metadata', 'xl/richData/rdrichvalue.xml': '<rvData' },
  })
  expect([r.status, tableOf(r)?.rows, r.warnings.map((w) => [w.code, w.kind])]).toEqual([
    'ok',
    [['#VALUE!']],
    [['UNSUPPORTED_CONTENT', 'richvalue']],
  ])
})

it('X11: hidden and very hidden sheets and filtered rows are left out, counted, and marked with include.hidden', async () => {
  const spec: XlsxSpec = {
    sheets: [
      {
        name: 'Liste',
        rows: [
          ['Ad', 'Şehir'],
          ['Ali', 'İzmir'],
          { hidden: '1', cells: ['Can', 'Van'] },
          { hidden: '1', cells: ['Ece', 'Muş'] },
        ],
      },
      { name: 'Gizli', state: 'hidden', rows: [['g']] },
      { name: 'Çok gizli', state: 'veryHidden', rows: [['vh']] },
    ],
  }
  const off = await read(spec)
  expect([off.text, off.hidden]).toEqual([
    tt('Liste\n\nAd | Şehir\nAli | İzmir'),
    {
      found: true,
      included: false,
      complete: true,
      slides: 0,
      sheets: 2,
      rows: 2,
      columns: 0,
      shapes: 0,
      paragraphs: 0,
    },
  ])
  const on = await read(spec, { include: { hidden: true } })
  expect([
    tableOf(on)?.hiddenRows,
    on.blocks.filter((b) => b.source.format === 'xlsx' && b.source.hidden).length,
    on.hidden.sheets,
  ]).toEqual([[3, 4], 4, 2])
})

it('D11: formulas without cached values (openpyxl) give one FORMULA_RESULT_MISSING warning per sheet', async () => {
  const r = await read({
    styles: null,
    sheets: [
      { name: 'A', rows: [[{ t: 'inlineStr', is: '<t>x</t>' }, { f: 'SUM(1,2)' }, { f: 'NOW()' }]] },
      { name: 'B', rows: [[{ f: 'A!B1' }]] },
    ],
  })
  expect(r.warnings.map((w) => [w.code, w.part, w.count])).toEqual([
    ['FORMULA_RESULT_MISSING', 'xl/worksheets/sheet1.xml', 2],
    ['FORMULA_RESULT_MISSING', 'xl/worksheets/sheet2.xml', 1],
  ])
  expect([r.status, r.text]).toEqual(['ok', 'A\n\nx'])
})

it('a sparse sheet: only the used columns are written, one separator between two of them (XP-1, TEST-6)', async () => {
  const used = [1, 2, 3, 8, 13, 18, 20]
  const row = (values: Array<string | number | undefined>): Array<string | number | null> => {
    const cells: Array<string | number | null> = new Array(20).fill(null)
    used.forEach((column, i) => {
      const value = values[i]
      if (value !== undefined) cells[column - 1] = value
    })
    return cells
  }
  const rows = [
    row(['No', 'Date', 'Customer', 'Qty', 'Unit', 'Tax', 'Total']),
    row([200, 201, 'Customer 1', 203, 204, 205, 206]),
    row([300, 301, 'Customer 2', 303, 304, 305, 306]),
    row([400, 401, 'Customer 3', 403, 404, 405, 406]),
    row(['Grand total', undefined, undefined, undefined, undefined, undefined, 9999]),
  ]
  const t = tableOf(await read({ sheets: [{ name: 'S', rows }] }, { tableText: 'tab' }))
  const values = t?.rows.flat().filter((cell) => cell !== null).length
  const separators = (t?.text.split('\t').length ?? 0) - 1
  expect([t?.columnNumbers, values, separators]).toEqual([[1, 2, 3, 8, 13, 18, 20], 30, 30])
  expect(t?.text).toBe(
    'No\tDate\tCustomer\tQty\tUnit\tTax\tTotal\n200\t201\tCustomer 1\t203\t204\t205\t206\n' +
      '300\t301\tCustomer 2\t303\t304\t305\t306\n400\t401\tCustomer 3\t403\t404\t405\t406\nGrand total\t\t\t\t\t\t9999',
  )
})
it('a far cell in the first sheet does not stop the workbook', async () => {
  const sheet = (n: number, far: boolean) => ({
    name: `S${n}`,
    rows: Array.from({ length: 1000 }, (_, k) => ({
      r: k + 1,
      cells: [`s${n}-${k + 1}`, k + 1, ...(far && k === 0 ? [{ r: 'XFD1', v: '9' }] : [])],
    })),
  })
  const r = await read({ sheets: [sheet(1, true), sheet(2, false), sheet(3, false)] })
  expect([r.status, r.stats.sheets, r.warnings, tableOf(r)?.rows.length, tableOf(r)?.columnNumbers]).toEqual([
    'ok',
    3,
    [],
    1000,
    [1, 2, 16384],
  ])
})
