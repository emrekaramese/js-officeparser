import { DocError } from '../../../../src/api/errors.ts'
import { resolveOptions } from '../../../../src/api/options.ts'
import type { Block, Cell, ExtractOptions, TableBlock } from '../../../../src/api/types.ts'
import { ResultBuilder, StopReading } from '../../../../src/core/result.ts'
import { SheetBuilder, type SheetInfo } from '../../../../src/formats/sheet/builder.ts'

const SALES: SheetInfo = { name: 'Satış', number: 2, hidden: false }
const setup = (opts: ExtractOptions = {}, sheet: SheetInfo = SALES) => {
  const out = new ResultBuilder('xlsx', resolveOptions(opts))
  return { out, sb: new SheetBuilder(out, sheet) }
}
const put = (
  sb: SheetBuilder,
  row: number,
  column: number,
  value: Cell,
  display = value === null ? '' : String(value),
) => sb.cells(row, column, 1, value, display)
type Part = 'sheet-name' | 'table' | 'drawing'
const src = (sheet: SheetInfo, part: Part, range?: readonly [number, number, number, number]) => ({
  format: 'xlsx' as const,
  sheet: sheet.name,
  sheetNumber: sheet.number,
  hidden: sheet.hidden,
  part,
  ...(range === undefined
    ? {}
    : { firstRow: range[0], lastRow: range[1], firstColumn: range[2], lastColumn: range[3] }),
})
const heading = (sheet: SheetInfo = SALES) => ({
  kind: 'heading',
  level: 1,
  text: sheet.name,
  path: [],
  source: src(sheet, 'sheet-name'),
})
const tableOf = (r: { blocks: readonly Block[] }) => r.blocks.find((b): b is TableBlock => b.kind === 'table')

it('adds the sheet-name heading and one table of the filled rows and columns (XLSX-09, -17…-23, -26, -27)', () => {
  const { out, sb } = setup()
  expect([put(sb, 2, 2, 'Ürün'), put(sb, 2, 4, 'Fiyat'), put(sb, 5, 3, 42), sb.cells(5, 4, 1, 0.19, '19%')]).toEqual([
    true,
    true,
    true,
    true,
  ])
  sb.end()
  const r = out.finish({})
  expect(r.blocks).toEqual([
    heading(),
    {
      kind: 'table',
      text: 'Ürün |  | Fiyat\n | 42 | 19%',
      path: ['Satış'],
      source: src(SALES, 'table', [2, 5, 2, 4]),
      rows: [
        ['Ürün', null, 'Fiyat'],
        [null, 42, 0.19],
      ],
      rowNumbers: [2, 5],
      columnNumbers: [2, 3, 4],
    },
  ])
  expect([r.status, r.stats.sheets, r.text]).toEqual(['ok', 1, 'Satış\n\nÜrün |  | Fiyat\n | 42 | 19%'])
})

it('a sheet without a filled cell adds nothing and is not counted (XLSX-10)', () => {
  const { out, sb } = setup()
  expect([put(sb, 1, 1, null), put(sb, 1, 2, '  \n '), put(sb, 3, 1, '')]).toEqual([true, true, true])
  sb.end()
  const r = out.finish({})
  expect([r.blocks, r.status, r.stats.sheets]).toEqual([[], 'empty', 0])
})

it('keeps string cells as given in rows; the text uses the display form (XLSX-15, -29, -33)', () => {
  const { out, sb } = setup()
  put(sb, 1, 1, '  a  b ')
  put(sb, 1, 2, 'x\ny')
  sb.cells(1, 3, 1, true, 'TRUE')
  sb.end()
  const t = tableOf(out.finish({}))
  expect([t?.rows, t?.text]).toEqual([[['  a  b ', 'x\ny', true]], 'a b | x y | TRUE'])
})

it('the heading and path use the normalized name, source.sheet the name as written; a blank name adds no heading', () => {
  const a = setup({}, { name: '  Q1  2024 ', number: 1, hidden: false })
  put(a.sb, 1, 1, 'x')
  a.sb.end()
  const sheetOf = (b: Block) => ('sheet' in b.source ? b.source.sheet : undefined)
  expect(a.out.finish({}).blocks.map((b) => [b.kind, b.text, b.path, sheetOf(b)])).toEqual([
    ['heading', 'Q1 2024', [], '  Q1  2024 '],
    ['table', 'x', ['Q1 2024'], '  Q1  2024 '],
  ])
  const b = setup({}, { name: ' ', number: 1, hidden: false })
  put(b.sb, 1, 1, 'x')
  b.sb.end()
  expect(b.out.finish({}).blocks.map((x) => [x.kind, x.path])).toEqual([['table', []]])
})

it('drops a cell or run out of order; runs and repeated rows are stored without materializing (XLSX-07)', () => {
  const { out, sb } = setup()
  expect([put(sb, 3, 1, 'a'), put(sb, 2, 1, 'b'), put(sb, 3, 1, 'c'), put(sb, 3, 3, 'd'), put(sb, 3, 2, 'e')]).toEqual([
    true,
    true,
    true,
    true,
    true,
  ])
  expect([sb.cells(4, 2, 3, 'x', 'x'), sb.repeatRow(4, 2), put(sb, 5, 1, 'late'), sb.repeatRow(3, 5)]).toEqual([
    true,
    true,
    true,
    true,
  ])
  sb.end()
  const t = tableOf(out.finish({}))
  expect([t?.rows, t?.rowNumbers, t?.columnNumbers]).toEqual([
    [
      ['a', null, 'd', null],
      [null, 'x', 'x', 'x'],
      [null, 'x', 'x', 'x'],
      [null, 'x', 'x', 'x'],
    ],
    [3, 4, 5, 6],
    [1, 2, 3, 4],
  ])
})

it('drops cells past XFD or row 1,048,576 and clips a run at XFD', () => {
  const { out, sb } = setup()
  put(sb, 1, 16385, 'far')
  sb.cells(1, 16382, 10, 'r', 'r')
  put(sb, 1048577, 1, 'below')
  sb.end()
  const t = tableOf(out.finish({}))
  expect([t?.rows, t?.columnNumbers]).toEqual([[['r', 'r', 'r']], [16382, 16383, 16384]])
})

it('holds the rows maxCells can output plus one; the table is cut at a row and names the last kept row (XLSX-19, -20)', () => {
  const { out, sb } = setup({ limits: { maxCells: 16384 * 3 } })
  const accepted: boolean[] = []
  for (let row = 1; row <= 6; row++) accepted.push(put(sb, row, 1, 'a'), put(sb, row, 16384, 'b'))
  expect(() => sb.end()).toThrow(StopReading)
  const r = out.finish({})
  const t = tableOf(r)
  expect(accepted).toEqual([true, true, true, true, true, true, true, true, false, false, false, false])
  expect([t?.rowNumbers, t?.source, t?.rows.length, t?.rows[0]?.length, t?.rows[0]?.[16383]]).toEqual([
    [1, 2, 3],
    src(SALES, 'table', [1, 3, 1, 16384]),
    3,
    16384,
    'b',
  ])
  expect([r.status, r.stats.sheets, r.warnings.map((w) => [w.code, w.limit])]).toEqual([
    'partial',
    1,
    [['OUTPUT_TRUNCATED', 'maxCells']],
  ])
})

it('a cell that widens the range late cuts at its row (XLSX-20)', () => {
  // Every first-cell check sees width 1; without the widening check end() would build 50 × 16384 cells.
  const { out, sb } = setup({ limits: { maxCells: 100 } })
  for (let row = 1; row <= 50; row++) expect(put(sb, row, 1, 'a')).toBe(true)
  expect(put(sb, 50, 16384, 'z')).toBe(false)
  expect(put(sb, 51, 1, 'a')).toBe(false)
  expect(() => sb.end()).toThrow(StopReading)
  const r = out.finish({})
  const t = tableOf(r)
  expect([t?.rows.length, t?.rowNumbers?.at(-1), t?.columnNumbers, r.warnings.map((w) => [w.code, w.limit])]).toEqual([
    49,
    49,
    [1],
    [['OUTPUT_TRUNCATED', 'maxCells']],
  ])
})

it('caps source.sheet at 200 characters; the heading keeps the whole name', () => {
  const { out, sb } = setup({}, { name: 'n'.repeat(100_000), number: 1, hidden: false })
  put(sb, 1, 1, 'x')
  sb.end()
  const r = out.finish({})
  expect(r.blocks.length).toBe(2)
  expect(
    r.blocks.every((b) => b.source.format === 'xlsx' && b.source.sheet.length === 200 && b.source.sheet.endsWith('…')),
  ).toBe(true)
  expect([r.blocks[0]?.text.length, r.blocks[1]?.path[0]?.length]).toEqual([100_000, 200])
})

it('holds raw text up to maxOutputChars; a row over it alone is dropped whole', () => {
  const { out, sb } = setup({ limits: { maxOutputChars: 20 } })
  expect([put(sb, 1, 1, 'a'.repeat(15)), put(sb, 1, 2, 'b'.repeat(15)), put(sb, 2, 1, 'c')]).toEqual([
    true,
    false,
    false,
  ])
  expect(() => sb.end()).toThrow(StopReading)
  const r = out.finish({})
  expect([r.blocks, r.status, r.warnings.map((w) => [w.code, w.limit])]).toEqual([
    [],
    'partial',
    [['OUTPUT_TRUNCATED', 'maxOutputChars']],
  ])
})

it('a heading left without its table is rolled back (XLSX-37)', () => {
  // 8 characters are held (under maxOutputChars), but after the heading and its separator only 3 fit.
  const { out, sb } = setup({ limits: { maxOutputChars: 10 } })
  put(sb, 1, 1, 'abcdefgh')
  expect(() => sb.end()).toThrow(StopReading)
  const r = out.finish({})
  expect([r.blocks, r.status, r.stats.sheets, r.warnings.map((w) => w.limit)]).toEqual([
    [],
    'partial',
    0,
    ['maxOutputChars'],
  ])
})

it('counts a sheet only when a block stays; nothing is taken once the output has stopped', () => {
  const { out, sb } = setup({ limits: { maxBlocks: 2 } })
  put(sb, 1, 1, 'x')
  sb.end()
  const second = new SheetBuilder(out, { name: 'B', number: 3, hidden: false })
  put(second, 1, 1, 'y')
  expect(() => second.end()).toThrow(StopReading)
  expect(put(new SheetBuilder(out, { name: 'C', number: 4, hidden: false }), 1, 1, 'z')).toBe(false)
  const r = out.finish({})
  expect([r.blocks.length, r.stats.sheets, r.status]).toEqual([2, 1, 'partial'])
})

// Rules the tests above leave open.

it('holds rows while the text held before them is within maxOutputChars; addTable cuts the table', () => {
  // A blank name adds no heading: the table has all 10 characters. Held before rows 2, 3, 4: 4, 8, 12 characters.
  const { out, sb } = setup({ limits: { maxOutputChars: 10 } }, { name: '', number: 1, hidden: false })
  expect([1, 2, 3, 4].map((row) => put(sb, row, 1, 'aaaa'))).toEqual([true, true, true, false])
  expect(() => sb.end()).toThrow(StopReading)
  const r = out.finish({})
  expect([tableOf(r)?.rowNumbers, r.text, r.stats.sheets, r.warnings.map((w) => w.limit)]).toEqual([
    [1, 2],
    'aaaa\naaaa',
    1,
    ['maxOutputChars'],
  ])
})

it('a first cell that widens the range to the left cuts too, before its row is stored (XLSX-20)', () => {
  const { out, sb } = setup({ limits: { maxCells: 4 } })
  expect([put(sb, 1, 3, 'a'), put(sb, 2, 3, 'b'), put(sb, 3, 1, 'c'), put(sb, 4, 3, 'd')]).toEqual([
    true,
    true,
    false,
    false,
  ])
  expect(() => sb.end()).toThrow(StopReading)
  const r = out.finish({})
  const t = tableOf(r)
  expect([t?.rows, t?.source, r.warnings.map((w) => w.limit)]).toEqual([
    [['a'], ['b']],
    src(SALES, 'table', [1, 2, 3, 3]),
    ['maxCells'],
  ])
})

it('fails with LIMIT_EXCEEDED in error mode when the held rows were cut', () => {
  const { out, sb } = setup({ limits: { maxCells: 100 }, onOutputLimit: 'error' })
  put(sb, 1, 1, 'a')
  put(sb, 2, 1, 'a')
  expect(put(sb, 2, 16384, 'z')).toBe(false)
  let err: unknown
  try {
    sb.end()
  } catch (e) {
    err = e
  }
  expect(err).toBeInstanceOf(DocError)
  expect([(err as DocError).code, (err as DocError).limit, out.stopped]).toEqual(['LIMIT_EXCEEDED', 'maxCells', false])
})

it('drops cells and runs outside the sheet, with no cells or with a fractional row, column or count', () => {
  const { out, sb } = setup()
  expect([
    put(sb, 0, 1, 'r0'),
    put(sb, 1, 0, 'c0'),
    sb.cells(1, 1, 0, 'n0', 'n0'),
    sb.cells(1, Number.NaN, 1, 'x', 'x'),
    sb.cells(1, 1, 1.5, 'f', 'f'),
    put(sb, 1.5, 1, 'f'),
    put(sb, 1, 2.5, 'f'),
  ]).toEqual([true, true, true, true, true, true, true])
  put(sb, 1048576, 2, 'last')
  sb.end()
  const t = tableOf(out.finish({}))
  expect([t?.rows, t?.rowNumbers, t?.columnNumbers]).toEqual([[['last']], [1048576], [2]])
})

it('repeatRow ignores another row and a count below 1 or fractional, and stops at row 1,048,576', () => {
  const { out, sb } = setup()
  put(sb, 1048574, 1, 'a')
  expect([
    sb.repeatRow(1048573, 1),
    sb.repeatRow(1048574, 0),
    sb.repeatRow(1048574, 1.5),
    sb.repeatRow(1048574, 10),
  ]).toEqual([true, true, true, true])
  sb.end()
  expect(tableOf(out.finish({}))?.rowNumbers).toEqual([1048574, 1048575, 1048576])
})

it('a cell added to a repeated row leaves the rows it repeats unchanged', () => {
  const { out, sb } = setup()
  put(sb, 1, 1, 'a')
  sb.repeatRow(1, 2)
  expect(put(sb, 3, 2, 'b')).toBe(true)
  sb.end()
  expect(tableOf(out.finish({}))?.rows).toEqual([
    ['a', null],
    ['a', null],
    ['a', 'b'],
  ])
})

it('repeated rows pass the held-area bound one by one', () => {
  const { out, sb } = setup({ limits: { maxCells: 3 } })
  put(sb, 1, 1, 'a')
  expect([sb.repeatRow(1, 10), sb.repeatRow(4, 1), put(sb, 5, 1, 'b')]).toEqual([false, false, false])
  expect(() => sb.end()).toThrow(StopReading)
  const r = out.finish({})
  expect([tableOf(r)?.rowNumbers, r.warnings.map((w) => w.limit)]).toEqual([[1, 2, 3], ['maxCells']])
})

it('a second end() does nothing; no cell is taken after end()', () => {
  const { out, sb } = setup()
  put(sb, 1, 1, 'x')
  sb.end()
  expect([put(sb, 2, 1, 'y'), sb.repeatRow(1, 1)]).toEqual([false, false])
  sb.end()
  const r = out.finish({})
  expect([r.blocks.map((b) => b.kind), r.stats.sheets]).toEqual([['heading', 'table'], 1])
})

it('each bound on what is held lets its limit itself through', () => {
  // The row-text bound: a row of exactly maxOutputChars characters is held.
  const a = setup({ limits: { maxOutputChars: 20 } })
  expect([put(a.sb, 1, 1, 'a'.repeat(10)), put(a.sb, 1, 2, 'b'.repeat(10))]).toEqual([true, true])
  // The held-text bound: a row is held while the text held before it is at most maxOutputChars (row 3: 8 of 8).
  const b = setup({ limits: { maxOutputChars: 8 } })
  expect([1, 2, 3, 4].map((row) => put(b.sb, row, 1, 'aaaa'))).toEqual([true, true, true, false])
  // The widening bound: 1 row before it × 4 columns = maxCells.
  const c = setup({ limits: { maxCells: 4 } })
  expect([put(c.sb, 1, 1, 'a'), put(c.sb, 2, 1, 'b'), put(c.sb, 2, 4, 'c'), put(c.sb, 3, 1, 'd')]).toEqual([
    true,
    true,
    true,
    false,
  ])
})

it('repeated rows add their text to what is held', () => {
  const { out, sb } = setup({ limits: { maxOutputChars: 10 } }, { name: '', number: 1, hidden: false })
  put(sb, 1, 1, 'aaaa')
  // Held before rows 2, 3, 4: 4, 8, 12 characters.
  expect(sb.repeatRow(1, 5)).toBe(false)
  expect(() => sb.end()).toThrow(StopReading)
  const r = out.finish({})
  expect([tableOf(r)?.rowNumbers, r.warnings.map((w) => w.limit)]).toEqual([[1, 2], ['maxOutputChars']])
})

it('a cell that crosses the widening and the row-text bounds at once cuts at maxCells', () => {
  const { out, sb } = setup({ limits: { maxCells: 2, maxOutputChars: 10 } }, { name: '', number: 1, hidden: false })
  put(sb, 1, 1, 'a')
  put(sb, 2, 1, 'b')
  // 1 row before it × 5 columns > 2, and its row's text 1 + 20 > 10.
  expect(sb.cells(2, 5, 1, 'x'.repeat(20), 'x'.repeat(20))).toBe(false)
  expect(() => sb.end()).toThrow(StopReading)
  const r = out.finish({})
  expect([tableOf(r)?.rowNumbers, r.warnings.map((w) => w.limit)]).toEqual([[1], ['maxCells']])
})

describe('a row held past the cut never widens the rows kept (spec §7.1)', () => {
  it('one sheet: rows 1–5 keep column 1 when row 6, held, reaches column 20', () => {
    const { out, sb } = setup({ limits: { maxCells: 100 } })
    for (let row = 1; row <= 5; row++) put(sb, row, 1, 'a')
    // 5 rows before it × 20 columns = 100 cells: row 6 is held.
    expect(put(sb, 6, 20, 'z')).toBe(true)
    expect(() => sb.end()).toThrow(StopReading)
    const r = out.finish({})
    const t = tableOf(r)
    expect([t?.rows, t?.rowNumbers, t?.columnNumbers, t?.source, r.warnings.map((w) => w.limit)]).toEqual([
      [['a'], ['a'], ['a'], ['a'], ['a']],
      [1, 2, 3, 4, 5],
      [1],
      src(SALES, 'table', [1, 5, 1, 1]),
      ['maxCells'],
    ])
  })

  it('a second sheet with 50 cells left keeps rows 1–10 at column 1', () => {
    const out = new ResultBuilder('xlsx', resolveOptions({ limits: { maxCells: 100 } }))
    const first = new SheetBuilder(out, { name: '', number: 1, hidden: false })
    for (let row = 1; row <= 50; row++) put(first, row, 1, 'p')
    first.end()
    const sheet: SheetInfo = { name: '', number: 2, hidden: false }
    const second = new SheetBuilder(out, sheet)
    for (let row = 1; row <= 10; row++) put(second, row, 1, 'a')
    put(second, 11, 1, 'w')
    put(second, 11, 9, 'w')
    expect(() => second.end()).toThrow(StopReading)
    const r = out.finish({})
    const t = r.blocks.filter((b): b is TableBlock => b.kind === 'table')[1]
    expect([t?.rowNumbers, t?.columnNumbers, t?.source, r.stats.sheets, r.warnings.map((w) => w.limit)]).toEqual([
      [1, 2, 3, 4, 5, 6, 7, 8, 9, 10],
      [1],
      src(sheet, 'table', [1, 10, 1, 1]),
      2,
      ['maxCells'],
    ])
  })

  it('nor does a row held past the character cut', () => {
    // The heading 'S' and its separator leave 7 characters: rows 1 and 2 at column 2 fit ('aaa\naaa'); row 3, held,
    // reaches column 1.
    const sheet: SheetInfo = { name: 'S', number: 1, hidden: false }
    const { out, sb } = setup({ limits: { maxOutputChars: 10 } }, sheet)
    expect([put(sb, 1, 2, 'aaa'), put(sb, 2, 2, 'aaa'), put(sb, 3, 1, 'b')]).toEqual([true, true, true])
    expect(() => sb.end()).toThrow(StopReading)
    const r = out.finish({})
    const t = tableOf(r)
    expect([r.text, t?.rows, t?.columnNumbers, t?.source, r.warnings.map((w) => w.limit)]).toEqual([
      'S\n\naaa\naaa',
      [['aaa'], ['aaa']],
      [2],
      src(sheet, 'table', [1, 2, 2, 2]),
      ['maxOutputChars'],
    ])
  })
})

describe('merge (XLSX-08)', () => {
  const grid = (sb: SheetBuilder, rows: readonly (readonly (string | null)[])[]) => {
    for (const [i, cells] of rows.entries())
      for (const [j, v] of cells.entries()) if (v !== null) put(sb, i + 1, j + 1, v)
  }
  const mergedRows = (
    rows: readonly (readonly (string | null)[])[],
    merges: readonly (readonly [number, number, number, number])[],
    opts: ExtractOptions = {},
  ) => {
    const { out, sb } = setup(opts)
    grid(sb, rows)
    for (const m of merges) sb.merge(...m)
    sb.end()
    const t = tableOf(out.finish({}))
    return [t?.rows, t?.rowNumbers, t?.columnNumbers]
  }

  it('keeps the value top-left; the other filled cells of the range become null', () => {
    expect(
      mergedRows(
        [
          ['x', 'm', 'n'],
          ['y', 'z', 'w'],
        ],
        [[1, 2, 1, 3]],
      ),
    ).toEqual([
      [
        ['x', 'm', null],
        ['y', 'z', 'w'],
      ],
      [1, 2],
      [1, 2, 3],
    ])
  })
  it('corrects a reversed range; a one-cell range does nothing', () => {
    expect(
      mergedRows(
        [['x', 'm', 'n']],
        [
          [1, 3, 1, 2],
          [1, 1, 1, 1],
        ],
      ),
    ).toEqual([[['x', 'm']], [1], [1, 2]])
  })
  it('drops rows and columns left without a filled cell', () => {
    expect(
      mergedRows(
        [
          ['a', 'b'],
          ['c', 'd'],
          [null, 'e'],
        ],
        [[1, 1, 2, 2]],
      ),
    ).toEqual([
      [
        ['a', null],
        [null, 'e'],
      ],
      [1, 3],
      [1, 2],
    ])
  })
  it('a merge of the whole sheet never materializes it', () => {
    const { out, sb } = setup()
    put(sb, 1, 1, 'a')
    put(sb, 1, 16384, 'b')
    put(sb, 1048576, 1, 'c')
    sb.merge(1, 1, 1048576, 16384)
    sb.end()
    const t = tableOf(out.finish({}))
    expect([t?.rows, t?.rowNumbers, t?.columnNumbers, t?.source]).toEqual([
      [['a']],
      [1],
      [1],
      src(SALES, 'table', [1, 1, 1, 1]),
    ])
  })
  it('copies the cells of a repeated row before it changes them', () => {
    const { out, sb } = setup()
    put(sb, 1, 1, 'a')
    put(sb, 1, 2, 'b')
    sb.repeatRow(1, 2)
    sb.merge(2, 1, 2, 2)
    sb.end()
    expect(tableOf(out.finish({}))?.rows).toEqual([
      ['a', 'b'],
      ['a', null],
      ['a', 'b'],
    ])
  })
  it('stops applying merges past maxCells + 16384 visits', () => {
    const many = (n: number) => [...Array.from({ length: n }, () => [1, 1, 1, 2] as const), [2, 1, 2, 2] as const]
    expect(
      mergedRows(
        [
          ['a', 'b'],
          ['c', 'd'],
        ],
        many(20_000),
        { limits: { maxCells: 4 } },
      )[0],
    ).toEqual([
      ['a', null],
      ['c', 'd'],
    ])
    expect(
      mergedRows(
        [
          ['a', 'b'],
          ['c', 'd'],
        ],
        many(10),
        { limits: { maxCells: 4 } },
      )[0],
    ).toEqual([['a'], ['c']])
  })
  it('a held sheet that merges make fit still reports the rows it refused (stop)', () => {
    const { out, sb } = setup({ limits: { maxCells: 4 } })
    grid(sb, [
      ['a', 'b'],
      ['c', 'd'],
      ['e', 'f'],
    ])
    expect(put(sb, 4, 1, 'g')).toBe(false)
    sb.merge(2, 1, 3, 2)
    expect(() => sb.end()).toThrow(StopReading)
    const r = out.finish({})
    expect([tableOf(r)?.rows, tableOf(r)?.rowNumbers, r.status, r.warnings.map((w) => [w.code, w.limit])]).toEqual([
      [
        ['a', 'b'],
        ['c', null],
      ],
      [1, 2],
      'partial',
      [['OUTPUT_TRUNCATED', 'maxCells']],
    ])
  })
})

describe('merge: rules the tests above leave open', () => {
  const twoByTwo = (...merges: (readonly [number, number, number, number])[]) => {
    const { out, sb } = setup()
    put(sb, 1, 1, 'a')
    put(sb, 1, 2, 'b')
    put(sb, 2, 1, 'c')
    put(sb, 2, 2, 'd')
    for (const m of merges) sb.merge(...m)
    sb.end()
    return tableOf(out.finish({}))?.rows
  }

  it('swaps reversed corners, clips a range past the last row or column, drops one that starts before the first', () => {
    expect(twoByTwo([2_000_000, 20_000, 1, 1])).toEqual([['a']])
    // Past 2³² a coordinate held without the clip would wrap to 1 in an Int32Array.
    expect(twoByTwo([1, 1, 2 ** 32 + 1, 2 ** 32 + 1])).toEqual([['a']])
    // Starting (after the swap) before row 1 or column 1, or wholly past the sheet: dropped.
    expect(
      twoByTwo(
        [2, 2, 0, 1],
        [2, 2, 1, -3],
        [0, 1, 2, 2],
        [1, 0, 2, 2],
        [1_048_577, 1, 1_048_578, 2],
        [1, 16_385, 2, 16_390],
      ),
    ).toEqual([
      ['a', 'b'],
      ['c', 'd'],
    ])
  })

  it('drops a merge with a coordinate that is not an integer', () => {
    expect(twoByTwo([1, 1, 2, 2.5], [1, 1, Number.NaN, 2], [1, 1, 2, Number.POSITIVE_INFINITY])).toEqual([
      ['a', 'b'],
      ['c', 'd'],
    ])
  })

  it('splits a run of repeated cells; a merge whose top-left cell is already empty empties its whole range', () => {
    const { out, sb } = setup()
    sb.cells(1, 1, 5, 'x', 'x')
    sb.cells(2, 1, 5, 'y', 'y')
    sb.merge(1, 3, 2, 4)
    sb.merge(2, 4, 2, 5)
    sb.end()
    const t = tableOf(out.finish({}))
    expect([t?.rows, t?.text]).toEqual([
      [
        ['x', 'x', 'x', null, 'x'],
        ['y', 'y', null, null, null],
      ],
      'x | x | x |  | x\ny | y',
    ])
  })

  it('the result does not depend on the order of overlapping merges', () => {
    expect(twoByTwo([1, 1, 1, 2], [1, 2, 2, 2])).toEqual([['a'], ['c']])
    expect(twoByTwo([1, 2, 2, 2], [1, 1, 1, 2])).toEqual([['a'], ['c']])
  })

  it('keeps the hidden flag and the shared runs of the rows it does not change', () => {
    const { out, sb } = setup()
    sb.cells(1, 1, 3, 'r', 'r')
    sb.repeatRow(1, 3)
    sb.merge(2, 2, 3, 3)
    sb.end()
    expect(tableOf(out.finish({}))?.rows).toEqual([
      ['r', 'r', 'r'],
      ['r', 'r', null],
      ['r', null, null],
      ['r', 'r', 'r'],
    ])
  })

  it.each([
    [100, 100 + 16384],
    [Number.POSITIVE_INFINITY, 1 + 3 + 16384],
  ])(
    'counts a visit per held row and per run, or part of one, that a merge changes (maxCells %s: %i visits)',
    (maxCells, bound) => {
      // Row 1: 'x' in columns 1–10, 'y' in 11, 'z' in 12: 1 held row, 3 runs. The bound is maxCells + 16384, or with
      // maxCells Infinity the held rows and runs + 16384. Each merge of row 5 (not held) is 1 visit; (1,3,1,4) is 2 (row 1
      // and the run it splits); (1,1,1,11) is 4 (row 1, the two parts of that run and the run 'y' right after the second
      // part); a range of one cell is not recorded and is none. The last merge empties 'z' only while the visits before
      // it are fewer than the bound.
      const lastRow = (merges: number) => {
        const { out, sb } = setup({ limits: { maxCells } })
        sb.cells(1, 1, 10, 'x', 'x')
        put(sb, 1, 11, 'y')
        put(sb, 1, 12, 'z')
        for (let k = 0; k < merges; k++) sb.merge(5, 1, 5, 2)
        sb.merge(1, 3, 1, 4)
        sb.merge(1, 1, 1, 11)
        for (let k = 0; k < 10; k++) sb.merge(1, 12, 1, 12)
        sb.merge(1, 11, 1, 12)
        sb.end()
        return tableOf(out.finish({}))?.rows[0]
      }
      expect(lastRow(bound - 7)).toEqual(['x'])
      expect(lastRow(bound - 6)).toEqual(['x', ...Array<null>(10).fill(null), 'z'])
    },
  )

  it('with maxCells Infinity a sheet within the bound gives the same output as with the default limits', () => {
    const result = (opts: ExtractOptions) => {
      const { out, sb } = setup(opts)
      for (let row = 1; row <= 20; row++)
        for (let column = 1; column <= 8; column++) put(sb, row, column, `${row}.${column}`)
      sb.cells(21, 1, 8, 'r', 'r')
      sb.repeatRow(21, 4)
      for (let row = 1; row <= 25; row += 3) sb.merge(row, 2, row + 1, 4)
      sb.merge(10, 8, 1, 6)
      sb.merge(23, 1, 30, 8)
      sb.end()
      return out.finish({})
    }
    const r = result({ limits: { maxCells: Number.POSITIVE_INFINITY } })
    expect(r).toEqual(result({}))
    expect([r.status, tableOf(r)?.rows[0], tableOf(r)?.rowNumbers?.at(-1)]).toEqual([
      'ok',
      ['1.1', '1.2', null, null, '1.5', '1.6', null, null],
      23,
    ])
  })

  it('drops the half row of the cut before it applies the merges', () => {
    // Row 3 widens the range past maxCells: it is cut within, and dropped. The merge would empty it.
    const { out, sb } = setup({ limits: { maxCells: 4 } })
    put(sb, 1, 1, 'a')
    put(sb, 1, 2, 'b')
    put(sb, 2, 1, 'c')
    put(sb, 2, 2, 'd')
    put(sb, 3, 1, 'e')
    expect(put(sb, 3, 5, 'f')).toBe(false)
    sb.merge(2, 1, 3, 1)
    expect(() => sb.end()).toThrow(StopReading)
    const r = out.finish({})
    expect([tableOf(r)?.rows, r.warnings.map((w) => w.limit)]).toEqual([
      [
        ['a', 'b'],
        ['c', 'd'],
      ],
      ['maxCells'],
    ])
  })

  it('100,000 overlapping merges of the whole sheet leave the top-left cell', () => {
    const { out, sb } = setup()
    put(sb, 1, 1, 'a')
    put(sb, 1, 2, 'b')
    put(sb, 2, 1, 'c')
    for (let k = 0; k < 100_000; k++) sb.merge(1, 1, 1048576, 16384)
    sb.end()
    expect(tableOf(out.finish({}))?.rows).toEqual([['a']])
  })

  it('merges take time in proportion to the cells held, not to the runs on either side of the cells they empty', () => {
    // Rows 1, 3, 5…: 'a' in column A. Rows 2, 4, 6…: 16,384 cells, each its own run. Each merge (r − 1, c, r, c)
    // empties cell c of row r, taken from the middle of the row outwards: changing a row's runs in place would move
    // half of them each time, some 15 times the baseline. The baseline: the same merges without the full rows.
    const middleOut = Array.from({ length: 16384 }, (_, k) => 8193 + (k % 2 === 0 ? k / 2 : -(k + 1) / 2))
    const timed = (full: boolean, rows: number) => {
      const { out, sb } = setup()
      for (let row = 1; row <= rows; row++) {
        if (row % 2 === 1) put(sb, row, 1, 'a')
        else if (full) for (let column = 1; column <= 16384; column++) put(sb, row, column, 'v')
      }
      const started = performance.now()
      for (let row = 2; row <= rows; row += 2) for (const column of middleOut) sb.merge(row - 1, column, row, column)
      sb.end()
      const ms = performance.now() - started
      expect(tableOf(out.finish({}))?.rows).toEqual(Array.from({ length: rows / 2 }, () => ['a']))
      return ms
    }
    // Compiles both paths first.
    timed(false, 4)
    timed(true, 4)
    const baseline = timed(false, 120)
    expect(timed(true, 120)).toBeLessThan(5 * baseline + 50)
  })

  it('a merge after end() does nothing', () => {
    const { out, sb } = setup()
    put(sb, 1, 1, 'a')
    put(sb, 1, 2, 'b')
    sb.end()
    sb.merge(1, 1, 1, 2)
    sb.end()
    expect(tableOf(out.finish({}))?.rows).toEqual([['a', 'b']])
  })
})
