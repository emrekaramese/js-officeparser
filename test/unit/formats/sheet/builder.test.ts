import fc from 'fast-check'
import { DocError } from '../../../../src/api/errors.ts'
import { resolveOptions } from '../../../../src/api/options.ts'
import type { Block, Cell, ExtractOptions, ExtractSuccess, TableBlock } from '../../../../src/api/types.ts'
import { ResultBuilder, StopReading } from '../../../../src/core/result.ts'
import { PREPARE_SLICE, SheetBuilder, type SheetInfo } from '../../../../src/formats/sheet/builder.ts'
import { tt } from '../../../helpers/common.ts'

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
      text: tt('Ürün |  | Fiyat\n | 42 | 19%'),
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
  expect([r.status, r.stats.sheets, r.text]).toEqual(['ok', 1, tt('Satış\n\nÜrün |  | Fiyat\n | 42 | 19%')])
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
  expect([t?.rows, t?.text]).toEqual([[['  a  b ', 'x\ny', true]], tt('a b | x y | TRUE')])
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
  const r = out.finish({})
  const t = tableOf(r)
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
  // b (row 2), c (A3 again), e (B3 after D3) and late (row 5 after the repeats to row 6).
  expect([r.status, r.warnings]).toEqual([
    'partial',
    [
      {
        code: 'CONTENT_SKIPPED',
        message: 'Cells that are out of row or column order are left out',
        kind: 'cell-order',
        count: 4,
      },
    ],
  ])
})

it('counts the filled cells it drops for their order on the sheet part; empty cells and a dropped run by its cells', () => {
  const { out, sb } = setup({}, { ...SALES, part: 'xl/worksheets/sheet2.xml' })
  put(sb, 3, 5, 'üçüncü')
  put(sb, 1, 1, 'birinci')
  put(sb, 2, 1, null)
  put(sb, 1, 9, '  ')
  sb.cells(3, 2, 3, 'x', 'x')
  sb.end()
  const r = out.finish({})
  expect([tableOf(r)?.rows, r.warnings]).toEqual([
    [['üçüncü']],
    [
      {
        code: 'CONTENT_SKIPPED',
        message: 'Cells that are out of row or column order are left out',
        part: 'xl/worksheets/sheet2.xml',
        kind: 'cell-order',
        count: 4,
      },
    ],
  ])
})
it('every filled cell is either in the table or counted as dropped', () => {
  fc.assert(
    fc.property(
      fc.array(fc.tuple(fc.integer({ min: 1, max: 6 }), fc.integer({ min: 1, max: 6 })), { maxLength: 40 }),
      (cells) => {
        const { out, sb } = setup({}, { ...SALES, part: 'p' })
        for (const [row, column] of cells) put(sb, row, column, 'x')
        sb.end()
        const r = out.finish({})
        const kept = (tableOf(r)?.rows ?? []).flat().filter((c) => c !== null).length
        const dropped = r.warnings.find((w) => w.kind === 'cell-order')?.count ?? 0
        expect(kept + dropped).toBe(cells.length)
      },
    ),
  )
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

it('keeps only the columns that hold a filled cell: empty columns between them are left out (XP-1)', () => {
  const { out, sb } = setup()
  put(sb, 1, 1, 'a')
  put(sb, 1, 5, 'b')
  put(sb, 3, 5, 'c')
  put(sb, 3, 9, 'd')
  sb.end()
  const t = tableOf(out.finish({}))
  expect([t?.rows, t?.rowNumbers, t?.columnNumbers, t?.source, t?.text]).toEqual([
    [
      ['a', 'b', null],
      [null, 'c', 'd'],
    ],
    [1, 3],
    [1, 5, 9],
    src(SALES, 'table', [1, 3, 1, 9]),
    tt('a | b\n | c | d'),
  ])
})
it('a far cell costs one column, not the columns before it: no row is lost (CEK-5, XP-2)', () => {
  const { out, sb } = setup()
  for (let row = 1; row <= 1000; row++) {
    put(sb, row, 1, `m${row}`)
    put(sb, row, 2, 'x')
    put(sb, row, 3, row)
    if (row === 1) expect(put(sb, 1, 16384, 'far')).toBe(true)
  }
  sb.end()
  const r = out.finish({})
  const t = tableOf(r)
  expect([r.status, r.warnings, t?.rows.length, t?.columnNumbers, t?.rows[0], t?.rows[1]]).toEqual([
    'ok',
    [],
    1000,
    [1, 2, 3, 16384],
    ['m1', 'x', 1, 'far'],
    ['m2', 'x', 2, null],
  ])
})
it('60,000 rows of three columns and one cell in column 100 lose no row', () => {
  const { out, sb } = setup()
  for (let row = 1; row <= 60_000; row++) {
    for (let column = 1; column <= 3; column++) put(sb, row, column, row)
    if (row === 1) put(sb, 1, 100, 'note')
  }
  sb.end()
  const r = out.finish({})
  expect([r.status, tableOf(r)?.rows.length, tableOf(r)?.columnNumbers]).toEqual(['ok', 60_000, [1, 2, 3, 100]])
})
it('maxCells counts rows × kept columns: the rows it lets out plus one are held, and the table is cut at a row', () => {
  const { out, sb } = setup({ limits: { maxCells: 6 } })
  const accepted: boolean[] = []
  for (let row = 1; row <= 6; row++) accepted.push(put(sb, row, 1, 'a'), put(sb, row, 16384, 'b'))
  expect(() => sb.end()).toThrow(StopReading)
  const r = out.finish({})
  const t = tableOf(r)
  expect(accepted).toEqual([true, true, true, true, true, true, true, true, false, false, false, false])
  expect([t?.rows, t?.rowNumbers, t?.columnNumbers, t?.source]).toEqual([
    [
      ['a', 'b'],
      ['a', 'b'],
      ['a', 'b'],
    ],
    [1, 2, 3],
    [1, 16384],
    src(SALES, 'table', [1, 3, 1, 16384]),
  ])
  expect([r.status, r.stats.sheets, r.warnings.map((w) => [w.code, w.limit])]).toEqual([
    'partial',
    1,
    [['OUTPUT_TRUNCATED', 'maxCells']],
  ])
})
it('a cell that uses a new column cuts at its row when the rows held before it no longer fit (XLSX-20)', () => {
  const { out, sb } = setup({ limits: { maxCells: 100 } })
  for (let row = 1; row <= 60; row++) expect(put(sb, row, 1, 'a')).toBe(true)
  // 59 rows before it × 2 columns = 118 cells.
  expect([put(sb, 60, 9, 'z'), put(sb, 61, 1, 'a')]).toEqual([false, false])
  expect(() => sb.end()).toThrow(StopReading)
  const r = out.finish({})
  const t = tableOf(r)
  expect([t?.rows.length, t?.rowNumbers?.at(-1), t?.columnNumbers, r.warnings.map((w) => [w.code, w.limit])]).toEqual([
    59,
    59,
    [1],
    [['OUTPUT_TRUNCATED', 'maxCells']],
  ])
})
// Review Focus 2
it('hidden columns between used columns are left out or listed, never kept as empty ones', () => {
  const table = (hidden: boolean) => {
    const { out, sb } = setup({ include: { hidden } })
    sb.hideColumns(3, 4)
    put(sb, 1, 1, 'a')
    put(sb, 1, 3, 'h')
    put(sb, 1, 6, 'f')
    put(sb, 2, 1, 'b')
    sb.end()
    const r = out.finish({})
    const t = tableOf(r)
    return [t?.rows, t?.columnNumbers, t?.hiddenColumns, r.hidden.columns]
  }
  expect(table(false)).toEqual([
    [
      ['a', 'f'],
      ['b', null],
    ],
    [1, 6],
    undefined,
    1,
  ])
  expect(table(true)).toEqual([
    [
      ['a', 'h', 'f'],
      ['b', null, null],
    ],
    [1, 3, 6],
    [3],
    1,
  ])
})
// Review Focus 3
it('a merge that empties the only filled cell of a column drops the column', () => {
  const { out, sb } = setup()
  put(sb, 1, 1, 'a')
  put(sb, 1, 2, 'b')
  put(sb, 2, 1, 'c')
  put(sb, 2, 4, 'd')
  sb.merge(1, 1, 1, 2)
  sb.end()
  const t = tableOf(out.finish({}))
  expect([t?.rows, t?.columnNumbers, t?.source]).toEqual([
    [
      ['a', null],
      ['c', 'd'],
    ],
    [1, 4],
    src(SALES, 'table', [1, 2, 1, 4]),
  ])
})
it('a row a merge empties does not hide the columns of the row a merge changes after it', () => {
  // The merges leave row 2 without a run and give row 3 new runs: both ranges start where the store ends.
  const { out, sb } = setup()
  put(sb, 1, 1, 'a')
  put(sb, 2, 1, 'b')
  put(sb, 3, 1, 'c')
  put(sb, 3, 2, 'y')
  put(sb, 3, 4, 'z')
  sb.merge(1, 1, 2, 1)
  sb.merge(3, 1, 3, 2)
  sb.end()
  const t = tableOf(out.finish({}))
  expect([t?.rows, t?.rowNumbers, t?.columnNumbers]).toEqual([
    [
      ['a', null],
      ['c', 'z'],
    ],
    [1, 3],
    [1, 4],
  ])
})
it('merges in rows of a near and a far column cost about the cells held, not the columns between them', () => {
  // Every second row has its column A merged into the row above. A pointer per column of each changed row would be
  // 10,000 arrays of 16,385 entries (640 MiB, outside the heap) and as many passes over them.
  const end = (merged: boolean) => {
    const { out, sb } = setup()
    for (let row = 1; row <= 20_000; row++) {
      put(sb, row, 1, 'a')
      put(sb, row, 16384, 'b')
      if (merged && row % 2 === 0) sb.merge(row - 1, 1, row, 1)
    }
    const started = performance.now()
    sb.end()
    const ms = performance.now() - started
    const t = tableOf(out.finish({}))
    return { ms, rows: t?.rows.slice(0, 2), columns: t?.columnNumbers, length: t?.rows.length }
  }
  const plain = end(false)
  const merged = end(true)
  expect([merged.rows, merged.columns, merged.length]).toEqual([
    [
      ['a', 'b'],
      [null, 'b'],
    ],
    [1, 16384],
    20_000,
  ])
  expect(merged.ms).toBeLessThan(5 * plain.ms + 100)
})
it('merges, runs and repeated rows give the cells a plain grid gives, at the rows and columns that hold one', () => {
  // Runs (first column, count) that never overlap, near and far; merges over rows 1–15 and columns among them.
  const RUNS = [
    [1, 1],
    [2, 2],
    [4, 1],
    [6, 3],
    [20, 1],
    [100, 2],
    [16000, 5],
    [16384, 1],
  ] as const
  const COLUMNS = [1, 2, 3, 4, 5, 6, 7, 8, 20, 100, 101, 16000, 16002, 16004, 16384]
  const row = fc.record({
    gap: fc.integer({ min: 1, max: 2 }),
    runs: fc.subarray([...RUNS], { minLength: 1 }),
    repeat: fc.integer({ min: 0, max: 2 }),
  })
  const merge = fc.tuple(
    fc.integer({ min: 1, max: 15 }),
    fc.constantFrom(...COLUMNS),
    fc.integer({ min: 1, max: 15 }),
    fc.constantFrom(...COLUMNS),
  )
  fc.assert(
    fc.property(fc.array(row, { maxLength: 6 }), fc.array(merge, { maxLength: 5 }), (rows, merges) => {
      const { out, sb } = setup()
      const grid = new Map<number, Map<number, string>>()
      let at = 0
      for (const { gap, runs, repeat } of rows) {
        at += gap
        const cells = new Map<number, string>()
        for (const [column, count] of runs) {
          sb.cells(at, column, count, `${at}-${column}`, `${at}-${column}`)
          for (let c = column; c < column + count; c++) cells.set(c, `${at}-${column}`)
        }
        grid.set(at, cells)
        sb.repeatRow(at, repeat)
        for (let k = 1; k <= repeat; k++) grid.set(at + k, cells)
        at += repeat
      }
      // A merge empties the filled cells of its range but its top-left one, whatever the order of the merges.
      const emptied = new Set<string>()
      for (const [r1, c1, r2, c2] of merges) {
        sb.merge(r1, c1, r2, c2)
        const [top, bottom, left, right] = [Math.min(r1, r2), Math.max(r1, r2), Math.min(c1, c2), Math.max(c1, c2)]
        for (let r = top; r <= bottom; r++)
          for (let c = left; c <= right; c++) if (r !== top || c !== left) emptied.add(`${r},${c}`)
      }
      sb.end()
      const left = [...grid].flatMap(([r, cells]) =>
        [...cells].filter(([c]) => !emptied.has(`${r},${c}`)).map(([c, v]) => [r, c, v] as const),
      )
      const rowNumbers = [...new Set(left.map(([r]) => r))].sort((a, b) => a - b)
      const columnNumbers = [...new Set(left.map(([, c]) => c))].sort((a, b) => a - b)
      const expected = rowNumbers.map((r) =>
        columnNumbers.map((c) => left.find(([lr, lc]) => lr === r && lc === c)?.[2] ?? null),
      )
      const t = tableOf(out.finish({}))
      expect(t === undefined ? [[], [], []] : [t.rows, t.rowNumbers, t.columnNumbers]).toEqual([
        expected,
        rowNumbers,
        columnNumbers,
      ])
    }),
    { numRuns: 500 },
  )
}, 60_000) // 500 runs: about 7 s on a fast machine, three times that on a CI runner
it('a run marks each column it covers, and repeated rows share them', () => {
  const run = setup()
  run.sb.cells(1, 2, 3, 'r', 'r')
  put(run.sb, 2, 7, 'q')
  run.sb.end()
  expect(tableOf(run.out.finish({}))?.columnNumbers).toEqual([2, 3, 4, 7])
  const repeated = setup()
  put(repeated.sb, 1, 2, 'a')
  put(repeated.sb, 1, 5, 'b')
  repeated.sb.repeatRow(1, 2)
  put(repeated.sb, 9, 3, 'z')
  repeated.sb.end()
  const t = tableOf(repeated.out.finish({}))
  expect([t?.rowNumbers, t?.columnNumbers, t?.rows.at(-1)]).toEqual([
    [1, 2, 3, 9],
    [2, 3, 5],
    [null, 'z', null],
  ])
})
it('in a table cut by a limit, a column filled only in the rows cut off can stay, empty', () => {
  const { out, sb } = setup({ limits: { maxCells: 6 } })
  const accepted = [
    put(sb, 1, 1, 'a'),
    put(sb, 1, 3, 'c'),
    put(sb, 2, 1, 'd'),
    put(sb, 2, 3, 'f'),
    put(sb, 3, 2, 'x'),
    put(sb, 3, 3, 'y'),
    put(sb, 4, 1, 'z'),
  ]
  expect(accepted).toEqual([true, true, true, true, true, true, false])
  expect(() => sb.end()).toThrow(StopReading)
  const t = tableOf(out.finish({}))
  expect([t?.rows, t?.columnNumbers]).toEqual([
    [
      ['a', null, 'c'],
      ['d', null, 'f'],
    ],
    [1, 2, 3],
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

it('tooLong cuts the sheet at maxOutputChars where cells would hold the cell; nothing of it is held (decision 19)', () => {
  const { out, sb } = setup({ limits: { maxOutputChars: 100 } })
  expect([put(sb, 1, 1, 'a'), put(sb, 2, 1, 'b'), sb.tooLong(2, 2, 'x y'), put(sb, 3, 1, 'c')]).toEqual([
    true,
    true,
    false,
    false,
  ])
  expect(() => sb.end()).toThrow(StopReading)
  const r = out.finish({})
  expect([tableOf(r)?.rows, r.status, r.warnings.map((w) => [w.code, w.limit])]).toEqual([
    [['a']],
    'partial',
    [['OUTPUT_TRUNCATED', 'maxOutputChars']],
  ])
  // The first cell of its row, and the first of the sheet: no row is held, so the heading goes too.
  const first = setup({ limits: { maxOutputChars: 100 } })
  expect([first.sb.tooLong(1, 1, 'x'), put(first.sb, 2, 1, 'b')]).toEqual([false, false])
  expect(() => first.sb.end()).toThrow(StopReading)
  expect([first.out.finish({}).blocks, first.out.stopped]).toEqual([[], true])
})

it('tooLong takes a cell as cells does: a blank one, one left out as hidden, out of order or in an excluded hidden sheet', () => {
  const { out, sb } = setup({ limits: { maxOutputChars: 100 } })
  sb.hideColumns(3, 3)
  expect([put(sb, 1, 1, 'a'), sb.tooLong(1, 2, ' \n\u200b '), sb.tooLong(1, 3, 'x'), put(sb, 2, 1, 'b')]).toEqual([
    true,
    true,
    true,
    true,
  ])
  expect(sb.tooLong(1, 5, 'x')).toBe(true)
  sb.end()
  const r = out.finish({})
  expect([tableOf(r)?.rows, r.hidden.columns, r.warnings.map((w) => [w.code, w.kind, w.count])]).toEqual([
    [['a'], ['b']],
    1,
    [['CONTENT_SKIPPED', 'cell-order', 1]],
  ])
  const hidden = setup({}, { name: 'H', number: 1, hidden: true })
  expect(hidden.sb.tooLong(1, 1, 'x')).toBe(false)
  hidden.sb.end()
  expect([hidden.out.finish({}).hidden.sheets, hidden.out.stopped]).toEqual([1, false])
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

it('a cell in a new column to the left is held when the rows fit; the table is cut at maxCells (XLSX-20)', () => {
  const { out, sb } = setup({ limits: { maxCells: 4 } })
  expect([put(sb, 1, 3, 'a'), put(sb, 2, 3, 'b'), put(sb, 3, 1, 'c'), put(sb, 4, 3, 'd')]).toEqual([
    true,
    true,
    true,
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
  const { out, sb } = setup({ limits: { maxCells: 2 }, onOutputLimit: 'error' })
  expect([put(sb, 1, 1, 'a'), put(sb, 2, 1, 'a'), put(sb, 3, 1, 'a'), put(sb, 3, 2, 'z')]).toEqual([
    true,
    true,
    true,
    false,
  ])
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
  // The new-column bound: 1 row before it × 2 columns = maxCells.
  const c = setup({ limits: { maxCells: 2 } })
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
  const { out, sb } = setup({ limits: { maxCells: 1, maxOutputChars: 10 } }, { name: '', number: 1, hidden: false })
  put(sb, 1, 1, 'a')
  put(sb, 2, 1, 'b')
  // 1 row before it × 2 columns > 1, and its row's text 1 + 20 > 10.
  expect(sb.cells(2, 5, 1, 'x'.repeat(20), 'x'.repeat(20))).toBe(false)
  expect(() => sb.end()).toThrow(StopReading)
  const r = out.finish({})
  expect([tableOf(r)?.rowNumbers, r.warnings.map((w) => w.limit)]).toEqual([[1], ['maxCells']])
})

it('holds no more rows than maxRows and reports the cut', () => {
  const { out, sb } = setup({ limits: { maxRows: 3 } })
  expect([1, 2, 3, 4, 5].map((r) => put(sb, r, 1, r))).toEqual([true, true, true, false, false])
  expect(() => sb.end()).toThrow(StopReading)
  const r = out.finish({})
  expect([tableOf(r)?.rows, r.status, r.warnings.map((x) => x.limit)]).toEqual([
    [[1], [2], [3]],
    'partial',
    ['maxRows'],
  ])
})
describe('a row held past the cut never widens the rows kept (spec §7.1)', () => {
  it('one sheet: rows 1–50 keep column 1 when row 51, held, reaches column 20', () => {
    const { out, sb } = setup({ limits: { maxCells: 100 } })
    for (let row = 1; row <= 50; row++) put(sb, row, 1, 'a')
    // 50 rows before it × 2 columns = 100 cells: row 51 is held, and no row after it.
    expect([put(sb, 51, 1, 'a'), put(sb, 51, 20, 'z'), put(sb, 52, 1, 'a')]).toEqual([true, true, false])
    expect(() => sb.end()).toThrow(StopReading)
    const r = out.finish({})
    const t = tableOf(r)
    expect([t?.rows, t?.rowNumbers, t?.columnNumbers, t?.source, r.warnings.map((w) => w.limit)]).toEqual([
      Array.from({ length: 50 }, () => ['a']),
      Array.from({ length: 50 }, (_, i) => i + 1),
      [1],
      src(SALES, 'table', [1, 50, 1, 1]),
      ['maxCells'],
    ])
  })

  it('a second sheet with 20 cells left keeps rows 1–10 at column 1', () => {
    const out = new ResultBuilder('xlsx', resolveOptions({ limits: { maxCells: 100 } }))
    const first = new SheetBuilder(out, { name: '', number: 1, hidden: false })
    for (let row = 1; row <= 80; row++) put(first, row, 1, 'p')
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
    // Column 4 has no filled cell left: it is left out.
    expect([t?.rows, t?.columnNumbers, t?.text]).toEqual([
      [
        ['x', 'x', 'x', 'x'],
        ['y', 'y', null, null],
      ],
      [1, 2, 3, 5],
      tt('x | x | x | x\ny | y'),
    ])
  })

  it('the result does not depend on the order of overlapping merges', () => {
    expect(twoByTwo([1, 1, 1, 2], [1, 2, 2, 2])).toEqual([['a'], ['c']])
    expect(twoByTwo([1, 2, 2, 2], [1, 1, 1, 2])).toEqual([['a'], ['c']])
  })

  it('keeps the hidden flag of the rows it changes, and the shared runs of the rows it does not', () => {
    // Row 1 is not hidden; row 2 is, and so are rows 3–5 that repeat it. The merges change rows 1, 3 and 4.
    const { out, sb } = setup({ include: { hidden: true } })
    sb.cells(1, 1, 3, 'v', 'v')
    sb.hideRow(2)
    sb.cells(2, 1, 3, 'r', 'r')
    sb.repeatRow(2, 3)
    sb.merge(1, 2, 1, 3)
    sb.merge(3, 2, 4, 3)
    sb.end()
    const t = tableOf(out.finish({}))
    expect([t?.rows, t?.rowNumbers, t?.hiddenRows]).toEqual([
      [
        ['v', 'v', null],
        ['r', 'r', 'r'],
        ['r', 'r', null],
        ['r', null, null],
        ['r', 'r', 'r'],
      ],
      [1, 2, 3, 4, 5],
      [2, 3, 4, 5],
    ])
  })

  it.each([
    [100, 100 + 16384],
    [Number.POSITIVE_INFINITY, 1 + 3 + 16384],
    // Past the default limits' bound (5,000,000 + 16,384), at most the held rows and runs + 16,384: here fewer.
    [6_000_000, 5_000_000 + 16384],
    [1e12, 5_000_000 + 16384],
  ])(
    'counts a visit per held row and per run, or part of one, that a merge changes (maxCells %s: %i visits)',
    (maxCells, bound) => {
      // Row 1: 'x' in columns 1–10, 'y' in 11, 'z' in 12: 1 held row, 3 runs. The bound is maxCells + 16384, but past
      // 5,016,384 no more than the held rows and runs + 16384, and that alone with maxCells Infinity. Each merge of row 5
      // (not held) is 1 visit, and is recorded only within the bound; (1,3,1,4) is 2 (row 1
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
      // Columns 2–11 have no filled cell left, and column 12 none once 'z' is emptied: they are left out.
      expect(lastRow(bound - 7)).toEqual(['x'])
      expect(lastRow(bound - 6)).toEqual(['x', 'z'])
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

  it('with maxCells 1e12, the merges of a sheet that fits the default limits take the visits they take there', () => {
    // 20,000 rows of 'a' and 'b', and 20,000 merges of column B over all of them: the first empties B in rows 2–20,000,
    // and each later one still visits every row, 400M visits in all. The bound is the default limits' (5,016,384), as
    // the held rows and runs are fewer; with maxCells + 16,384 as the bound, end() would take some 15 times as long.
    const timed = (opts: ExtractOptions) => {
      const { out, sb } = setup(opts)
      for (let row = 1; row <= 20_000; row++) {
        put(sb, row, 1, 'a')
        put(sb, row, 2, 'b')
      }
      const started = performance.now()
      for (let k = 0; k < 20_000; k++) sb.merge(1, 2, 20_000, 2)
      sb.end()
      return { r: out.finish({}), ms: performance.now() - started }
    }
    // Compiles the path first.
    timed({})
    const baseline = timed({})
    const large = timed({ limits: { maxCells: 1e12 } })
    expect(large.r).toEqual(baseline.r)
    expect(tableOf(large.r)?.rows.slice(0, 2)).toEqual([
      ['a', 'b'],
      ['a', null],
    ])
    expect(large.ms).toBeLessThan(5 * baseline.ms + 50)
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

describe('hidden content (XLSX-25, -36)', () => {
  const HIDDEN: SheetInfo = { name: 'Gizli', number: 1, hidden: true }
  const fill = (sb: SheetBuilder) => {
    sb.hideColumns(2, 2)
    put(sb, 1, 1, 'a')
    put(sb, 1, 2, 'x')
    put(sb, 1, 3, 'c')
    put(sb, 2, 2, 'y')
    sb.hideRow(3)
    put(sb, 3, 1, 'gizli')
    put(sb, 3, 3, 'g2')
    sb.hideRow(4)
    put(sb, 5, 1, 'son')
  }
  const counts = (r: { hidden: { sheets: number; rows: number; columns: number } }) => [
    r.hidden.sheets,
    r.hidden.rows,
    r.hidden.columns,
  ]

  it('leaves hidden rows and columns out by default and counts them once each', () => {
    const { out, sb } = setup()
    fill(sb)
    sb.end()
    const r = out.finish({})
    const t = tableOf(r)
    expect([
      t?.rows,
      t?.rowNumbers,
      t?.columnNumbers,
      t?.source,
      'hiddenRows' in (t ?? {}),
      'hiddenColumns' in (t ?? {}),
    ]).toEqual([
      [
        ['a', 'c'],
        ['son', null],
      ],
      [1, 5],
      [1, 3],
      src(SALES, 'table', [1, 5, 1, 3]),
      false,
      false,
    ])
    expect([counts(r), r.hidden.found, r.hidden.included]).toEqual([[0, 1, 1], true, false])
  })
  it('with include.hidden adds them and lists them; the counts are the same', () => {
    const { out, sb } = setup({ include: { hidden: true } })
    fill(sb)
    sb.end()
    const r = out.finish({})
    const t = tableOf(r)
    expect([t?.rows, t?.rowNumbers, t?.columnNumbers, t?.hiddenRows, t?.hiddenColumns]).toEqual([
      [
        ['a', 'x', 'c'],
        [null, 'y', null],
        ['gizli', null, 'g2'],
        ['son', null, null],
      ],
      [1, 2, 3, 5],
      [1, 2, 3],
      [3],
      [2],
    ])
    expect([counts(r), r.hidden.included]).toEqual([[0, 1, 1], true])
  })
  it('with include.hidden a table without hidden rows or columns has empty lists', () => {
    const { out, sb } = setup({ include: { hidden: true } })
    put(sb, 1, 1, 'a')
    sb.end()
    const t = tableOf(out.finish({}))
    expect([t?.hiddenRows, t?.hiddenColumns]).toEqual([[], []])
  })
  it('an excluded hidden sheet stops at its first filled cell, adds nothing and is counted once', () => {
    const { out, sb } = setup({}, HIDDEN)
    sb.hideRow(1)
    expect([put(sb, 1, 1, null), put(sb, 1, 2, 'x'), put(sb, 2, 1, 'y')]).toEqual([true, false, false])
    sb.formulaResultMissing('xl/worksheets/sheet1.xml')
    sb.drawing({ kind: 'paragraph' }, 'not')
    sb.end()
    const r = out.finish({})
    expect([r.blocks, r.status, counts(r), r.hidden.found, r.warnings]).toEqual([[], 'empty', [1, 0, 0], true, []])
  })
  it('an included hidden sheet marks its blocks hidden and counts nothing inside it', () => {
    const { out, sb } = setup({ include: { hidden: true } }, HIDDEN)
    sb.hideRow(2)
    put(sb, 1, 1, 'a')
    put(sb, 2, 1, 'b')
    sb.end()
    const r = out.finish({})
    expect(r.blocks.map((b) => [b.kind, b.source.format === 'xlsx' && b.source.hidden])).toEqual([
      ['heading', true],
      ['table', true],
    ])
    expect([tableOf(r)?.hiddenRows, counts(r)]).toEqual([[2], [1, 0, 0]])
  })
  it('an excluded hidden sheet with only drawing text is counted by it', () => {
    const { out, sb } = setup({}, HIDDEN)
    sb.end()
    sb.drawing({ kind: 'paragraph' }, '  ')
    sb.drawing({ kind: 'paragraph' }, 'metin')
    sb.drawing({ kind: 'paragraph' }, 'daha')
    expect(counts(out.finish({}))).toEqual([1, 0, 0])
  })
  it('excludes() tells the reader which cells are left out', () => {
    const a = setup()
    a.sb.hideColumns(2, 3)
    a.sb.hideRow(5)
    expect([a.sb.excludes(5, 1), a.sb.excludes(6, 1), a.sb.excludes(6, 2), a.sb.excludes(6, 4)]).toEqual([
      true,
      false,
      true,
      false,
    ])
    const b = setup({ include: { hidden: true } })
    b.sb.hideColumns(2, 3)
    b.sb.hideRow(5)
    expect([b.sb.excludes(5, 1), b.sb.excludes(6, 2)]).toEqual([false, false])
    expect([
      setup({}, HIDDEN).sb.excludes(1, 1),
      setup({ include: { hidden: true } }, HIDDEN).sb.excludes(1, 1),
    ]).toEqual([true, false])
  })
  it('hideColumns after the first cell or excludes call is ignored', () => {
    const { sb } = setup()
    sb.hideColumns(2, 2)
    expect(sb.excludes(1, 3)).toBe(false)
    sb.hideColumns(3, 3)
    expect([sb.excludes(1, 2), sb.excludes(1, 3)]).toEqual([true, false])
  })
  it('counts the hidden rows and columns read before the output stopped; hidden.complete is false', () => {
    // 'Satış' (5 characters) fits, the table after it does not: end() rolls the heading back, the counts stay.
    const { out, sb } = setup({ limits: { maxOutputChars: 5 } })
    sb.hideColumns(2, 2)
    put(sb, 1, 1, 'a')
    put(sb, 1, 2, 'x')
    sb.hideRow(2)
    put(sb, 2, 1, 'gizli')
    expect(put(sb, 3, 1, 'b'.repeat(10))).toBe(false)
    expect(() => sb.end()).toThrow(StopReading)
    const r = out.finish({})
    expect([r.blocks, r.status, counts(r), r.hidden.found, r.hidden.complete]).toEqual([
      [],
      'partial',
      [0, 1, 1],
      true,
      false,
    ])
  })
})

describe('formula results and drawing text (XLSX-12, -16)', () => {
  const FORMULA_MESSAGE = 'Formulas without a cached result are left empty; formulas are not evaluated'
  it('gives one FORMULA_RESULT_MISSING warning per sheet with the count, even when the sheet adds nothing', () => {
    const { out, sb } = setup()
    for (let i = 0; i < 3; i++) sb.formulaResultMissing('xl/worksheets/sheet2.xml')
    sb.end()
    const r = out.finish({})
    expect([r.blocks, r.status, r.warnings]).toEqual([
      [],
      'empty',
      [{ code: 'FORMULA_RESULT_MISSING', message: FORMULA_MESSAGE, part: 'xl/worksheets/sheet2.xml', count: 3 }],
    ])
  })
  it('adds drawing text after the table, as paragraphs and list items', () => {
    const { out, sb } = setup()
    put(sb, 1, 1, 'x')
    sb.drawing({ kind: 'paragraph' }, 'önce')
    sb.end()
    sb.drawing({ kind: 'list-item', level: 1, ordered: true }, 'Madde')
    sb.drawing({ kind: 'heading', level: 2 }, 'Başlık gibi')
    const r = out.finish({})
    expect(r.blocks.slice(2)).toEqual([
      { kind: 'paragraph', text: 'önce', path: ['Satış'], source: src(SALES, 'drawing') },
      { kind: 'list-item', level: 1, ordered: true, text: 'Madde', path: ['Satış'], source: src(SALES, 'drawing') },
      { kind: 'paragraph', text: 'Başlık gibi', path: ['Satış'], source: src(SALES, 'drawing') },
    ])
    expect(r.stats.sheets).toBe(1)
  })
  it('drawing text of an empty sheet gets the heading and counts the sheet', () => {
    const { out, sb } = setup()
    sb.end()
    sb.drawing({ kind: 'paragraph' }, '   ')
    sb.drawing({ kind: 'paragraph' }, 'Not')
    const r = out.finish({})
    expect([r.blocks, r.stats.sheets]).toEqual([
      [heading(), { kind: 'paragraph', text: 'Not', path: ['Satış'], source: src(SALES, 'drawing') }],
      1,
    ])
  })
  it('drawing blocks carry the capped source.sheet too', () => {
    const { out, sb } = setup({}, { name: 'n'.repeat(100_000), number: 1, hidden: false })
    sb.end()
    for (let i = 0; i < 3; i++) sb.drawing({ kind: 'paragraph' }, 'p')
    const r = out.finish({})
    expect(r.blocks.map((b) => [b.kind, b.source.format === 'xlsx' && b.source.sheet.length])).toEqual([
      ['heading', 200],
      ['paragraph', 200],
      ['paragraph', 200],
      ['paragraph', 200],
    ])
  })
  it('throws StopReading when drawing text does not fit', () => {
    const { out, sb } = setup({ limits: { maxBlocks: 2 } })
    put(sb, 1, 1, 'x')
    sb.end()
    expect(() => sb.drawing({ kind: 'paragraph' }, 'fazla')).toThrow(StopReading)
    expect(out.finish({}).warnings.map((w) => w.limit)).toEqual(['maxBlocks'])
  })
})

describe('hidden content and drawing text: rules the tests above leave open', () => {
  const HIDDEN: SheetInfo = { name: 'Gizli', number: 1, hidden: true }
  const counts = (r: { hidden: { sheets: number; rows: number; columns: number } }) => [
    r.hidden.sheets,
    r.hidden.rows,
    r.hidden.columns,
  ]
  /** The result of `read` without and with include.hidden. */
  const both = (read: (sb: SheetBuilder) => void) => {
    const result = (opts: ExtractOptions) => {
      const { out, sb } = setup(opts)
      read(sb)
      sb.end()
      return out.finish({})
    }
    return [result({}), result({ include: { hidden: true } })] as const
  }

  it('a filled cell left out still sets where the next cell must come, as with include.hidden', () => {
    const [excluded, included] = both((sb) => {
      sb.hideColumns(3, 3)
      put(sb, 1, 1, 'a')
      put(sb, 1, 3, 'h')
      // Before the hidden cell (1, 3), then a row before the hidden row 2: both dropped.
      put(sb, 1, 2, 'late')
      sb.hideRow(2)
      put(sb, 2, 1, 'g')
      put(sb, 1, 4, 'back')
      put(sb, 3, 2, 'b')
    }).map(tableOf)
    expect([excluded?.rows, excluded?.rowNumbers, excluded?.columnNumbers]).toEqual([
      [
        ['a', null],
        [null, 'b'],
      ],
      [1, 3],
      [1, 2],
    ])
    expect([included?.rows, included?.rowNumbers]).toEqual([
      [
        ['a', null, 'h'],
        ['g', null, null],
        [null, 'b', null],
      ],
      [1, 2, 3],
    ])
  })

  it('a row is hidden as its first filled cell finds it, for all its cells, whatever hideRow says later', () => {
    const read = (sb: SheetBuilder) => {
      sb.hideRow(1)
      put(sb, 1, 1, 'h')
      // Row 2 is hidden from now on, but row 1 is still read: its cell stays hidden.
      sb.hideRow(2)
      put(sb, 1, 3, 'g')
      put(sb, 3, 1, 'v')
      // Too late for row 4, whose first filled cell found it shown.
      put(sb, 4, 1, 'w')
      sb.hideRow(4)
      put(sb, 4, 2, 'x')
    }
    const [excluded, included] = both(read)
    const e = tableOf(excluded)
    const i = tableOf(included)
    expect([e?.rows, e?.rowNumbers]).toEqual([
      [
        ['v', null],
        ['w', 'x'],
      ],
      [3, 4],
    ])
    expect([i?.rows, i?.rowNumbers, i?.hiddenRows]).toEqual([
      [
        ['h', null, 'g'],
        ['v', null, null],
        ['w', 'x', null],
      ],
      [1, 3, 4],
      [1],
    ])
    expect([counts(excluded), counts(included)]).toEqual([
      [0, 1, 0],
      [0, 1, 0],
    ])
    const { sb } = setup()
    sb.hideRow(1)
    put(sb, 1, 1, 'h')
    sb.hideRow(2)
    expect([sb.excludes(1, 5), sb.excludes(2, 1), sb.excludes(3, 1)]).toEqual([true, true, false])
  })

  it('a run across hidden columns keeps only its parts between them by default; each hidden column counts once', () => {
    const [excluded, included] = both((sb) => {
      sb.hideColumns(2, 2)
      sb.hideColumns(4, 5)
      sb.cells(1, 1, 7, 'r', 'r')
      // Columns 2–5: only column 3 is shown. Columns 4–5: none is.
      sb.cells(2, 2, 4, 's', 's')
      sb.cells(3, 4, 2, 'h', 'h')
      sb.hideRow(4)
      sb.cells(4, 1, 7, 'g', 'g')
    })
    const e = tableOf(excluded)
    const i = tableOf(included)
    expect([e?.rows, e?.rowNumbers, e?.columnNumbers, excluded.text]).toEqual([
      [
        ['r', 'r', 'r', 'r'],
        [null, 's', null, null],
      ],
      [1, 2],
      [1, 3, 6, 7],
      tt('Satış\n\nr | r | r | r\n | s'),
    ])
    expect([i?.rowNumbers, i?.columnNumbers, i?.hiddenRows, i?.hiddenColumns, i?.rows[2]]).toEqual([
      [1, 2, 3, 4],
      [1, 2, 3, 4, 5, 6, 7],
      [4],
      [2, 4, 5],
      [null, null, null, 'h', 'h', null, null],
    ])
    expect([counts(excluded), counts(included)]).toEqual([
      [0, 1, 3],
      [0, 1, 3],
    ])
  })

  it('hidden ranges, lookups and runs over hidden columns take the same time however many columns they cover', () => {
    // 300,000 full-width <col hidden="1"> elements must not cost 300,000 × 16,384 (Task 14), nor a lookup or a run per
    // cell as many. The baseline: the same calls over one column.
    const timed = (width: number) => {
      const { out, sb } = setup()
      const started = performance.now()
      for (let k = 0; k < 30_000; k++) sb.hideColumns(1, width)
      for (let row = 1; row <= 30_000; row++) sb.excludes(row, width)
      for (let row = 1; row <= 30_000; row++) sb.cells(row, 1, width, 'x', 'x')
      sb.end()
      const ms = performance.now() - started
      expect(counts(out.finish({}))).toEqual([0, 0, width])
      return ms
    }
    // Compiles both paths first.
    timed(1)
    timed(16384)
    const baseline = timed(1)
    expect(timed(16384)).toBeLessThan(5 * baseline + 50)
  })

  it('rows that repeat a hidden row are hidden: left out by default, listed with include.hidden, each counted', () => {
    const [excluded, included] = both((sb) => {
      put(sb, 1, 1, 'v')
      sb.hideRow(2)
      put(sb, 2, 1, 'h')
      sb.repeatRow(2, 3)
      // Within the repeated rows: dropped. The last repeated row is hidden too, and already counted.
      put(sb, 4, 2, 'back')
      put(sb, 5, 2, 'late')
      put(sb, 6, 1, 'w')
    })
    const i = tableOf(included)
    expect([tableOf(excluded)?.rows, tableOf(excluded)?.rowNumbers]).toEqual([
      [['v'], ['w']],
      [1, 6],
    ])
    expect([i?.rowNumbers, i?.hiddenRows, i?.rows[4]]).toEqual([
      [1, 2, 3, 4, 5, 6],
      [2, 3, 4, 5],
      ['h', 'late'],
    ])
    expect([counts(excluded), counts(included)]).toEqual([
      [0, 4, 0],
      [0, 4, 0],
    ])
  })

  it('hideRow keeps the last row given in ascending order; hideColumns clips and swaps; others are ignored', () => {
    const { sb } = setup()
    sb.hideRow(5)
    sb.hideRow(3)
    sb.hideRow(7.5)
    sb.hideRow(1_048_577)
    sb.hideColumns(5, 3)
    sb.hideColumns(-2, 1)
    sb.hideColumns(16_380, 20_000)
    sb.hideColumns(20_000, 30_000)
    sb.hideColumns(7, 7.5)
    sb.hideColumns(Number.NaN, 8)
    expect([3, 5, 7].map((row) => sb.excludes(row, 6))).toEqual([false, true, false])
    expect([1, 2, 3, 5, 6, 7, 8, 16_379, 16_380, 16_384].map((column) => sb.excludes(1, column))).toEqual([
      true,
      false,
      true,
      true,
      false,
      false,
      false,
      false,
      true,
      true,
    ])
    // Not a row or a column of the sheet: not hidden, row 0 included before any hideRow.
    const none = setup().sb
    put(none, 1, 1, 'a')
    expect([none.excludes(0, 1), sb.excludes(1, 0), sb.excludes(1, 2.5), sb.excludes(1, 16_385)]).toEqual([
      false,
      false,
      false,
      false,
    ])
  })

  it('repeatRow repeats only the last row read with a filled cell, never row 0', () => {
    const { out, sb } = setup()
    sb.hideColumns(1, 1)
    expect([sb.repeatRow(0, 5), put(sb, 2, 1, 'h'), sb.repeatRow(1, 5), put(sb, 3, 2, 'a')]).toEqual([
      true,
      true,
      true,
      true,
    ])
    sb.end()
    expect(tableOf(out.finish({}))?.rowNumbers).toEqual([3])
  })

  it('hidden rows and columns are counted by end(): a sheet whose reading fails before it counts none', () => {
    const { out, sb } = setup()
    sb.hideColumns(2, 2)
    sb.hideRow(1)
    put(sb, 1, 2, 'x')
    expect(counts(out.finish({}))).toEqual([0, 0, 0])
    sb.end()
    // A visible sheet whose only filled cell is hidden adds nothing and is empty.
    const r = out.finish({})
    expect([counts(r), r.status, r.blocks, r.stats.sheets]).toEqual([[0, 1, 1], 'empty', [], 0])
  })

  it('the formula warning names the first part given and counts the formulas end() has seen', () => {
    const { out, sb } = setup()
    sb.formulaResultMissing('xl/worksheets/sheet1.xml')
    sb.formulaResultMissing('xl/worksheets/other.xml')
    sb.end()
    sb.formulaResultMissing('xl/worksheets/sheet1.xml')
    expect(out.finish({}).warnings.map((w) => [w.part, w.count])).toEqual([['xl/worksheets/sheet1.xml', 2]])
  })

  it('drawing text given before end() is held while it fits; end() stops the output where holding stopped', () => {
    const blank: SheetInfo = { name: '', number: 1, hidden: false }
    // 'aaaa' is held (4 of 10 characters); with 'bbbbbbb' the text held would be 11, so holding stops, 'c' included.
    const a = setup({ limits: { maxOutputChars: 10 } }, blank)
    for (const text of ['aaaa', 'bbbbbbb', 'c']) a.sb.drawing({ kind: 'paragraph' }, text)
    expect(() => a.sb.end()).toThrow(StopReading)
    const ra = a.out.finish({})
    expect([ra.text, ra.status, ra.stats.sheets, ra.warnings.map((w) => w.limit)]).toEqual([
      'aaaa',
      'partial',
      1,
      ['maxOutputChars'],
    ])
    // At most maxBlocks texts are held.
    const b = setup({ limits: { maxBlocks: 2 } }, blank)
    for (const text of ['a', 'b', 'c']) b.sb.drawing({ kind: 'paragraph' }, text)
    expect(() => b.sb.end()).toThrow(StopReading)
    const rb = b.out.finish({})
    expect([rb.text, rb.warnings.map((w) => w.limit)]).toEqual(['a\n\nb', ['maxBlocks']])
  })

  it('drawing text does not follow the table of a sheet that was cut', () => {
    // As in 'a held sheet that merges make fit…': the table fits, but rows were lost.
    const { out, sb } = setup({ limits: { maxCells: 4 } })
    sb.drawing({ kind: 'paragraph' }, 'önce')
    put(sb, 1, 1, 'a')
    put(sb, 1, 2, 'b')
    put(sb, 2, 1, 'c')
    put(sb, 2, 2, 'd')
    put(sb, 3, 1, 'e')
    put(sb, 3, 2, 'f')
    expect(put(sb, 4, 1, 'g')).toBe(false)
    sb.drawing({ kind: 'paragraph' }, 'sonra')
    sb.merge(2, 1, 3, 2)
    expect(() => sb.end()).toThrow(StopReading)
    const r = out.finish({})
    expect([r.blocks.map((b) => b.kind), r.warnings.map((w) => w.limit)]).toEqual([['heading', 'table'], ['maxCells']])
  })

  it('an included hidden sheet is counted by its first drawing text; its drawing blocks are hidden', () => {
    const { out, sb } = setup({ include: { hidden: true } }, HIDDEN)
    sb.drawing({ kind: 'paragraph' }, 'önce')
    sb.end()
    sb.drawing({ kind: 'paragraph' }, 'sonra')
    const r = out.finish({})
    expect([
      r.blocks.map((b) => [b.kind, b.text, b.source.format === 'xlsx' && b.source.hidden]),
      counts(r),
      r.stats.sheets,
    ]).toEqual([
      [
        ['heading', 'Gizli', true],
        ['paragraph', 'önce', true],
        ['paragraph', 'sonra', true],
      ],
      [1, 0, 0],
      1,
    ])
  })

  it('a hidden sheet counted by its drawing text stays counted when the text does not fit', () => {
    // 'Gizli' (5 characters) fits maxOutputChars 6, 'metin' after it does not: the heading is rolled back.
    const { out, sb } = setup({ include: { hidden: true }, limits: { maxOutputChars: 6 } }, HIDDEN)
    sb.end()
    expect(() => sb.drawing({ kind: 'paragraph' }, 'metin')).toThrow(StopReading)
    const r = out.finish({})
    expect([r.blocks, r.status, counts(r), r.stats.sheets]).toEqual([[], 'partial', [1, 0, 0], 0])
  })

  it('a hidden sheet counts neither its hidden rows nor its hidden columns, and lists them when included', () => {
    const [excluded, included] = [{}, { include: { hidden: true } }].map((opts) => {
      const { out, sb } = setup(opts, HIDDEN)
      sb.hideColumns(2, 2)
      sb.hideRow(1)
      put(sb, 1, 1, 'a')
      put(sb, 1, 2, 'b')
      sb.end()
      return out.finish({})
    }) as [ExtractSuccess, ExtractSuccess]
    expect([
      counts(excluded),
      counts(included),
      tableOf(included)?.hiddenRows,
      tableOf(included)?.hiddenColumns,
    ]).toEqual([[1, 0, 0], [1, 0, 0], [1], [2]])
  })

  it('an excluded hidden sheet counted by drawing text takes no cell', () => {
    const { out, sb } = setup({}, HIDDEN)
    sb.drawing({ kind: 'paragraph' }, 'metin')
    expect([put(sb, 1, 1, null), sb.excludes(1, 1)]).toEqual([false, true])
    sb.end()
    expect(counts(out.finish({}))).toEqual([1, 0, 0])
  })
})

it('prepare builds the table in slices that give the event loop a turn; end() then adds the same blocks', async () => {
  const fill = (sb: SheetBuilder) => {
    for (let r = 1; r <= 30_000; r++) for (let c = 1; c <= 10; c++) sb.cells(r, c, 1, r, String(r))
  }
  const a = setup()
  fill(a.sb)
  a.sb.end()
  const b = setup()
  fill(b.sb)
  let ticks = 0
  await b.sb.prepare(async () => {
    ticks++
  })
  expect(put(b.sb, 30_001, 1, 'geç')).toBe(false)
  b.sb.end()
  expect(ticks).toBeGreaterThanOrEqual(4)
  expect(b.out.finish({})).toEqual(a.out.finish({}))
})
it('prepare ticks once for every PREPARE_SLICE table cells, about the work of a slice of parsed XML', async () => {
  // With the clock standing still the scheduler yields only every FROZEN_CLOCK_TICKS ticks, so a step of preparing a
  // table is kept to about the work of a step of parsing its sheet (Plan 16 decision 21).
  expect(PREPARE_SLICE).toBeLessThanOrEqual(1024)
  const { sb } = setup()
  for (let r = 1; r <= 30_000; r++) for (let c = 1; c <= 10; c++) sb.cells(r, c, 1, r, String(r))
  let ticks = 0
  await sb.prepare(async () => {
    ticks++
  })
  // A slice ends after the row that reaches PREPARE_SLICE cells: whole rows of 10 cells.
  expect(ticks).toBe(Math.ceil(30_000 / Math.ceil(PREPARE_SLICE / 10)))
})
it('prepare changes nothing for a sheet with merges, hidden rows and a cut', async () => {
  const fill = (sb: SheetBuilder) => {
    sb.hideRow(2)
    for (let r = 1; r <= 6; r++) for (let c = 1; c <= 3; c++) put(sb, r, c, `${r}-${c}`)
    sb.merge(1, 1, 3, 2)
  }
  const a = setup({ limits: { maxCells: 12 } })
  fill(a.sb)
  const b = setup({ limits: { maxCells: 12 } })
  fill(b.sb)
  await b.sb.prepare(async () => {})
  const end = (sb: SheetBuilder) => {
    try {
      sb.end()
    } catch (err) {
      if (!(err instanceof StopReading)) throw err
    }
  }
  end(a.sb)
  end(b.sb)
  expect(b.out.finish({})).toEqual(a.out.finish({}))
})
it('the text of repeated rows stays whole when a merge changes one of them in the middle', async () => {
  // Rows 1–5 share their runs (repeatRow); the merge changes row 3 only, so rows 4 and 5 still read the runs that rows
  // 1 and 2 read before them.
  for (const prepared of [false, true]) {
    const { out, sb } = setup()
    put(sb, 1, 1, 'a')
    put(sb, 1, 2, 'b')
    sb.repeatRow(1, 4)
    sb.merge(3, 1, 3, 2)
    if (prepared) await sb.prepare(async () => {})
    sb.end()
    expect(tableOf(out.finish({}))?.text).toBe(tt('a | b\na | b\na\na | b\na | b'))
  }
})

it('sharedStringMissing gives one CONTENT_SKIPPED per sheet on the first part given; none in an excluded hidden sheet', () => {
  const { out, sb } = setup()
  put(sb, 1, 1, 'a')
  sb.sharedStringMissing('xl/worksheets/sheet2.xml')
  sb.sharedStringMissing('xl/worksheets/other.xml')
  sb.end()
  const r = out.finish({})
  expect([r.status, r.warnings]).toEqual([
    'partial',
    [
      {
        code: 'CONTENT_SKIPPED',
        message: 'Cells that name a shared string the workbook does not have are left empty',
        part: 'xl/worksheets/sheet2.xml',
        kind: 'shared-string',
        count: 2,
      },
    ],
  ])
  const hidden = setup({}, { name: 'Gizli', number: 1, hidden: true })
  hidden.sb.sharedStringMissing('p')
  hidden.sb.end()
  expect(hidden.out.finish({}).warnings).toEqual([])
})
