import { DEFAULT_LIMITS } from '../../../src/api/limits.ts'
import { resolveOptions } from '../../../src/api/options.ts'
import type { ExtractOptions, Source, TableBlock } from '../../../src/api/types.ts'
import { ResultBuilder } from '../../../src/core/result.ts'
import { tt } from '../../helpers/common.ts'

type XlsxSource = Extract<Source, { format: 'xlsx' }>
const builder = (opts: ExtractOptions = {}) => new ResultBuilder('xlsx', resolveOptions(opts))
const src = (over: Partial<XlsxSource> = {}): XlsxSource => ({
  format: 'xlsx',
  sheet: 'S',
  sheetNumber: 1,
  hidden: false,
  part: 'table',
  firstRow: 1,
  lastRow: 2,
  firstColumn: 1,
  lastColumn: 2,
  ...over,
})
const FORMULA_MESSAGE = 'Formulas without a cached result are left empty; formulas are not evaluated'

it('rawStrings keeps string cells as given in rows; the text is still normalized', () => {
  const rows = [
    ['  a  b ', 'x\ny'],
    [' ', 1],
  ]
  const raw = builder()
  raw.addTable({
    rows: rows.map((r) => r.slice()),
    path: ['S'],
    source: src(),
    rowNumbers: [1, 2],
    columnNumbers: [1, 2],
    rawStrings: true,
  })
  const plain = builder()
  plain.addTable({
    rows: rows.map((r) => r.slice()),
    path: ['S'],
    source: src(),
    rowNumbers: [1, 2],
    columnNumbers: [1, 2],
  })
  const a = raw.finish({}).blocks[0] as TableBlock
  const b = plain.finish({}).blocks[0] as TableBlock
  expect([a.rows, a.text]).toEqual([
    [
      ['  a  b ', 'x\ny'],
      [' ', 1],
    ],
    tt('a b | x y\n | 1'),
  ])
  expect([b.rows, b.text]).toEqual([
    [
      ['a b', 'x\ny'],
      ['', 1],
    ],
    tt('a b | x y\n | 1'),
  ])
})

it('a cut xlsx table names the last row kept in source.lastRow (XLSX-19)', () => {
  const out = builder({ limits: { maxCells: 4 } })
  out.addTable({
    rows: [
      ['a', 'b'],
      ['c', 'd'],
      ['e', 'f'],
    ],
    path: ['S'],
    source: src({ firstRow: 2, lastRow: 9 }),
    rowNumbers: [2, 5, 9],
    columnNumbers: [1, 2],
    rawStrings: true,
  })
  const r = out.finish({})
  const t = r.blocks[0] as TableBlock
  expect([t.rowNumbers, t.source]).toEqual([[2, 5], src({ firstRow: 2, lastRow: 5 })])
  expect(Object.keys(t.source)).toEqual([
    'format',
    'sheet',
    'sheetNumber',
    'hidden',
    'part',
    'firstRow',
    'lastRow',
    'firstColumn',
    'lastColumn',
  ])
  expect(r.warnings).toEqual([expect.objectContaining({ code: 'OUTPUT_TRUNCATED', limit: 'maxCells' })])
})

it('a cut pptx table keeps its source as it was', () => {
  const out = new ResultBuilder('pptx', resolveOptions({ limits: { maxCells: 2 } }))
  const source = { format: 'pptx' as const, slide: 1, hidden: false, part: 'slide' as const }
  out.addTable({
    rows: [
      ['a', 'b'],
      ['c', 'd'],
    ],
    path: [],
    source,
  })
  expect((out.finish({}).blocks[0] as TableBlock).source).toBe(source)
})

it('limits gives the resolved limits', () => {
  expect(builder({ limits: { maxCells: 7 } }).limits).toEqual({ ...DEFAULT_LIMITS, maxCells: 7 })
})

it('gives one FORMULA_RESULT_MISSING warning per part with the counts summed; it never makes the result partial', () => {
  const out = builder()
  out.warnFormulaResultMissing('xl/worksheets/sheet1.xml', 2)
  out.warnFormulaResultMissing('xl/worksheets/sheet2.xml')
  out.warnFormulaResultMissing('xl/worksheets/sheet1.xml', 3)
  const r = out.finish({})
  expect(r.warnings).toEqual([
    { code: 'FORMULA_RESULT_MISSING', message: FORMULA_MESSAGE, part: 'xl/worksheets/sheet1.xml', count: 5 },
    { code: 'FORMULA_RESULT_MISSING', message: FORMULA_MESSAGE, part: 'xl/worksheets/sheet2.xml', count: 1 },
  ])
  expect(r.status).toBe('empty')
})

it('stop (Plan 2) stops the output with one OUTPUT_TRUNCATED warning, or throws LIMIT_EXCEEDED in error mode', () => {
  const out = builder()
  out.add({
    kind: 'paragraph',
    text: 'a',
    path: [],
    source: { format: 'xlsx', sheet: 'S', sheetNumber: 1, hidden: false, part: 'drawing' },
  })
  out.stop('maxCells')
  out.stop('maxOutputChars')
  const r = out.finish({})
  expect([out.stopped, r.status, r.text, r.warnings.map((w) => [w.code, w.limit])]).toEqual([
    true,
    'partial',
    'a',
    [['OUTPUT_TRUNCATED', 'maxCells']],
  ])
  expect(() => builder({ onOutputLimit: 'error' }).stop('maxCells')).toThrow(
    expect.objectContaining({ code: 'LIMIT_EXCEEDED', limit: 'maxCells' }),
  )
})

it('a table keeps its source as it was unless it is a cut or narrowed xlsx table with its range', () => {
  const table = (source: Source, maxCells: number, rowNumbers?: number[]) => {
    const out = builder({ limits: { maxCells } })
    const rows = [['a'], ['b']]
    out.addTable(rowNumbers === undefined ? { rows, path: [], source } : { rows, path: [], source, rowNumbers })
    return (out.finish({}).blocks[0] as TableBlock).source
  }
  const whole = src()
  const noRange: XlsxSource = { format: 'xlsx', sheet: 'S', sheetNumber: 1, hidden: false, part: 'table' }
  const noRowNumbers = src()
  expect(table(whole, 2, [1, 2])).toBe(whole)
  expect(table(noRange, 1, [1, 2])).toBe(noRange)
  expect(table(noRowNumbers, 1)).toBe(noRowNumbers)
  expect(table(src(), 1, [1, 2])).toEqual(src({ lastRow: 1 }))
  // With columnNumbers: a whole table that uses all its columns keeps its source; one that does not is narrowed.
  const columned = (rows: (string | null)[][]) => {
    const out = builder()
    const source = src({ lastRow: 1 })
    out.addTable({ rows, path: [], source, rowNumbers: [1], columnNumbers: [1, 2], rawStrings: true })
    return [source, (out.finish({}).blocks[0] as TableBlock).source]
  }
  const [all, allKept] = columned([['a', 'b']])
  expect(allKept).toBe(all)
  expect(columned([[null, 'b']])[1]).toEqual(src({ lastRow: 1, firstColumn: 2 }))
})

describe('a table with columnNumbers keeps the columns its kept rows use (spec §7.1)', () => {
  // Rows 1 and 2 use column 5 only; row 3, past the cut, uses columns 4 and 6.
  const rows = () => [
    [null, 'a', null],
    [null, 'b', null],
    ['x', null, 'y'],
  ]
  const input = (columns: boolean) => ({
    rows: rows(),
    path: ['S'],
    source: src({ firstRow: 1, lastRow: 3, firstColumn: 4, lastColumn: 6 }),
    rowNumbers: [1, 2, 3],
    ...(columns ? { columnNumbers: [4, 5, 6], hiddenColumns: [4, 5] } : {}),
    rawStrings: true,
  })

  it('a row past the cut does not widen the rows kept, by cells or by text', () => {
    for (const limits of [{ maxCells: 3 }, { maxOutputChars: 3 }]) {
      const out = builder({ limits })
      expect(out.addTable(input(true))).toBe('stopped')
      const r = out.finish({})
      const t = r.blocks[0] as TableBlock
      expect([t.rows, t.text, t.rowNumbers, t.columnNumbers, t.hiddenColumns, t.source]).toEqual([
        [['a'], ['b']],
        'a\nb',
        [1, 2],
        [5],
        [5],
        src({ firstRow: 1, lastRow: 2, firstColumn: 5, lastColumn: 5 }),
      ])
      expect(r.warnings.map((w) => w.limit)).toEqual([Object.keys(limits)[0]])
    }
  })

  it('a table without columnNumbers keeps its full width when cut', () => {
    const out = builder({ limits: { maxCells: 6 } })
    out.addTable(input(false))
    const t = out.finish({}).blocks[0] as TableBlock
    expect([t.rows, t.text]).toEqual([
      [
        [null, 'a', null],
        [null, 'b', null],
      ],
      tt(' | a\n | b'),
    ])
  })

  it('a whole table is kept and charged at the columns it uses', () => {
    const out = builder({ limits: { maxCells: 3 } })
    const narrow = { ...input(true), rows: [[null, 'a', null]], rowNumbers: [1] }
    expect(out.addTable(narrow)).toBe('added')
    // One cell charged, so a table of two more still fits.
    expect(out.addTable({ rows: [['c', 'd']], path: [], source: src(), columnNumbers: [1, 2] })).toBe('added')
    const [a, b] = out.finish({}).blocks as TableBlock[]
    expect([a?.rows, a?.columnNumbers, a?.text, b?.rows]).toEqual([[['a']], [5], 'a', [['c', 'd']]])
  })

  it('a column with display text but no filled cell is kept, so the text and the rows agree', () => {
    const out = builder()
    out.addTable({
      rows: [[null, 'a', null]],
      display: [['x', 'a', '']],
      path: [],
      source: src({ lastRow: 1, lastColumn: 3 }),
      rowNumbers: [1],
      columnNumbers: [1, 2, 3],
      rawStrings: true,
    })
    const t = out.finish({}).blocks[0] as TableBlock
    expect([t.rows, t.text, t.columnNumbers, t.source]).toEqual([
      [[null, 'a']],
      tt('x | a'),
      [1, 2],
      src({ lastRow: 1, lastColumn: 2 }),
    ])
  })
})

it('keys FORMULA_RESULT_MISSING by partKey: the first name given is shown', () => {
  const out = builder()
  out.warnFormulaResultMissing('xl/worksheets/Sheet1.xml')
  out.warnFormulaResultMissing('/xl\\worksheets/sheet1.xml', 2)
  expect(out.finish({}).warnings).toEqual([
    { code: 'FORMULA_RESULT_MISSING', message: FORMULA_MESSAGE, part: 'xl/worksheets/Sheet1.xml', count: 3 },
  ])
})
