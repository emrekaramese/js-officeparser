import type { ExtractOptions, ExtractResult, TableBlock } from '../../../src/api/types.ts'
import { tt } from '../../helpers/common.ts'
import { book, colName, readBook, type XlsxSpec, xlsxFiles } from '../../helpers/xlsx.ts'
import { zip } from '../../helpers/zip.ts'

const NS = 'http://schemas.openxmlformats.org/spreadsheetml/2006/main'
const tableOf = (r: { blocks: readonly unknown[] }) => (r.blocks as TableBlock[]).find((b) => b.kind === 'table')
const counts = (r: { hidden: { sheets: number; rows: number; columns: number; found: boolean } }) => [
  r.hidden.sheets,
  r.hidden.rows,
  r.hidden.columns,
  r.hidden.found,
]

it('merged cells keep the value top-left; bad, single and out-of-range refs are ignored (XLSX-08)', async () => {
  const r = await book({
    sheets: [
      {
        name: 'M',
        rows: [
          ['Başlık', 'x', null],
          ['a', 'b', 'c'],
        ],
        merges: ['A1:C1', 'Z9', 'bad', 'A1:XFD1048577'],
      },
    ],
  })
  expect(tableOf(r)?.rows).toEqual([
    ['Başlık', null, null],
    ['a', 'b', 'c'],
  ])
})

it('a merge of the whole sheet gives one cell (adversarial, §8.2)', async () => {
  const r = await book({
    sheets: [
      {
        name: 'M',
        rows: [
          { r: 1, cells: ['a', { r: 'XFD1', v: '1' }] },
          { r: 1048576, cells: ['c'] },
        ],
        merges: ['A1:XFD1048576'],
      },
    ],
  })
  expect([tableOf(r)?.rows, tableOf(r)?.rowNumbers, tableOf(r)?.columnNumbers]).toEqual([[['a']], [1], [1]])
})

it('ignores <dimension>: a lying dimension neither limits nor allocates (XLSX-07)', async () => {
  const xml = (ref: string) =>
    `<worksheet xmlns="${NS}"><dimension ref="${ref}"/><sheetData><row r="1"><c r="A1"><v>1</v></c></row>` +
    '<row r="3"><c r="C3"><v>3</v></c></row></sheetData></worksheet>'
  // Column B holds no cell: it is left out.
  for (const ref of ['A1:XFD1048576', 'A1', 'bad']) {
    const t = tableOf(await book({ sheets: [{ name: 'D', xml: xml(ref) }] }))
    expect([t?.rows, t?.columnNumbers]).toEqual([
      [
        [1, null],
        [null, 3],
      ],
      [1, 3],
    ])
  }
})

it('a column range that hides every column leaves the sheet empty and counts only the filled columns', async () => {
  const r = await book({
    sheets: [{ name: 'H', cols: [{ min: 1, max: 16384, hidden: '1' }], rows: [['a', 'b'], ['c']] }],
  })
  expect([r.status, r.blocks, counts(r)]).toEqual(['empty', [], [0, 0, 2, true]])
})

describe('far-cell: A1 and XFD1048576 (XLSX-07, -19, -20)', () => {
  const spec: XlsxSpec = {
    sheets: [
      {
        name: 'S',
        rows: [
          { r: 1, cells: ['a'] },
          { r: 1048576, cells: [{ r: 'XFD1048576', v: '9' }] },
        ],
      },
    ],
  }
  it('outputs the two rows and the two columns that hold a cell', async () => {
    const r = await book(spec)
    const t = tableOf(r)
    expect([t?.rowNumbers, t?.rows.length, t?.rows[0]?.length, t?.columnNumbers?.at(-1), t?.text]).toEqual([
      [1, 1048576],
      2,
      2,
      16384,
      tt('a\n | 9'),
    ])
    expect(colName(16384)).toBe('XFD')
  })
  it('is cut at a row under maxCells; source.lastRow names the last kept row', async () => {
    const r = await book(spec, { limits: { maxCells: 3 } })
    const t = tableOf(r)
    expect([t?.rowNumbers, t?.source, r.status, r.warnings.map((w) => w.limit)]).toEqual([
      [1],
      {
        format: 'xlsx',
        sheet: 'S',
        sheetNumber: 1,
        hidden: false,
        part: 'table',
        firstRow: 1,
        lastRow: 1,
        firstColumn: 1,
        lastColumn: 1,
      },
      'partial',
      ['maxCells'],
    ])
  })
})

describe('hidden rows, columns and sheets (XLSX-25, -36)', () => {
  // The column and row 3 use LibreOffice's spelling, hidden="true".
  const rowsCols: XlsxSpec = {
    sheets: [
      {
        name: 'G',
        cols: [{ min: 2, max: 2, hidden: 'true' }],
        rows: [['a', 'x', 'c'], { hidden: '1', cells: ['gizli'] }, { hidden: 'true', cells: ['gizli2'] }, ['son']],
      },
    ],
  }
  it('leaves hidden rows and columns out by default, counted once each', async () => {
    const r = await book(rowsCols)
    const t = tableOf(r)
    expect([t?.rows, t?.rowNumbers, t?.columnNumbers, counts(r)]).toEqual([
      [
        ['a', 'c'],
        ['son', null],
      ],
      [1, 4],
      [1, 3],
      [0, 2, 1, true],
    ])
  })
  it('adds and lists them with include.hidden', async () => {
    const r = await book(rowsCols, { include: { hidden: true } })
    const t = tableOf(r)
    expect([t?.rows, t?.hiddenRows, t?.hiddenColumns, counts(r)]).toEqual([
      [
        ['a', 'x', 'c'],
        ['gizli', null, null],
        ['gizli2', null, null],
        ['son', null, null],
      ],
      [2, 3],
      [2],
      [0, 2, 1, true],
    ])
  })
  const states: XlsxSpec = {
    sheets: [
      { name: 'Görünür', rows: [['v']] },
      { name: 'Gizli', state: 'hidden', rows: [['h']] },
      { name: 'Çok gizli', state: 'veryHidden', rows: [['vh']] },
      { name: 'Boş gizli', state: 'hidden' },
      { name: 'Gizli grafik', state: 'hidden', kind: 'chartsheet' },
    ],
  }
  it('counts hidden and very hidden sheets with content; with include.hidden their blocks are marked hidden', async () => {
    const off = await book(states)
    expect([off.text, off.stats.sheets, counts(off), off.warnings]).toEqual(['Görünür\n\nv', 1, [2, 0, 0, true], []])
    const on = await book(states, { include: { hidden: true } })
    expect(
      on.blocks.map((b) => [
        b.kind,
        b.source.format === 'xlsx' && b.source.sheetNumber,
        b.source.format === 'xlsx' && b.source.hidden,
      ]),
    ).toEqual([
      ['heading', 1, false],
      ['table', 1, false],
      ['heading', 2, true],
      ['table', 2, true],
      ['heading', 3, true],
      ['table', 3, true],
    ])
    expect([on.stats.sheets, counts(on), on.warnings.map((w) => w.part)]).toEqual([
      3,
      [2, 0, 0, true],
      ['xl/chartsheets/sheet5.xml'],
    ])
  })
  it('a workbook whose only content is hidden is empty, not an error (Review Focus 4)', async () => {
    const r = await book({ sheets: [{ name: 'Boş' }, { name: 'Veri', state: 'hidden', rows: [['gizli veri']] }] })
    expect([r.status, r.blocks, counts(r), r.hidden.complete]).toEqual(['empty', [], [1, 0, 0, true], true])
  })
  it('an excluded hidden sheet is read only to its first filled cell (adversarial, §8.2)', async () => {
    const xml = `<worksheet xmlns="${NS}"><sheetData><row r="1"><c r="A1"><v>1</v></c></row><row r="2"><c`
    const spec: XlsxSpec = {
      sheets: [
        { name: 'V', rows: [['v']] },
        { name: 'H', state: 'hidden', xml },
      ],
    }
    const off = await book(spec)
    expect([off.status, off.warnings, counts(off)]).toEqual(['ok', [], [1, 0, 0, true]])
    const on = await book(spec, { include: { hidden: true } })
    expect([on.status, on.warnings.map((w) => [w.code, w.part])]).toEqual([
      'partial',
      [['PART_SKIPPED', 'xl/worksheets/sheet2.xml']],
    ])
  })
  it('gives no formula or rich-value warning for hidden cells unless they are included', async () => {
    const spec: XlsxSpec = {
      sheets: [
        {
          name: 'F',
          cols: [{ min: 3, max: 3, hidden: '1' }],
          rows: [['a', null, { vm: 1, v: '1' }], { hidden: '1', cells: [{ f: 'X()' }] }],
        },
      ],
    }
    expect((await book(spec)).warnings).toEqual([])
    expect((await book(spec, { include: { hidden: true } })).warnings.map((w) => [w.code, w.count])).toEqual([
      ['UNSUPPORTED_CONTENT', 1],
      ['FORMULA_RESULT_MISSING', 1],
    ])
  })
  it('a merged range whose top-left cell is in a hidden row shows no value; include.hidden gives it back', async () => {
    // Rows a, b, c; A1:A2 merged, row 1 hidden.
    const spec: XlsxSpec = {
      sheets: [{ name: 'S', rows: [{ hidden: '1', cells: ['a'] }, ['b'], ['c']], merges: ['A1:A2'] }],
    }
    const off = await book(spec)
    const on = await book(spec, { include: { hidden: true } })
    expect([tableOf(off)?.rows, off.hidden.rows, tableOf(on)?.rows]).toEqual([[['c']], 1, [['a'], ['c']]])
  })
  it('a merged range whose top-left cell is in a hidden column shows no value; include.hidden gives it back', async () => {
    // A1:B1 merged, column A hidden; B2 filled.
    const spec: XlsxSpec = {
      sheets: [{ name: 'S', cols: [{ min: 1, max: 1, hidden: '1' }], rows: [['a'], [null, 'b']], merges: ['A1:B1'] }],
    }
    const off = await book(spec)
    const on = await book(spec, { include: { hidden: true } })
    expect([tableOf(off)?.rows, off.hidden.columns, tableOf(on)?.rows]).toEqual([
      [['b']],
      1,
      [
        ['a', null],
        [null, 'b'],
      ],
    ])
  })
})

describe('what the reader gives the sheet builder (decisions 51, 52)', () => {
  const worksheet = (body: string) => `<worksheet xmlns="${NS}">${body}</worksheet>`
  const sheet = async (body: string, opts?: ExtractOptions) => {
    const r = await book({ sheets: [{ name: 'S', xml: worksheet(body) }] }, opts)
    return { r, t: tableOf(r) }
  }
  const fiveCells =
    '<c r="A1"><v>1</v></c><c r="B1"><v>2</v></c><c r="C1"><v>3</v></c><c r="D1"><v>4</v></c><c r="XFD1"><v>5</v></c>'

  it('a column is hidden by a hidden x:col whose min and max are positive integers; past XFD they clip or drop it', async () => {
    // The values left in row 1 (A1…D1 hold 1…4, XFD1 5) and the hidden columns counted.
    const all: [number[], number] = [[1, 2, 3, 4, 5], 0]
    const cases: Array<[string, [number[], number]]> = [
      ['min="2" max="2" hidden="1"', [[1, 3, 4, 5], 1]],
      ['min=" +2 " max="2 " hidden=" true "', [[1, 3, 4, 5], 1]],
      ['min="3" max="2" hidden="1"', [[1, 4, 5], 2]],
      ['min="16384" max="99999999999999999999" hidden="1"', [[1, 2, 3, 4], 1]],
      ['min="16385" max="99999" hidden="1"', all],
      ['min="0" max="2" hidden="1"', all],
      ['min="2" max="0" hidden="1"', all],
      ['min="2" hidden="1"', all],
      ['max="2" hidden="1"', all],
      ['min="-1" max="2" hidden="1"', all],
      ['min="1.5" max="2" hidden="1"', all],
      ['min="x" max="2" hidden="1"', all],
      ['min="2" max="2"', all],
      ['min="2" max="2" hidden="0"', all],
      ['min="2" max="2" hidden="false"', all],
      ['min="2" max="2" hidden="TRUE"', all],
    ]
    for (const [attrs, expected] of cases) {
      const { r, t } = await sheet(`<cols><col ${attrs}/></cols><sheetData><row r="1">${fiveCells}</row></sheetData>`)
      expect([attrs, t?.rows[0]?.filter((v) => v !== null), r.hidden.columns]).toEqual([attrs, ...expected])
    }
  })

  it('reads every x:cols before the first x:c of sheetData, and no x:col after it, even an empty one', async () => {
    const hideA = '<cols><col min="1" max="1" hidden="1"/></cols>'
    const hideB = '<cols><col min="2" max="2" hidden="1"/></cols>'
    const twoCells = '<sheetData><row r="2"><c r="A2"><v>1</v></c><c r="B2"><v>2</v></c></row></sheetData>'
    const columns = async (body: string) => (await sheet(body)).t?.columnNumbers
    // Both columns hidden: the sheet is read, and empty.
    const hidden = (await sheet(`${hideA}${hideB}${twoCells}`)).r
    expect([hidden.status, hidden.blocks, hidden.hidden.columns]).toEqual(['empty', [], 2])
    // The second sheetData is read too; an x:cols between the two counts only while no x:c has started.
    expect(await columns(`<sheetData><row r="1"/></sheetData>${hideA}${twoCells}`)).toEqual([2])
    expect(await columns(`<sheetData><row r="1"><c r="Z1"/></row></sheetData>${hideA}${twoCells}`)).toEqual([1, 2])
    expect(await columns(`${twoCells}${hideA}`)).toEqual([1, 2])
  })

  it('a row is hidden when its hidden attribute is true, its number counted as any row', async () => {
    const rows = (hidden: string) =>
      `<sheetData><row r="1"><c><v>1</v></c></row><row${hidden}><c><v>2</v></c></row><row><c><v>3</v></c></row></sheetData>`
    for (const [hidden, rowNumbers] of [
      [' hidden=" 1 "', [1, 3]],
      [' r="2" hidden="true"', [1, 3]],
      [' hidden="0"', [1, 2, 3]],
      [' hidden="false"', [1, 2, 3]],
      [' hidden="TRUE"', [1, 2, 3]],
      [' hidden=""', [1, 2, 3]],
    ] as const) {
      const { r, t } = await sheet(rows(hidden))
      expect([hidden, t?.rowNumbers, r.hidden.rows]).toEqual([hidden, rowNumbers, rowNumbers.length === 2 ? 1 : 0])
    }
  })

  it('merges a range of two refs only; any other ref, and a mergeCell outside x:mergeCells, is ignored', async () => {
    const data =
      '<sheetData><row r="1"><c r="A1"><v>1</v></c><c r="B1"><v>2</v></c><c r="C1"><v>3</v></c></row>' +
      '<row r="2"><c r="A2"><v>4</v></c></row><row r="12"><c r="A12"><v>5</v></c></row></sheetData>'
    const rows = async (after: string) => (await sheet(data + after)).t?.rows
    // The merged cells are emptied, so the table keeps only column A.
    const merged = [[1], [4], [5]]
    const kept = [
      [1, 2, 3],
      [4, null, null],
      [5, null, null],
    ]
    const merge = (ref: string) => `<mergeCells><mergeCell ref="${ref}"/></mergeCells>`
    for (const ref of ['A1:C1', 'a1:c1', 'C1:A1', 'c1:A1']) expect([ref, await rows(merge(ref))]).toEqual([ref, merged])
    // A12 alone is no range: neither A1:A12 nor anything else.
    for (const ref of ['A12', 'A1:B1:C1', '$A$1:$C$1', ' A1:C1', 'A1:C1 ', 'A1:', ':C1', 'A1:A1', 'A1-C1', ''])
      expect([ref, await rows(merge(ref))]).toEqual([ref, kept])
    expect(await rows('<mergeCells><mergeCell/></mergeCells>')).toEqual(kept)
    for (const misplaced of [
      '<mergeCell ref="A1:C1"/>',
      '<mergeCells><merge ref="A1:C1"/></mergeCells>',
      '<cols><mergeCell ref="A1:C1"/></cols>',
      '<mergeCells><foo><mergeCell ref="A1:C1"/></foo></mergeCells>',
      '<o:mergeCells xmlns:o="urn:o"><mergeCell ref="A1:C1"/></o:mergeCells>',
      '<mergeCells><o:mergeCell xmlns:o="urn:o" ref="A1:C1"/></mergeCells>',
    ])
      expect(await rows(misplaced)).toEqual(kept)
    // Several mergeCells elements are all read, wherever they stand in the worksheet.
    expect((await sheet(`${merge('A1:C1')}${data}${merge('A2:A12')}`)).t?.rows).toEqual([[1], [4]])
  })

  it('applies a merge listed after </sheetData> to the cells kept when maxCells cuts the sheet', async () => {
    const data =
      '<sheetData><row r="1"><c r="A1"><v>1</v></c><c r="B1"><v>2</v></c></row>' +
      '<row r="2"><c r="A2"><v>3</v></c><c r="B2"><v>4</v></c></row></sheetData>'
    const read = async (after: string) => {
      const { r, t } = await sheet(data + after, { limits: { maxCells: 2 } })
      return [r.status, t?.rows, t?.columnNumbers]
    }
    expect(await read('')).toEqual(['partial', [[1, 2]], [1, 2]])
    expect(await read('<mergeCells><mergeCell ref="A1:B1"/></mergeCells>')).toEqual(['partial', [[1]], [1]])
  })

  it('reads x:col only in x:cols of the worksheet, both of the main namespace', async () => {
    const data = '<sheetData><row r="1"><c r="A1"><v>1</v></c><c r="B1"><v>2</v></c></row></sheetData>'
    for (const misplaced of [
      '<col min="1" max="1" hidden="1"/>',
      '<cols><column min="1" max="1" hidden="1"/></cols>',
      '<mergeCells><col min="1" max="1" hidden="1"/></mergeCells>',
      '<cols><foo><col min="1" max="1" hidden="1"/></foo></cols>',
      '<o:cols xmlns:o="urn:o"><col min="1" max="1" hidden="1"/></o:cols>',
      '<cols><o:col xmlns:o="urn:o" min="1" max="1" hidden="1"/></cols>',
    ])
      expect((await sheet(misplaced + data)).t?.columnNumbers).toEqual([1, 2])
  })

  // Hidden row 2, hidden column B, a merge over row 1 and a formula in the hidden row.
  const mixed: XlsxSpec = {
    sheets: [
      {
        name: 'G',
        cols: [{ min: 2, max: 2, hidden: '1' }],
        rows: [['a', 'b', 'c', 'd'], { hidden: 'true', cells: ['gizli', { f: 'X()' }] }, ['son']],
        merges: ['C1:D1'],
      },
    ],
  }
  const plain = (r: ExtractResult) => JSON.parse(JSON.stringify(r)) as unknown

  it('reads Strict SpreadsheetML alike (XLSX-39)', async () => {
    for (const include of [{}, { include: { hidden: true } }]) {
      const transitional = await book(mixed, include)
      expect(plain(await book({ ...mixed, strict: true }, include))).toEqual(plain(transitional))
    }
    const t = tableOf(await book({ ...mixed, strict: true }))
    expect([t?.rows, t?.rowNumbers, t?.columnNumbers]).toEqual([
      [
        ['a', 'c'],
        ['son', null],
      ],
      [1, 3],
      [1, 3],
    ])
  })

  it('gives the same output when the sheet list is long and the workbook is parsed again (F8)', async () => {
    const files = xlsxFiles(mixed)
    const padding = '<sheet name="P" sheetId="999" r:id="rIdS1"/>'.repeat(1100)
    const long = {
      ...files,
      'xl/workbook.xml': (files['xl/workbook.xml'] as string).replace('</sheets>', `${padding}</sheets>`),
    }
    for (const include of [{}, { include: { hidden: true } }]) {
      const held = plain(await readBook(zip(files), include))
      expect(plain(await readBook(zip(long), include))).toEqual(held)
    }
  })
})
