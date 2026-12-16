import type { TableBlock } from '../../../src/api/types.ts'
import { TableReader } from '../../../src/formats/pptx/table.ts'
import { parseXml, type XmlHandler } from '../../../src/xml/parse.ts'
import { asSuccess, ctx, enc, tt } from '../../helpers/common.ts'
import { shape } from '../../helpers/pptx.ts'
import { readDeck } from '../../helpers/read.ts'

const read = readDeck // ExtractResult; narrowed with asSuccess before .hidden/.stats are read

const SOURCE = { format: 'pptx', slide: 1, hidden: false, part: 'slide' }
const rowsOf = (block: unknown): unknown => (block as TableBlock).rows

it('builds a rectangular grid with merges and clamps spans', async () => {
  const r = await read({
    slides: [
      {
        shapes: shape.table(
          [
            [{ text: 'Başlık', gridSpan: 2 }, { text: '', hMerge: true }, 'C'],
            [{ text: 'A', rowSpan: 2 }, 'satır1\nsatır2', { text: 'dev', gridSpan: 99 }],
            [{ text: '', vMerge: true }, '', ''],
          ],
          { gridCols: 3 },
        ),
      },
    ],
  })
  const t = r.blocks[0] as TableBlock
  expect(t.rows).toEqual([
    ['Başlık', null, 'C'],
    ['A', 'satır1\nsatır2', 'dev'],
    [null, '', ''],
  ])
  expect(t.text).toBe(tt('Başlık |  | C\nA | satır1 satır2 | dev')) // the trailing empty row leaves the text, not rows
})
it('drops tables with no text at all', async () => {
  expect(
    (
      await read({
        slides: [
          {
            shapes: shape.table([
              ['', ''],
              ['', ''],
            ]),
          },
        ],
      })
    ).status,
  ).toBe('empty')
})
it('a stray hMerge nulls only its own cell', async () => {
  const r = await read({
    slides: [{ shapes: shape.table([['a', { text: 'b', hMerge: true }, 'c']], { gridCols: 3 }) }],
  })
  expect((r.blocks[0] as TableBlock).rows).toEqual([['a', null, 'c']])
})
it.each([
  [
    'rowSpan 1e9',
    [
      [{ text: 'a', rowSpan: 1e9 }, 'b'],
      ['x', 'c'],
    ],
    [
      ['a', 'b'],
      [null, 'c'],
    ],
  ],
  ['gridSpan 0', [[{ text: 'a', gridSpan: '0' }, 'b']], [['a', 'b']]],
  ['gridSpan -1', [[{ text: 'a', gridSpan: '-1' }, 'b']], [['a', 'b']]],
  ['gridSpan x', [[{ text: 'a', gridSpan: 'x' }, 'b']], [['a', 'b']]],
  ['gridSpan 1.5', [[{ text: 'a', gridSpan: '1.5' }, 'b']], [['a', 'b']]],
  ['hMerge="0"', [['a', { text: 'b', hMerge: '0' }]], [['a', 'b']]],
] as const)('malformed spans: %s', async (_, rows, expected) => {
  const r = await read({ slides: [{ shapes: shape.table(rows as never, { gridCols: 2 }) }] })
  expect((r.blocks[0] as TableBlock).rows).toEqual(expected)
})
it('hidden table frames follow the hidden shape rule', async () => {
  const r = asSuccess(await read({ slides: [{ shapes: shape.table([['gizli']], { hidden: '1' }) }] }))
  expect([r.status, r.hidden.shapes]).toEqual(['empty', 1])
})

// Beyond the brief's list: the rules above that its tests leave open, and the maxCells bound on what is kept.

it('reads tables in shape-tree order, inside groups, with the slide title as path', async () => {
  const r = await read({
    slides: [
      {
        shapes:
          shape.title('Satış') + shape.group(shape.table([['a', 'b']], { gridCols: 2 })) + shape.textBox(['sonra']),
      },
    ],
  })
  expect(r.blocks.map((b) => [b.kind, b.text, b.path, b.source])).toEqual([
    ['heading', 'Satış', [], SOURCE],
    ['table', tt('a | b'), ['Satış'], SOURCE],
    ['paragraph', 'sonra', ['Satış'], SOURCE],
  ])
})
it('reads a frame as a table when the last path segment of its graphicData uri is "table"', async () => {
  const strict = shape
    .table([['katı']])
    .replace('http://schemas.openxmlformats.org/drawingml/2006/table', 'http://purl.oclc.org/ooxml/drawingml/table')
  const chart = shape.table([['grafik']]).replace('drawingml/2006/table', 'drawingml/2006/chart')
  const deeper = shape.table([['derin']]).replace('drawingml/2006/table', 'drawingml/2006/table/x')
  const r = await read({ slides: [{ shapes: strict + chart + deeper }] })
  expect(r.blocks.map((b) => b.text)).toEqual(['katı'])
})
it('joins the paragraphs of a cell with \\n, list paragraphs and line breaks included', async () => {
  const xml =
    '<a:p><a:r><a:t>bir</a:t></a:r><a:br/><a:r><a:t>iki</a:t></a:r></a:p>' +
    '<a:p><a:pPr><a:buChar char="•"/></a:pPr><a:r><a:t>madde</a:t></a:r></a:p>'
  const r = await read({ slides: [{ shapes: shape.table([[{ xml }, 'x']], { gridCols: 2 }) }] })
  expect(r.blocks.map((b) => [b.kind, b.text, rowsOf(b)])).toEqual([
    ['table', tt('bir iki madde | x'), [['bir\niki\nmadde', 'x']]],
  ])
})

it('drops the cells past the grid and pads short rows with empty cells', async () => {
  const r = await read({ slides: [{ shapes: shape.table([['a', 'b', 'dışarıda'], ['c']], { gridCols: 2 }) }] })
  expect(r.blocks.map(rowsOf)).toEqual([
    [
      ['a', 'b'],
      ['c', ''],
    ],
  ])
})
it('a table whose only text lies past its grid is empty', async () => {
  const r = await read({ slides: [{ shapes: shape.table([['', 'dışarıda']], { gridCols: 1 }) }] })
  expect(r.status).toBe('empty')
})
it('without a grid, the widest row sets the width', async () => {
  const r = await read({ slides: [{ shapes: shape.table([['a'], ['b', 'c', 'd']]) }] })
  expect(r.blocks.map(rowsOf)).toEqual([
    [
      ['a', '', ''],
      ['b', 'c', 'd'],
    ],
  ])
})
it('a grid after the first row does not set the width (the schema puts the grid first)', async () => {
  const late = shape.table([['a', 'b']]).replace('</a:tbl>', '<a:tblGrid><a:gridCol w="1"/></a:tblGrid></a:tbl>')
  const r = await read({ slides: [{ shapes: late }] })
  expect(r.blocks.map(rowsOf)).toEqual([[['a', 'b']]])
})

it('opens a 2×2 merge as PowerPoint writes it', async () => {
  const r = await read({
    slides: [
      {
        shapes: shape.table(
          [
            [{ text: 'X', gridSpan: 2, rowSpan: 2 }, { hMerge: true }, 'c'],
            [{ gridSpan: 2, vMerge: true }, { hMerge: true, vMerge: true }, 'd'],
            ['e', 'f', 'g'],
          ],
          { gridCols: 3 },
        ),
      },
    ],
  })
  expect(r.blocks.map(rowsOf)).toEqual([
    [
      ['X', null, 'c'],
      [null, null, 'd'],
      ['e', 'f', 'g'],
    ],
  ])
})
it('a rowSpan covers every column of its gridSpan, unmarked cells included', async () => {
  const r = await read({
    slides: [
      {
        shapes: shape.table(
          [
            [{ text: 'X', gridSpan: 2, rowSpan: 2 }, 'y', 'c'],
            ['p', 'q', 'r'],
            ['s', 't', 'u'],
          ],
          { gridCols: 3 },
        ),
      },
    ],
  })
  expect(r.blocks.map(rowsOf)).toEqual([
    [
      ['X', null, 'c'],
      [null, null, 'r'],
      ['s', 't', 'u'],
    ],
  ])
})
it('a rowSpan counts rows: a row without a cell at its column still uses one', async () => {
  const r = await read({
    slides: [{ shapes: shape.table([[{ text: 'a', rowSpan: 2 }, 'b'], [], ['c', 'd']], { gridCols: 2 }) }],
  })
  expect(r.blocks.map(rowsOf)).toEqual([
    [
      ['a', 'b'],
      ['', ''],
      ['c', 'd'],
    ],
  ])
})

it('cuts a table that outgrows maxCells at a row boundary and stops reading', async () => {
  const rows = Array.from({ length: 10 }, (_, i) => [`r${i}`, 'x'])
  const r = await read(
    { slides: [{ shapes: shape.table(rows, { gridCols: 2 }) + shape.textBox(['sonra']) }] },
    { limits: { maxCells: 7 } },
  )
  expect(r.status).toBe('partial')
  expect(r.blocks.map(rowsOf)).toEqual([rows.slice(0, 3)])
  expect(r.warnings).toEqual([expect.objectContaining({ code: 'OUTPUT_TRUNCATED', limit: 'maxCells' })])
})
it('reports a truncation, not an empty table, when the only text lies past maxCells', async () => {
  const rows = [...Array.from({ length: 20 }, () => ['', '']), ['', 'son']]
  const r = await read({ slides: [{ shapes: shape.table(rows, { gridCols: 2 }) }] }, { limits: { maxCells: 7 } })
  expect([r.status, r.blocks]).toEqual(['partial', []])
  expect(r.warnings).toEqual([expect.objectContaining({ code: 'OUTPUT_TRUNCATED', limit: 'maxCells' })])
})
it('without a grid, a wide row past maxCells still sets the width', async () => {
  const rows = [...Array.from({ length: 10 }, (_, i) => [`r${i}`]), ['a', 'b', 'c', 'd', 'e']]
  const r = await read({ slides: [{ shapes: shape.table(rows) }] }, { limits: { maxCells: 6 } })
  expect([r.status, r.blocks.map(rowsOf)]).toEqual(['partial', [[['r0', '', '', '', '']]]])
})
it.each([
  ['without a grid', undefined],
  ['with a grid', 50],
])('a row wider than maxCells is never output, wherever its text is (%s)', async (_, gridCols) => {
  const row = Array.from({ length: 50 }, (_, i) => (i === 49 ? 'son' : ''))
  const o = gridCols === undefined ? {} : { gridCols }
  const r = await read({ slides: [{ shapes: shape.table([row], o) }] }, { limits: { maxCells: 10 } })
  expect([r.status, r.blocks]).toEqual(['partial', []])
  expect(r.warnings).toEqual([expect.objectContaining({ code: 'OUTPUT_TRUNCATED', limit: 'maxCells' })])
})

it('includes hidden tables with include.hidden', async () => {
  const r = asSuccess(
    await read({ slides: [{ shapes: shape.table([['gizli']], { hidden: '1' }) }] }, { include: { hidden: true } }),
  )
  expect([r.blocks.map((b) => b.text), r.hidden.shapes]).toEqual([['gizli'], 1])
})
it('a hidden slide whose only text is a table is counted', async () => {
  const r = asSuccess(await read({ slides: [{ shapes: shape.table([['gizli']]), show: '0' }] }))
  expect([r.status, r.hidden.slides, r.hidden.shapes]).toEqual(['empty', 1, 0])
})
it('hidden tables count once per outermost hidden owner: a hidden group, or the frame in a visible group', async () => {
  const shapes =
    shape.group(shape.table([['x']], { hidden: '1' }), { hidden: '1' }) +
    shape.group(shape.textBox(['görünür']) + shape.table([['y']], { hidden: '1' }))
  const r = asSuccess(await read({ slides: [{ shapes }] }))
  expect([r.blocks.map((b) => b.text), r.hidden.shapes]).toEqual([['görünür'], 2])
  const all = asSuccess(await read({ slides: [{ shapes }] }, { include: { hidden: true } }))
  expect([all.blocks.map((b) => b.text), all.hidden.shapes]).toEqual([['x', 'görünür', 'y'], 2])
})
// Found by the truncation property (test/fuzz/extract.fuzz.test.ts): with maxCells 0 only column 0 is stored, and the
// rowSpan coverage of column 1 was not tracked, so the covered cell's text counted.
describe('a cell a rowSpan covers stays covered past the columns maxCells lets out', () => {
  const rows = [
    ['', { text: '', rowSpan: 2 }],
    ['', 'covered'],
  ]
  it('a table whose only text is covered is empty, not truncated', async () => {
    const frame = shape.table(rows, { gridCols: 2 })
    expect(await tableRows(frame, 0)).toEqual([['']])
    const r = asSuccess(await read({ slides: [{ shapes: frame }] }, { limits: { maxCells: 0 } }))
    expect([r.status, r.blocks, r.warnings]).toEqual(['empty', [], []])
  })
  it('a hidden table whose only text is covered is not counted', async () => {
    const frame = shape.table(rows, { gridCols: 2, hidden: '1' })
    const r = asSuccess(await read({ slides: [{ shapes: frame }] }, { limits: { maxCells: 0 } }))
    expect([r.status, r.hidden.found, r.warnings]).toEqual(['empty', false, []])
  })
})
it('a hidden table whose only text lies past maxCells is counted', async () => {
  const rows = [...Array.from({ length: 20 }, () => ['', '']), ['', 'son']]
  const r = asSuccess(
    await read({ slides: [{ shapes: shape.table(rows, { gridCols: 2, hidden: '1' }) }] }, { limits: { maxCells: 7 } }),
  )
  expect([r.status, r.blocks, r.hidden.shapes]).toEqual(['empty', [], 1])
})

const ROOT_NS =
  'xmlns:a="http://schemas.openxmlformats.org/drawingml/2006/main" ' +
  'xmlns:p="http://schemas.openxmlformats.org/presentationml/2006/main"'

/** Parses `frame` and routes the events inside its `a:tbl` to a TableReader, as the slide reader does. */
async function tableRows(frame: string, maxCells: number): Promise<(string | null)[][]> {
  const reader = new TableReader(maxCells, Infinity)
  let depth = 0
  let tblDepth = 0
  const router: XmlHandler = {
    start: (name, attrs) => {
      depth++
      if (tblDepth !== 0) reader.start(name, attrs)
      else if (name.local === 'tbl') tblDepth = depth
    },
    end: (name) => {
      if (depth === tblDepth) tblDepth = 0
      else if (tblDepth !== 0) reader.end(name)
      depth--
    },
    text: (t) => {
      if (tblDepth !== 0) reader.text(t)
    },
  }
  async function* one() {
    yield enc(`<root ${ROOT_NS}>${frame}</root>`)
  }
  await parseXml(one(), router, ctx(), 'test.xml')
  return reader.rows()
}

it('a TableReader keeps no more rows than maxCells can let out, plus one', async () => {
  const rows = Array.from({ length: 1000 }, (_, i) => [`r${i}`, 'x', 'y'])
  expect(await tableRows(shape.table(rows, { gridCols: 3 }), 10)).toEqual(rows.slice(0, 4))
  expect(await tableRows(shape.table(rows), 10)).toEqual(rows.slice(0, 4))
  // Eleven narrow rows are stored before a wide one sets the width: only the rows that width lets out are padded.
  const narrow = Array.from({ length: 11 }, (_, i) => [`r${i}`])
  const wide = await tableRows(shape.table([...narrow, ['a', 'b', 'c', 'd', 'e', 'f', 'g', 'h', 'i', 'j']]), 10)
  expect(wide).toEqual(narrow.slice(0, 2).map(([text]) => [text, ...new Array(9).fill('')]))
})
it('a TableReader keeps at most maxCells + 1 cells of a row', async () => {
  const row = Array.from({ length: 1000 }, (_, i) => `c${i}`)
  expect(await tableRows(shape.table([row]), 10)).toEqual([row.slice(0, 11)])
  expect(await tableRows(shape.table([row], { gridCols: 1000 }), 10)).toEqual([row.slice(0, 11)])
  expect(await tableRows(shape.table([row], { gridCols: 1000 }), 2.5)).toEqual([row.slice(0, 3)])
})

// ResultBuilder.addTable's maxCells cut and TableReader.rows() are coupled: the internal row that carries text past
// the cut must fall at or after the first row addTable refuses (see the comment at the cut in src/core/result.ts).

const SENTINEL = 'nöbetçi'

/** `before` empty rows of `width` cells, then one whose last cell holds SENTINEL: the table's only text. */
const sentinelRows = (width: number, before = 20): string[][] => [
  ...Array.from({ length: before }, () => new Array<string>(width).fill('')),
  [...new Array<string>(width - 1).fill(''), SENTINEL],
]

it.each<[string, number, string[][], number | undefined]>([
  ['width 1', 3, sentinelRows(1), 1],
  ['width 1, maxCells 1', 1, sentinelRows(1), 1],
  ['maxCells a multiple of the width', 6, sentinelRows(3), 3],
  ['maxCells exactly one row', 4, sentinelRows(4), 4],
  ['maxCells not a multiple of the width', 7, sentinelRows(3), 3],
  ['maxCells smaller than one row', 3, sentinelRows(5), 5],
  ['no grid, maxCells a multiple of the width', 4, sentinelRows(2), undefined],
  ['no grid, maxCells smaller than one row', 3, sentinelRows(5), undefined],
  ['no grid, the text in a late wide row', 4, [[''], [''], ['', '', SENTINEL]], undefined],
])('never outputs the internal row of text past maxCells: %s', async (_, maxCells, rows, gridCols) => {
  const frame = shape.table(rows, gridCols === undefined ? {} : { gridCols })
  // The case reaches the internal row: rows() ends with it, after rows without text.
  const got = await tableRows(frame, maxCells)
  expect(got.at(-1)?.[0]).toBe(SENTINEL)
  expect(got.slice(0, -1).every((row) => row.every((cell) => cell === null || cell === ''))).toBe(true)
  // And it is never output, whatever the width and maxCells: the table is cut before it.
  const r = asSuccess(await read({ slides: [{ shapes: frame }] }, { limits: { maxCells } }))
  expect([r.status, r.blocks, r.text.includes(SENTINEL)]).toEqual(['partial', [], false])
  expect(r.warnings).toEqual([expect.objectContaining({ code: 'OUTPUT_TRUNCATED', limit: 'maxCells' })])
})

it('keeps the empty paragraphs at the start of a cell as line breaks in rows', async () => {
  const r = await read({ slides: [{ shapes: shape.table([[{ text: '\nEtiket' }, 'x\ny']], { gridCols: 2 }) }] })
  expect([rowsOf(r.blocks[0]), r.blocks[0]?.text]).toEqual([[['\nEtiket', 'x\ny']], tt('Etiket | x y')])
})

it('counts the line breaks a cell keeps in rows beyond its text towards maxOutputChars', async () => {
  // 'a', 199,999 empty paragraphs and 'b': 'a b' in the text, a value of 200,002 characters in rows.
  const deck = { slides: [{ shapes: shape.table([[`a${'\n'.repeat(200_000)}b`]], { gridCols: 1 }) }] }
  const r = asSuccess(await read(deck, { limits: { maxOutputChars: 100 } }))
  expect([r.status, r.blocks, r.warnings.map((w) => [w.code, w.limit])]).toEqual([
    'partial',
    [],
    [['OUTPUT_TRUNCATED', 'maxOutputChars']],
  ])
})
