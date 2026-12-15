import { head, MAX_LINES, measure, pickTable, render } from '../../../scripts/table-text-samples.mjs'

it('measures a table by its rows: the values, and the separators its lines need', () => {
  expect(
    measure({
      rows: [
        ['a', '', 'c'],
        [null, 'b', null],
        ['', null, ''],
        [1, 0, false],
      ],
    }),
  ).toEqual({
    values: 6,
    separators: 5,
  })
})
it('picks the table with the most rows, and none below 2 × 2', () => {
  const table = (rows: unknown[][]) => ({ kind: 'table', rows })
  const blocks = [
    { kind: 'paragraph' },
    table([['a', 'b']]),
    table([
      ['a', 'b'],
      ['c', 'd'],
    ]),
    table([['a'], ['b'], ['c']]),
    table([
      ['a', 'b'],
      ['c', 'd'],
    ]),
  ]
  expect(pickTable({ blocks })).toBe(2)
  expect(pickTable({ blocks: [table([['a', 'b']]), table([['a'], ['b']])] })).toBe(-1)
})
it('renders one section per sample, sparsest first, with tabs shown as arrows', () => {
  const sample = (file: string, values: number, separators: number) => ({
    file,
    title: 'S',
    rows: 2,
    columns: 2,
    values,
    separators,
    texts: { tab: 'a\tb\nc\td', pipe: 'a | b\nc | d', csv: 'a,b\nc,d' },
  })
  const md = render([sample('dense.xlsx', 4, 2), sample('sparse.xlsx', 2, 4)], '2026-12-20')
  expect(
    md.startsWith('# Table text: tab, pipe and csv on real files\n\nGenerated on 2026-12-20 from 2 samples.\n'),
  ).toBe(true)
  expect(md).toContain('## 1. sparse.xlsx — S (2 rows × 2 columns; 2 values, 4 separators, 2.00 per value)')
  expect(md).toContain('## 2. dense.xlsx — S (2 rows × 2 columns; 4 values, 2 separators, 0.50 per value)')
  expect(md).toContain('| tab | 7 |\n| pipe | 11 |\n| csv | 7 |')
  expect(md).toContain('### tab (each tab shown as →)\n\n```text\na→b\nc→d\n```')
  expect(md).toContain('### pipe\n\n```text\na | b\nc | d\n```')
  expect(md).toContain('### csv\n\n```text\na,b\nc,d\n```')
})
it('keeps the first MAX_LINES lines of a text, without the line break after the last', () => {
  const lines = Array.from({ length: MAX_LINES + 1 }, (_, i) => `line ${i + 1}`)
  const kept = lines.slice(0, MAX_LINES).join('\n')
  expect(MAX_LINES).toBe(12)
  expect(head(lines.join('\n'))).toBe(kept)
  expect(head(`${kept}\n`)).toBe(kept)
  expect(head(kept)).toBe(kept)
  expect(head('a\n\nb')).toBe('a\n\nb')
  expect(head('')).toBe('')
})
it('fences a text in more backticks than it holds, and puts a table without a value last, at 0.00 per value', () => {
  const texts = { tab: 'x\t``` y', pipe: 'x | ``` y', csv: 'x,``` y' }
  const sample = (file: string, values: number, separators: number) => ({
    file,
    title: 'table',
    rows: 2,
    columns: 2,
    values,
    separators,
    texts,
  })
  const md = render([sample('empty.docx', 0, 0), sample('full.docx', 4, 2)], '2026-12-20')
  expect(md).toContain('## 1. full.docx — table (2 rows × 2 columns; 4 values, 2 separators, 0.50 per value)')
  expect(md).toContain('## 2. empty.docx — table (2 rows × 2 columns; 0 values, 0 separators, 0.00 per value)')
  expect(md).toContain('### tab (each tab shown as →)\n\n````text\nx→``` y\n````\n')
  expect(md).toContain('### csv\n\n````text\nx,``` y\n````\n')
})
