import { DocError } from '../../../src/api/errors.ts'
import { resolveOptions } from '../../../src/api/options.ts'
import type { ExtractOptions, TableBlock } from '../../../src/api/types.ts'
import { EXTRACTOR_VERSION } from '../../../src/api/version.ts'
import { createProbe, ResultBuilder, StopReading } from '../../../src/core/result.ts'
import { tt } from '../../helpers/common.ts'

// Invisible characters are named, as the formatter would write their escapes literally.
const ZWSP = String.fromCharCode(0x200b)
const NBSP = String.fromCharCode(0xa0)

const src = { format: 'pptx' as const, slide: 1, hidden: false, part: 'slide' as const }
const builder = (o = {}) => new ResultBuilder('pptx', resolveOptions(o))
it('finish puts inputFormat right after format, and leaves it out when absent', () => {
  const opts = resolveOptions({})
  expect(Object.keys(new ResultBuilder('xlsx', opts).finish({}, undefined, 'xlsb')).slice(0, 3)).toEqual([
    'status',
    'format',
    'inputFormat',
  ])
  expect('inputFormat' in new ResultBuilder('xlsx', opts).finish({})).toBe(false)
})

it('joins blocks, skips empty text, computes status and stats', () => {
  const b = builder()
  expect(b.add({ kind: 'heading', level: 1, text: ' Title ', path: [], source: src })).toBe('added')
  expect(b.add({ kind: 'paragraph', text: `  ${ZWSP} `, path: ['Title'], source: src })).toBe('empty')
  b.addTable({
    rows: [
      ['a', 'b'],
      ['c', null],
    ],
    path: ['Title'],
    source: src,
  })
  b.countUnit()
  const r = b.finish({})
  expect(r.text).toBe(tt('Title\n\na | b\nc'))
  expect([r.status, r.stats]).toEqual(['ok', { blocks: 2, chars: 12, slides: 1 }])
  expect(r.hidden).toEqual({
    found: false,
    included: false,
    complete: true,
    slides: 0,
    sheets: 0,
    rows: 0,
    columns: 0,
    shapes: 0,
    paragraphs: 0,
  })
})
it('truncates at maxOutputChars counting separators; text never exceeds the limit', () => {
  const b = builder({ limits: { maxOutputChars: 12 } })
  expect(b.add({ kind: 'paragraph', text: 'hello', path: [], source: src })).toBe('added')
  expect(b.add({ kind: 'paragraph', text: 'world!', path: [], source: src })).toBe('stopped')
  expect(b.add({ kind: 'paragraph', text: 'x', path: [], source: src })).toBe('stopped')
  const r = b.finish({})
  expect([r.text, r.status, b.stopped, r.hidden.complete]).toEqual(['hello', 'partial', true, false])
  expect(r.warnings).toEqual([{ code: 'OUTPUT_TRUNCATED', message: expect.any(String), limit: 'maxOutputChars' }])
})
it('cuts tables at a row boundary by maxCells area and drops 0-row tables', () => {
  const b = builder({ limits: { maxCells: 5 } })
  b.addTable({
    rows: [
      ['1', '2'],
      ['3', '4'],
      ['5', '6'],
    ],
    path: [],
    source: src,
  })
  expect((b.finish({}).blocks[0] as TableBlock).rows).toEqual([
    ['1', '2'],
    ['3', '4'],
  ])
  const c = builder({ limits: { maxCells: 1 } })
  c.addTable({ rows: [['1', '2']], path: [], source: src })
  expect(c.finish({}).blocks).toEqual([])
})
it('throws LIMIT_EXCEEDED in error mode', () => {
  const b = builder({ limits: { maxBlocks: 1 }, onOutputLimit: 'error' })
  b.add({ kind: 'paragraph', text: 'a', path: [], source: src })
  expect(() => b.add({ kind: 'paragraph', text: 'b', path: [], source: src })).toThrow(
    expect.objectContaining({ code: 'LIMIT_EXCEEDED', limit: 'maxBlocks' }),
  )
})
it('partial wins over empty; warnings dedupe with counts', () => {
  const b = builder()
  b.skipPart('ppt/slides/slide2.xml', 'Malformed XML')
  b.warnUnsupported('ppt/slides/slide1.xml', 'chart')
  b.warnUnsupported('ppt/slides/slide1.xml', 'chart')
  const r = b.finish({})
  expect(r.status).toBe('partial')
  expect(r.warnings.find((w) => w.kind === 'chart')?.count).toBe(2)
})
it('exposes the resolved output limits', () => {
  expect(builder({ limits: { maxOutputChars: 7, maxCells: 3 } }).limits).toMatchObject({
    maxOutputChars: 7,
    maxCells: 3,
  })
})
it('caps path elements at 200 chars', () => {
  const b = builder()
  b.add({ kind: 'paragraph', text: 'x', path: ['y'.repeat(300)], source: src })
  expect(b.finish({}).blocks[0]?.path[0]).toHaveLength(200)
})
const p = (text: string) => ({ kind: 'paragraph' as const, text, path: [], source: src })
it('CONTENT_SKIPPED is one warning per (part, kind) with a summed count, and makes the result partial', () => {
  const b = builder()
  b.add(p('x'))
  b.warnSkipped('xl/worksheets/sheet1.xml', 'cell-order', 2)
  b.warnSkipped('xl/worksheets/SHEET1.xml', 'cell-order')
  b.warnSkipped('xl/worksheets/sheet1.xml', 'shared-string', 4)
  b.warnSkipped(undefined, 'field', 7)
  const r = b.finish({})
  expect(r.status).toBe('partial')
  expect(r.warnings).toEqual([
    {
      code: 'CONTENT_SKIPPED',
      message: 'Cells that are out of row or column order are left out',
      part: 'xl/worksheets/sheet1.xml',
      kind: 'cell-order',
      count: 3,
    },
    {
      code: 'CONTENT_SKIPPED',
      message: 'Cells that name a shared string the workbook does not have are left empty',
      part: 'xl/worksheets/sheet1.xml',
      kind: 'shared-string',
      count: 4,
    },
    {
      code: 'CONTENT_SKIPPED',
      message:
        'Text of fields is left out: the text after a field that never ends, or the display text of a MACROBUTTON field past the first 255 characters of its instruction',
      kind: 'field',
      count: 7,
    },
  ])
  expect('part' in (r.warnings[2] as object)).toBe(false)
})
it('UNSUPPORTED_ENCODING is one warning per part, the first, and makes the result partial', () => {
  const b = builder()
  b.add(p('x'))
  b.warnEncoding('word/document.xml', undefined, 3)
  b.warnEncoding('WORD/document.xml', undefined, 9)
  b.warnEncoding('word/header1.xml', 'x-mac-turkish', 0)
  const r = b.finish({})
  expect(r.status).toBe('partial')
  expect(r.warnings).toEqual([
    {
      code: 'UNSUPPORTED_ENCODING',
      message: 'The part holds bytes that are not valid in its encoding; each was replaced with U+FFFD',
      part: 'word/document.xml',
      count: 3,
    },
    {
      code: 'UNSUPPORTED_ENCODING',
      message: 'The part declares the encoding "x-mac-turkish", which this runtime cannot decode; it was read as UTF-8',
      part: 'word/header1.xml',
      count: 0,
    },
  ])
})
it('no text but content that is not extracted is partial, not empty; with text it stays ok', () => {
  const only = builder()
  only.warnUnsupported('word/document.xml', 'altchunk')
  expect(only.finish({})).toMatchObject({ status: 'partial', text: '', blocks: [] })
  const withText = builder()
  withText.add(p('x'))
  withText.warnUnsupported('word/document.xml', 'chart')
  expect(withText.finish({}).status).toBe('ok')
  // Review Focus 5: formulas saved without their result (openpyxl, ExcelJS) lose nothing the file has.
  const formulas = new ResultBuilder('xlsx', resolveOptions({}))
  formulas.warnFormulaResultMissing('xl/worksheets/sheet1.xml', 3)
  expect(formulas.finish({}).status).toBe('empty')
  expect(builder().finish({}).status).toBe('empty')
})
it('rollback keeps CONTENT_SKIPPED and UNSUPPORTED_ENCODING warnings and the partial status', () => {
  const b = builder()
  const m = b.mark()
  b.add(p('x'))
  b.warnSkipped('word/document.xml', 'field', 5)
  b.warnEncoding('word/document.xml', undefined, 1)
  b.rollback(m)
  const r = b.finish({})
  expect([r.status, r.blocks, r.warnings.map((w) => w.code)]).toEqual([
    'partial',
    [],
    ['CONTENT_SKIPPED', 'UNSUPPORTED_ENCODING'],
  ])
})
it('mark/rollback restores blocks, budget and hidden counts; setPathSince patches non-headings', () => {
  const b = builder({ limits: { maxBlocks: 3 } })
  b.add(p('a'))
  const m = b.mark()
  b.add(p('b'))
  b.countHidden('shapes')
  expect(b.hasBlocksSince(m)).toBe(true)
  b.rollback(m)
  expect(b.hasBlocksSince(m)).toBe(false)
  b.add({ kind: 'heading', level: 1, text: 'T', path: [], source: src })
  b.add(p('c'))
  b.setPathSince(m, ['T'])
  const r = b.finish({})
  expect(r.blocks.map((x) => [x.text, x.path])).toEqual([
    ['a', []],
    ['T', []],
    ['c', ['T']],
  ])
  expect([r.status, r.hidden.shapes]).toEqual(['ok', 0]) // the rolled-back block gave its budget back: 3 blocks fit
})
it('placeholders keep order and are charged only when filled', () => {
  const b = builder({ limits: { maxBlocks: 3 } })
  b.add(p('title'))
  const s = b.placeholder()
  b.add(p('after'))
  b.placeholder() // this second slot is never filled
  // s1 fits; s2 hits maxBlocks, so the entries after the slot go, last first: the empty slot, then 'after'.
  expect(b.fill(s, [p('s1'), p('s2')])).toBe('stopped')
  const r = b.finish({})
  expect([r.text, r.status]).toEqual(['title\n\ns1\n\ns2', 'partial'])
})
it('pptx stats always carry slides', () =>
  expect(builder().finish({}).stats).toEqual({ blocks: 0, chars: 0, slides: 0 }))
it('createProbe stops at the first block with text and stores nothing', () => {
  const pr = createProbe()
  expect(pr.add(p(' '))).toBe('empty')
  expect(pr.found).toBe(false)
  expect(pr.add(p('x'))).toBe('stopped')
  expect(pr.found).toBe(true)
})

// ── Beyond the brief's tests: the remaining rules of Task 12 ──

it('builds fresh blocks with fixed keys and normalized text', () => {
  const b = builder()
  const input = {
    kind: 'list-item' as const,
    level: 2,
    ordered: true,
    text: ` one${NBSP} two `,
    path: ['P'],
    source: src,
  }
  b.add(input)
  const [block] = b.finish({}).blocks
  expect(block).toEqual({ kind: 'list-item', level: 2, ordered: true, text: 'one two', path: ['P'], source: src })
  expect(block).not.toBe(input)
  expect(block?.path).not.toBe(input.path)
})

it('table text drops outer empty rows (rows keep them); display is used when given', () => {
  const b = builder()
  b.addTable({
    rows: [
      ['', null],
      [' a\nb ', 'c'],
      ['', ''],
      ['d', null],
      [null, ''],
    ],
    path: [],
    source: src,
  })
  b.addTable({ rows: [[0.1, true]], display: [['10%', 'TRUE']], path: [], source: src })
  const r = b.finish({})
  expect(r.blocks.map((x) => x.text)).toEqual([tt('a b | c\n\nd'), tt('10% | TRUE')])
  expect((r.blocks[0] as TableBlock).rows).toEqual([
    ['', null],
    ['a\nb', 'c'],
    ['', ''],
    ['d', null],
    [null, ''],
  ])
  expect((r.blocks[1] as TableBlock).rows).toEqual([[0.1, true]])
})

it('does not add a table whose cells are all empty or null', () => {
  const b = builder()
  expect(
    b.addTable({
      rows: [
        [' ', null],
        [ZWSP, ''],
      ],
      path: [],
      source: src,
    }),
  ).toBe('empty')
  expect(b.addTable({ rows: [], path: [], source: src })).toBe('empty')
  expect(b.finish({})).toMatchObject({ status: 'empty', blocks: [], text: '' })
})

it('cuts a table by maxOutputChars at a row boundary, keeping its row arrays in step', () => {
  const b = builder({ limits: { maxOutputChars: 17 } })
  b.add(p('ab')) // 2 chars, then the table pays 2 for the separator
  const res = b.addTable({
    rows: [
      ['r1', 'x'],
      ['r2', 'y'],
      ['r3', 'z'],
    ],
    path: [],
    source: src,
    rowNumbers: [4, 7, 9],
    columnNumbers: [1, 3],
    hiddenRows: [7, 9],
    hiddenColumns: [3],
  })
  expect(res).toBe('stopped')
  const r = b.finish({})
  expect(r.text).toBe('ab\n\nr1\tx\nr2\ty') // 13 chars; a third row would need 5 more
  expect(r.text.length).toBeLessThanOrEqual(17)
  expect(r.blocks[1]).toEqual({
    kind: 'table',
    text: 'r1\tx\nr2\ty',
    path: [],
    source: src,
    rows: [
      ['r1', 'x'],
      ['r2', 'y'],
    ],
    rowNumbers: [4, 7],
    columnNumbers: [1, 3],
    hiddenRows: [7],
    hiddenColumns: [3],
  })
  expect(r.warnings).toEqual([{ code: 'OUTPUT_TRUNCATED', message: expect.any(String), limit: 'maxOutputChars' }])
})

it('drops a cut table whose fitting rows are all empty', () => {
  const b = builder({ limits: { maxCells: 2 } })
  expect(
    b.addTable({
      rows: [
        ['', null],
        ['a', 'b'],
      ],
      path: [],
      source: src,
    }),
  ).toBe('stopped')
  expect(b.finish({})).toMatchObject({ status: 'partial', blocks: [], text: '' })
})

it('a table needs a free block: maxBlocks cuts it to 0 rows', () => {
  const b = builder({ limits: { maxBlocks: 1 } })
  b.add(p('a'))
  expect(b.addTable({ rows: [['x']], path: [], source: src })).toBe('stopped')
  const r = b.finish({})
  expect([r.text, r.warnings[0]?.limit]).toEqual(['a', 'maxBlocks'])
})

it('in error mode a table that does not fit throws and adds nothing', () => {
  const b = builder({ limits: { maxCells: 3 }, onOutputLimit: 'error' })
  let err: unknown
  try {
    b.addTable({
      rows: [
        ['1', '2'],
        ['3', '4'],
      ],
      path: [],
      source: src,
    })
  } catch (e) {
    err = e
  }
  expect(err).toBeInstanceOf(DocError)
  expect(err).toMatchObject({ code: 'LIMIT_EXCEEDED', limit: 'maxCells', message: expect.stringContaining('maxCells') })
  expect([b.stopped, b.finish({}).blocks]).toEqual([false, []])
})

it('accepts a block that reaches a limit exactly', () => {
  const b = builder({ limits: { maxOutputChars: 7, maxBlocks: 2, maxCells: 2 } })
  expect(b.add(p('abc'))).toBe('added')
  expect(b.addTable({ rows: [['d', 'e']], path: [], source: src })).toBe('stopped') // 3 + 2 + 'd\te' = 8 > 7
  const c = builder({ limits: { maxOutputChars: 8, maxBlocks: 2, maxCells: 2 } })
  c.add(p('abc'))
  expect(c.addTable({ rows: [['d', 'e']], path: [], source: src })).toBe('added')
  expect(c.finish({})).toMatchObject({ status: 'ok', text: 'abc\n\nd\te', stats: { chars: 8 } })
})

it('once stopped, every add, addTable and fill returns stopped, even without text', () => {
  const b = builder({ limits: { maxBlocks: 0 } })
  const s = b.placeholder()
  expect(b.add(p('a'))).toBe('stopped')
  expect(b.add(p(' '))).toBe('stopped')
  expect(b.addTable({ rows: [[null]], path: [], source: src })).toBe('stopped')
  expect(b.fill(s, [])).toBe('stopped')
  const r = b.finish({})
  expect([r.status, r.warnings.length, r.warnings[0]?.limit]).toEqual(['partial', 1, 'maxBlocks'])
})

it('fill returns empty when no block has text and added when one does; unfilled slots leave no trace', () => {
  const b = builder()
  const s1 = b.placeholder()
  const s2 = b.placeholder()
  b.placeholder()
  expect(b.fill(s1, [p(' '), p(ZWSP)])).toBe('empty')
  expect(b.fill(s2, [p(' '), p('x')])).toBe('added')
  expect(b.finish({})).toMatchObject({ status: 'ok', text: 'x', stats: { blocks: 1, chars: 1 } })
})

it('blocks placed by fill count for hasBlocksSince and setPathSince; empty and unfilled slots do not', () => {
  const b = builder()
  const m = b.mark()
  const s = b.placeholder()
  const t = b.placeholder()
  b.placeholder()
  expect(b.fill(t, [p(' ')])).toBe('empty')
  expect(b.hasBlocksSince(m)).toBe(false)
  b.fill(s, [{ kind: 'heading', level: 1, text: 'H', path: [], source: src }, p('q')])
  expect(b.hasBlocksSince(m)).toBe(true)
  b.setPathSince(m, ['H'])
  expect(b.finish({}).blocks.map((x) => [x.text, x.path])).toEqual([
    ['H', []],
    ['q', ['H']],
  ])
})

it('rollback removes slots reserved after the mark; a slot fills once and only while it is in the output', () => {
  const b = builder()
  const m = b.mark()
  const s = b.placeholder()
  b.rollback(m)
  expect(() => b.fill(s, [p('x')])).toThrow(/placeholder/i)
  const t = b.placeholder()
  b.fill(t, [p('y')])
  expect(() => b.fill(t, [p('z')])).toThrow(/once/)
  expect(() => b.fill(createProbe().placeholder(), [p('w')])).toThrow(/placeholder/i)
  expect(b.finish({}).text).toBe('y')
})

it('rollback restores the character and cell budget too', () => {
  const b = builder({ limits: { maxOutputChars: 5, maxCells: 1 } })
  const m = b.mark()
  b.addTable({ rows: [['abcd']], path: [], source: src })
  b.rollback(m)
  expect(b.add(p('fghij'))).toBe('added')
  b.rollback(m)
  expect(b.addTable({ rows: [['k']], path: [], source: src })).toBe('added')
  expect(b.finish({})).toMatchObject({ status: 'ok', text: 'k' })
})

it('caps path elements without splitting a surrogate pair', () => {
  const b = builder()
  const long = `${'a'.repeat(198)}😀${'b'.repeat(10)}` // the pair sits at indexes 198 and 199
  b.add({ kind: 'paragraph', text: 'x', path: ['short', long, 'c'.repeat(200)], source: src })
  const m = b.mark()
  b.add(p('y'))
  b.setPathSince(m, ['d'.repeat(201)])
  const [x, y] = b.finish({}).blocks
  expect(x?.path).toEqual(['short', `${'a'.repeat(198)}…`, 'c'.repeat(200)])
  expect(y?.path).toEqual([`${'d'.repeat(199)}…`])
})

it('skipPart gives one PART_SKIPPED per part, naming the reason, without count', () => {
  const b = builder()
  b.skipPart('ppt/slides/slide2.xml', 'Malformed XML')
  b.skipPart('PPT/Slides/Slide2.XML', 'another reason')
  b.skipPart('ppt/slides/slide3.xml', 'Truncated data')
  const r = b.finish({})
  expect(r.warnings).toEqual([
    { code: 'PART_SKIPPED', message: expect.stringContaining('Malformed XML'), part: 'ppt/slides/slide2.xml' },
    { code: 'PART_SKIPPED', message: expect.stringContaining('Truncated data'), part: 'ppt/slides/slide3.xml' },
  ])
})

it('UNSUPPORTED_CONTENT is one warning per (part, kind) with a summed count, and never makes the result partial', () => {
  const b = builder()
  b.add(p('x'))
  b.warnUnsupported('ppt/slides/slide1.xml', 'chart')
  b.warnUnsupported('ppt/slides/slide1.xml', 'ole', 3)
  b.warnUnsupported('ppt/slides/SLIDE1.xml', 'chart', 2)
  b.warnUnsupported('ppt/slides/slide2.xml', 'chart')
  const r = b.finish({})
  expect(r.status).toBe('ok')
  expect(r.warnings).toEqual([
    {
      code: 'UNSUPPORTED_CONTENT',
      message: expect.any(String),
      part: 'ppt/slides/slide1.xml',
      kind: 'chart',
      count: 3,
    },
    { code: 'UNSUPPORTED_CONTENT', message: expect.any(String), part: 'ppt/slides/slide1.xml', kind: 'ole', count: 3 },
    {
      code: 'UNSUPPORTED_CONTENT',
      message: expect.any(String),
      part: 'ppt/slides/slide2.xml',
      kind: 'chart',
      count: 1,
    },
  ])
})

it('summarizes hidden counts, stats per format, version and conversion', () => {
  const opts = (o: ExtractOptions) => resolveOptions(o)
  const pptx = new ResultBuilder('pptx', opts({ include: { hidden: true } }))
  pptx.countHidden('slides')
  pptx.countHidden('paragraphs', 4)
  pptx.countUnit()
  pptx.countUnit()
  const r = pptx.finish({ title: 'T' }, { from: 'ppt', to: 'pptx' })
  expect(r).toMatchObject({
    format: 'pptx',
    metadata: { title: 'T' },
    version: EXTRACTOR_VERSION,
    conversion: { from: 'ppt', to: 'pptx' },
    stats: { blocks: 0, chars: 0, slides: 2 },
    hidden: { found: true, included: true, complete: true, slides: 1, paragraphs: 4, shapes: 0 },
  })
  const xlsx = new ResultBuilder('xlsx', opts({}))
  xlsx.countUnit()
  const x = xlsx.finish({})
  expect(x.stats).toEqual({ blocks: 0, chars: 0, sheets: 1 })
  expect('conversion' in x).toBe(false)
  expect(new ResultBuilder('docx', opts({})).finish({}).stats).toEqual({ blocks: 0, chars: 0 })
})

it('exposes the options it writes by', () => {
  const c = new AbortController()
  const b = new ResultBuilder('pptx', resolveOptions({ signal: c.signal, include: { hidden: true } }))
  expect([b.signal, b.includeHidden, b.stopped]).toEqual([c.signal, true, false])
  expect(builder().signal).toBeUndefined()
  expect(builder().includeHidden).toBe(false)
})

it('StopReading is an Error, not a DocError', () => {
  const e = new StopReading()
  expect(e).toBeInstanceOf(Error)
  expect(e).not.toBeInstanceOf(DocError)
  expect(e.name).toBe('StopReading')
})

it('the probe sees tables and filled slots, says includeHidden, and ignores warnings and hidden counts', () => {
  const pr = createProbe()
  expect(pr.includeHidden).toBe(true)
  pr.warnUnsupported('ppt/slides/slide1.xml', 'chart')
  pr.countHidden('shapes')
  expect(pr.addTable({ rows: [[null, ' ']], path: [], source: src })).toBe('empty')
  const s = pr.placeholder()
  expect(pr.fill(s, [p(ZWSP)])).toBe('empty')
  expect(pr.found).toBe(false)
  expect(pr.addTable({ rows: [[null, 'v']], path: [], source: src })).toBe('stopped')
  expect(pr.found).toBe(true)
  expect(pr.add(p(' '))).toBe('stopped') // stays stopped
  const q = createProbe()
  expect(q.fill(q.placeholder(), [p(''), p('z')])).toBe('stopped')
  expect(q.found).toBe(true)
  const n = createProbe()
  expect(n.addTable({ rows: [[0]], path: [], source: src })).toBe('stopped') // a number is content
})

// ── Controller rulings: invariant checks, copies in finish, rollback with warnings and stops ──

it('rollback throws on a stale mark (LIFO order) or a mark of another builder', () => {
  const b = builder()
  const m1 = b.mark()
  b.add(p('a'))
  const m2 = b.mark()
  b.add(p('b'))
  b.rollback(m1)
  expect(() => b.rollback(m2)).toThrow(/stale/) // the entries are shorter than m2 saw
  b.add(p('ccc'))
  b.add(p('d'))
  expect(() => b.rollback(m2)).toThrow(/stale/) // as long again, but not the entries m2 saw
  b.rollback(m1) // m1 stays valid, and can be rolled back to again
  b.rollback(m1)
  const m3 = b.mark()
  b.add(p('e'))
  b.rollback(m3) // a mark taken after the rollback is valid
  expect(() => builder().rollback(m3)).toThrow(/another builder/)
  const h = builder()
  const n1 = h.mark()
  h.countHidden('shapes')
  const n2 = h.mark() // the same entries as n1: only the order shows it is stale
  h.rollback(n1)
  expect(() => h.rollback(n2)).toThrow(/stale/)
  expect([b.finish({}).text, h.finish({}).hidden.shapes]).toEqual(['', 0])
})

it('filling a placeholder reserved before a mark, then rolling back to it, throws at the latest in finish', () => {
  const b = builder({ limits: { maxOutputChars: 8 } })
  b.add(p('head'))
  const s = b.placeholder()
  const m = b.mark()
  expect(b.fill(s, [p('xy')])).toBe('added') // 4 + 2 + 2 = 8: the budget is full
  let err: unknown
  try {
    b.rollback(m) // would give back the budget of 'xy' while the slot keeps it
    b.finish({})
  } catch (e) {
    err = e
  }
  expect(err).toBeInstanceOf(Error)
  expect(err).not.toBeInstanceOf(DocError)
  expect((err as Error).message).toMatch(/placeholder reserved before this mark|out of step/)
})

it('a placeholder reserved before a mark may be filled when that mark is not rolled back', () => {
  const b = builder()
  const s = b.placeholder()
  const u = b.placeholder()
  b.fill(u, [p('u')]) // filled before the mark: the mark's rollback keeps it
  const m = b.mark() // like readSecondary's mark around a part that was read without error
  b.add(p('y'))
  expect(b.fill(s, [p('x')])).toBe('added')
  expect(b.hasBlocksSince(m)).toBe(true)
  const k = b.mark()
  b.add(p('z'))
  b.rollback(k)
  expect(b.finish({}).text).toBe('x\n\nu\n\ny')
})

it('finish returns a result that later calls on the builder do not change', () => {
  const b = builder()
  b.add(p('a'))
  const m = b.mark()
  b.add(p('b'))
  b.warnUnsupported('ppt/slides/slide1.xml', 'chart')
  const r = b.finish({})
  b.warnUnsupported('ppt/slides/slide1.xml', 'chart', 5) // sums into the builder's own warning
  b.warnUnsupported('ppt/slides/slide1.xml', 'ole')
  b.skipPart('ppt/slides/slide2.xml', 'Malformed XML')
  b.setPathSince(m, ['T'])
  b.countHidden('shapes')
  b.add(p('c'))
  expect(r.warnings).toEqual([
    {
      code: 'UNSUPPORTED_CONTENT',
      message: expect.any(String),
      part: 'ppt/slides/slide1.xml',
      kind: 'chart',
      count: 1,
    },
  ])
  expect(r.blocks.map((x) => [x.text, x.path])).toEqual([
    ['a', []],
    ['b', []],
  ])
  expect([r.text, r.status, r.stats.blocks, r.hidden.shapes]).toEqual(['a\n\nb', 'ok', 2, 0])
  const again = b.finish({}) // the builder itself moved on
  expect(again.warnings.map((w) => w.count)).toEqual([6, 1, undefined])
  expect(again.blocks.map((x) => x.path)).toEqual([[], ['T'], []])
})

it('rollback after a stop keeps the stop, its OUTPUT_TRUNCATED warning and partial', () => {
  const b = builder({ limits: { maxBlocks: 1 } })
  const m = b.mark()
  b.add(p('a'))
  expect(b.add(p('b'))).toBe('stopped')
  b.rollback(m)
  expect(b.stopped).toBe(true)
  expect(b.add(p('c'))).toBe('stopped')
  const r = b.finish({})
  expect(r).toMatchObject({ status: 'partial', text: '', blocks: [], hidden: { complete: false } })
  expect(r.warnings).toEqual([{ code: 'OUTPUT_TRUNCATED', message: expect.any(String), limit: 'maxBlocks' }])
})

it('rollback keeps UNSUPPORTED_CONTENT and PART_SKIPPED warnings', () => {
  const b = builder()
  b.add(p('a'))
  const m = b.mark()
  b.add(p('b'))
  b.warnUnsupported('ppt/slides/slide1.xml', 'chart', 2)
  b.skipPart('ppt/slides/slide2.xml', 'Malformed XML')
  b.rollback(m)
  b.warnUnsupported('ppt/slides/slide1.xml', 'chart') // still one warning, whose count keeps summing
  const r = b.finish({})
  expect(r).toMatchObject({ status: 'partial', text: 'a' })
  expect(r.warnings).toEqual([
    {
      code: 'UNSUPPORTED_CONTENT',
      message: expect.any(String),
      part: 'ppt/slides/slide1.xml',
      kind: 'chart',
      count: 3,
    },
    { code: 'PART_SKIPPED', message: expect.stringContaining('Malformed XML'), part: 'ppt/slides/slide2.xml' },
  ])
})

it('fill into an earlier slot is charged to maxOutputChars exactly; what follows the slot makes room', () => {
  // 'title' + '\n\n' + 'after' = 12 characters; the slot's 'xy' then costs 2 + 2 more, 'z' 2 + 1 more.
  const b = builder({ limits: { maxOutputChars: 16 } })
  b.add(p('title'))
  const s = b.placeholder()
  b.add(p('after'))
  // 'xy' reaches 16 exactly; 'z' would make 19, so 'after' (5 + its separator) is evicted: 9 + 3 = 12.
  expect(b.fill(s, [p('xy'), p('z')])).toBe('stopped')
  const r = b.finish({})
  expect([r.text, r.text.length, r.stats.chars, r.status]).toEqual(['title\n\nxy\n\nz', 12, 12, 'partial'])
  expect(r.warnings).toEqual([{ code: 'OUTPUT_TRUNCATED', message: expect.any(String), limit: 'maxOutputChars' }])
  const c = builder({ limits: { maxOutputChars: 15 } })
  c.add(p('title'))
  const t = c.placeholder()
  c.add(p('after'))
  expect(c.fill(t, [p('xy')])).toBe('stopped') // 16 > 15: 'after' goes
  expect(c.finish({}).text).toBe('title\n\nxy')
})

/** The output counters of `b`, read from a fresh mark (white box: a mark captures them). */
function counters(b: ResultBuilder): { blocks: number; chars: number; cells: number } {
  const { blocks, chars, cells } = b.mark() as unknown as { blocks: number; chars: number; cells: number }
  return { blocks, chars, cells }
}

it('fill evicts the entries after its slot, last first, and refunds exactly what they were charged', () => {
  const b = builder({ limits: { maxBlocks: 5 } })
  b.add(p('a'))
  const s = b.placeholder()
  b.add(p('x'))
  const t = b.placeholder()
  b.addTable({ rows: [['y', 'w']], path: [], source: src }) // 2 cells
  expect(b.fill(t, [p('t1')])).toBe('added')
  b.add(p('z')) // a, x, t1, table, z: 5 blocks, full
  // s1 evicts z, s2 the table: the longest prefix in output order that fits.
  expect(b.fill(s, [p('s1'), p('s2')])).toBe('stopped')
  const ref = builder({ limits: { maxBlocks: 5 } })
  for (const text of ['a', 's1', 's2', 'x', 't1']) ref.add(p(text))
  expect(counters(b)).toEqual(counters(ref))
  expect(counters(b)).toEqual({ blocks: 5, chars: 16, cells: 0 })
  const r = b.finish({})
  expect([r.text, r.status, r.stats, b.stopped]).toEqual([
    'a\n\ns1\n\ns2\n\nx\n\nt1',
    'partial',
    { blocks: 5, chars: 16, slides: 0 },
    true,
  ])
  expect(r.warnings).toEqual([{ code: 'OUTPUT_TRUNCATED', message: expect.any(String), limit: 'maxBlocks' }])

  // maxOutputChars: the placed blocks of a filled slot go one by one, last first; the cut table refunds its cells.
  const c = builder({ limits: { maxOutputChars: 20, maxCells: 3 } })
  const u = c.placeholder()
  c.add(p('aaaa')) // 4
  const v = c.placeholder()
  expect(c.fill(v, [p('b'), p('c')])).toBe('added') // 4 + 3 + 3 = 10
  expect(c.addTable({ rows: [['d'], ['e'], ['f'], ['g']], path: [], source: src })).toBe('stopped') // 3 rows of 4
  expect(counters(c)).toEqual({ blocks: 4, chars: 17, cells: 3 }) // 10 + 2 + 'd\ne\nf'
  expect(c.fill(u, [p('xxxxxxxxx')])).toBe('stopped') // 9: the table (-7) and 'c' (-3) go: 7 + 11 = 18
  const ref2 = builder({ limits: { maxOutputChars: 20, maxCells: 3 } })
  for (const text of ['xxxxxxxxx', 'aaaa', 'b']) ref2.add(p(text))
  expect(counters(c)).toEqual(counters(ref2))
  const r2 = c.finish({})
  expect([r2.text, r2.stats.chars]).toEqual(['xxxxxxxxx\n\naaaa\n\nb', 18])
  expect(r2.warnings).toEqual([{ code: 'OUTPUT_TRUNCATED', message: expect.any(String), limit: 'maxOutputChars' }])
})

it('a fill truncates only with nothing left after its slot; a slot evicted or reserved after the stop fills as stopped', () => {
  const b = builder({ limits: { maxBlocks: 2 } })
  const s = b.placeholder()
  b.add(p('a'))
  const t = b.placeholder()
  b.add(p('b'))
  // s1 evicts 'b'; s2 evicts t (an unfilled slot frees nothing) and 'a'; s3 finds nothing after the slot and truncates.
  expect(b.fill(s, [p('s1'), p('s2'), p('s3')])).toBe('stopped')
  expect(b.fill(t, [p('x')])).toBe('stopped') // evicted: no throw, nothing placed
  expect(() => b.fill(t, [p('x')])).toThrow(/once/)
  const late = b.placeholder() // past the cut
  expect(b.fill(late, [p('y')])).toBe('stopped')
  // Even when its block would fit the budget left.
  const d = builder({ limits: { maxOutputChars: 5 } })
  d.add(p('a'))
  expect(d.add(p('long text'))).toBe('stopped')
  expect(d.fill(d.placeholder(), [p('z')])).toBe('stopped')
  expect(d.finish({}).text).toBe('a')
  expect(() => b.fill(createProbe().placeholder(), [p('w')])).toThrow(/placeholder/i)
  const r = b.finish({})
  expect([r.text, r.stats.blocks]).toEqual(['s1\n\ns2', 2])
  expect(r.warnings).toEqual([{ code: 'OUTPUT_TRUNCATED', message: expect.any(String), limit: 'maxBlocks' }])
  // A rolled-back slot still throws.
  const c = builder()
  const m = c.mark()
  const gone = c.placeholder()
  c.rollback(m)
  expect(() => c.fill(gone, [p('x')])).toThrow(/rolled back/)
})

it('one OUTPUT_TRUNCATED warning, naming the limit of the final (earliest) cut', () => {
  const b = builder({ limits: { maxBlocks: 3, maxOutputChars: 12 } })
  const s = b.placeholder()
  b.add(p('a'))
  expect(b.add(p('b'.repeat(20)))).toBe('stopped') // cut at maxOutputChars after 'a'
  // 'x' and 'y' fit before the cut; 'z' hits maxBlocks and evicts 'a': the cut moves before 'a'.
  expect(b.fill(s, [p('x'), p('y'), p('z')])).toBe('stopped')
  const r = b.finish({})
  expect([r.text, b.stopped, r.hidden.complete]).toEqual(['x\n\ny\n\nz', true, false])
  expect(r.warnings).toEqual([
    { code: 'OUTPUT_TRUNCATED', message: expect.stringContaining('maxBlocks'), limit: 'maxBlocks' },
  ])
  // A fill whose blocks fit before the cut leaves the cut, and its limit, as they were.
  const c = builder({ limits: { maxOutputChars: 12 } })
  const t = c.placeholder()
  c.add(p('a'))
  c.add(p('b'.repeat(20)))
  expect(c.fill(t, [p('x')])).toBe('stopped')
  const r2 = c.finish({})
  expect(r2.text).toBe('x\n\na')
  expect(r2.warnings).toEqual([{ code: 'OUTPUT_TRUNCATED', message: expect.any(String), limit: 'maxOutputChars' }])
})

it('in error mode a fill that does not fit throws LIMIT_EXCEEDED and evicts nothing', () => {
  const b = builder({ limits: { maxBlocks: 2 }, onOutputLimit: 'error' })
  const s = b.placeholder()
  b.add(p('a'))
  b.add(p('b'))
  expect(() => b.fill(s, [p('x')])).toThrow(expect.objectContaining({ code: 'LIMIT_EXCEEDED', limit: 'maxBlocks' }))
  expect([b.stopped, b.finish({}).text]).toEqual([false, 'a\n\nb'])
})

it('after an eviction, hasBlocksSince, setPathSince and rollback still see the output as it is', () => {
  const b = builder({ limits: { maxBlocks: 3 } })
  b.add(p('a'))
  const m = b.mark()
  const s = b.placeholder()
  b.add(p('x'))
  const t = b.placeholder()
  b.fill(t, [p('y')]) // a, x, y: full
  // s1 evicts y; s2 evicts the emptied slot t, then x.
  expect(b.fill(s, [p('s1'), p('s2')])).toBe('stopped')
  expect(b.hasBlocksSince(m)).toBe(true)
  b.setPathSince(m, ['T'])
  expect(b.finish({}).blocks.map((x) => [x.text, x.path])).toEqual([
    ['a', []],
    ['s1', ['T']],
    ['s2', ['T']],
  ])
  b.rollback(m) // the evicted filled slot no longer counts as a fill after the mark
  expect([b.hasBlocksSince(m), b.stopped, b.add(p('z'))]).toEqual([false, true, 'stopped'])
  expect(b.finish({})).toMatchObject({ text: 'a', stats: { blocks: 1, chars: 1 } })
  // A mark taken after the slot is filled across: its rollback still throws.
  const c = builder({ limits: { maxBlocks: 2 } })
  const u = c.placeholder()
  c.add(p('a'))
  const n = c.mark()
  c.add(p('b'))
  expect(c.fill(u, [p('x')])).toBe('stopped') // evicts 'b'
  expect(() => c.rollback(n)).toThrow(/placeholder reserved before this mark/)
})

it('stop cuts the output at a limit as an add that does not fit would; once stopped it changes nothing', () => {
  const b = builder({ limits: { maxBlocks: 5, maxCells: 7 } })
  b.add(p('a'))
  expect(b.stop('maxCells')).toBe('stopped')
  expect([b.stopped, b.add(p('b'))]).toEqual([true, 'stopped'])
  // A later stop, at another limit, keeps the first cut and its warning.
  expect(b.stop('maxOutputChars')).toBe('stopped')
  expect(b.finish({})).toMatchObject({
    status: 'partial',
    text: 'a',
    hidden: { complete: false },
    warnings: [
      {
        code: 'OUTPUT_TRUNCATED',
        message: 'The output was truncated at maxCells (7 table cells); the rest of the document was not read',
        limit: 'maxCells',
      },
    ],
  })
  const failing = builder({ limits: { maxBlocks: 3 }, onOutputLimit: 'error' })
  expect(() => failing.stop('maxBlocks')).toThrow(
    expect.objectContaining({
      code: 'LIMIT_EXCEEDED',
      limit: 'maxBlocks',
      message: 'The extracted output is larger than maxBlocks (3 blocks)',
    }),
  )
})

it('handOver gives the stored blocks themselves and ends the builder', () => {
  const b = builder()
  b.add(p('a'))
  const slot = b.placeholder()
  b.add(p('c'))
  b.fill(slot, [p('b')])
  const r = b.handOver({ title: 'T' }, undefined, 'pptx')
  expect([r.status, r.text, r.stats, r.metadata, r.inputFormat]).toEqual([
    'ok',
    'a\n\nb\n\nc',
    { blocks: 3, chars: 7, slides: 0 },
    { title: 'T' },
    'pptx',
  ])
  for (const call of [
    () => b.add(p('d')),
    () => b.finish({}),
    () => b.handOver({}),
    () => b.mark(),
    () => b.skipPart('x', 'y'),
  ])
    expect(call).toThrow('The result was handed over')
})
it('handOver and finish give equal results', () => {
  const make = () => {
    const b = builder({ limits: { maxBlocks: 2 } })
    b.add(p('a'))
    b.warnUnsupported('ppt/slides/slide1.xml', 'chart')
    b.skipPart('ppt/slides/slide2.xml', 'Malformed XML')
    b.add(p('b'))
    b.add(p('c'))
    return b
  }
  expect(make().handOver({})).toEqual(make().finish({}))
})
it('addTable takes the lines of the rows when the reader gives them', () => {
  const b = new ResultBuilder('xlsx', resolveOptions({}))
  const source = {
    format: 'xlsx',
    sheet: 'S',
    sheetNumber: 1,
    hidden: false,
    part: 'table',
    firstRow: 1,
    lastRow: 2,
    firstColumn: 1,
    lastColumn: 2,
  } as const
  b.addTable({
    rows: [
      [0.19, 'a'],
      [null, 'b'],
    ],
    lines: ['19% | a', ' | b'],
    path: [],
    source,
    rowNumbers: [1, 2],
    columnNumbers: [1, 2],
    rawStrings: true,
  })
  expect(b.finish({}).blocks[0]).toMatchObject({
    text: '19% | a\n | b',
    rows: [
      [0.19, 'a'],
      [null, 'b'],
    ],
  })
})

describe('maxRows', () => {
  const src = { format: 'docx', part: 'body' } as const
  const rows = (n: number, from: number) => Array.from({ length: n }, (_, i) => [`r${from + i}`])
  it('cuts the tables at a row, counting the rows of all of them, and names itself in the warning', () => {
    const b = new ResultBuilder('docx', resolveOptions({ limits: { maxRows: 3 } }))
    expect(b.addTable({ rows: rows(2, 1), path: [], source: src })).toBe('added')
    expect(b.addTable({ rows: rows(4, 3), path: [], source: src })).toBe('stopped')
    const r = b.finish({})
    expect(r.blocks.map((x) => x.text)).toEqual(['r1\nr2', 'r3'])
    expect([r.status, r.warnings]).toEqual([
      'partial',
      [
        {
          code: 'OUTPUT_TRUNCATED',
          message: 'The output was truncated at maxRows (3 table rows); the rest of the document was not read',
          limit: 'maxRows',
        },
      ],
    ])
  })
  it('with onOutputLimit error, maxRows fails with LIMIT_EXCEEDED', () => {
    const b = new ResultBuilder('docx', resolveOptions({ limits: { maxRows: 3 }, onOutputLimit: 'error' }))
    expect(() => b.addTable({ rows: rows(4, 1), path: [], source: src })).toThrow(
      expect.objectContaining({
        code: 'LIMIT_EXCEEDED',
        limit: 'maxRows',
        message: 'The extracted output is larger than maxRows (3 table rows)',
      }),
    )
  })
  it('a rollback gives the rows of the tables it removes back', () => {
    const b = new ResultBuilder('docx', resolveOptions({ limits: { maxRows: 3 } }))
    b.addTable({ rows: rows(2, 1), path: [], source: src })
    const m = b.mark()
    b.addTable({ rows: rows(1, 3), path: [], source: src })
    b.rollback(m)
    expect(b.addTable({ rows: rows(1, 9), path: [], source: src })).toBe('added')
    expect(b.finish({}).status).toBe('ok')
  })
  it('maxRows: Infinity is unlimited', () => {
    const b = new ResultBuilder('docx', resolveOptions({ limits: { maxRows: Infinity } }))
    expect(b.addTable({ rows: rows(1000, 1), path: [], source: src })).toBe('added')
  })
})

it('image warnings are held and given only when the result has no block', () => {
  const none = builder()
  none.warnUnsupported('ppt/slides/slide1.xml', 'image', 2)
  none.warnUnsupported('ppt/slides/slide1.xml', 'image')
  none.warnUnsupported('ppt/slides/slide2.xml', 'image')
  const r = none.finish({})
  expect([r.status, r.warnings]).toEqual([
    'partial',
    [
      {
        code: 'UNSUPPORTED_CONTENT',
        message: 'Images are not extracted',
        part: 'ppt/slides/slide1.xml',
        kind: 'image',
        count: 3,
      },
      {
        code: 'UNSUPPORTED_CONTENT',
        message: 'Images are not extracted',
        part: 'ppt/slides/slide2.xml',
        kind: 'image',
        count: 1,
      },
    ],
  ])
  const some = builder()
  some.add(p('x'))
  some.warnUnsupported('ppt/slides/slide1.xml', 'image')
  const s = some.finish({})
  expect([s.status, s.warnings]).toEqual(['ok', []])
})

it('UNSUPPORTED_CONTENT and FORMULA_RESULT_MISSING name a long part by its first 1,024 characters, as the others do', () => {
  const long = `word/${'a'.repeat(2000)}.xml`
  const b = new ResultBuilder('xlsx', resolveOptions({}))
  for (let i = 0; i < 3; i++) b.warnUnsupported(long, 'chart')
  b.warnUnsupported(long, 'image', 2)
  b.warnFormulaResultMissing(long, 4)
  const r = b.finish({})
  const clipped = `${long.slice(0, 1024)}…`
  expect(r.warnings.map((w) => [w.code, w.kind, w.part, w.count])).toEqual([
    ['UNSUPPORTED_CONTENT', 'chart', clipped, 3],
    ['FORMULA_RESULT_MISSING', undefined, clipped, 4],
    ['UNSUPPORTED_CONTENT', 'image', clipped, 2],
  ])
})

it('a table cell keeps its leading line breaks in rows; the text of the block does not', () => {
  const b = builder()
  b.addTable({
    rows: [
      ['\n a ', 'b\n'],
      ['\n\n', null],
    ],
    path: [],
    source: src,
  })
  const t = b.finish({}).blocks[0] as TableBlock
  expect([t.rows, t.text]).toEqual([
    [
      ['\na', 'b'],
      ['', null],
    ],
    tt('a | b'),
  ])
})

it('counts the line breaks a table keeps in rows beyond its text towards maxOutputChars, with every block after it', () => {
  // '\n\na' is 'a' in the text and two line breaks more in rows; 'b\n\n\nc' is 'b c' and two more: 5 and 4, 9 in all.
  const table = () => ({ rows: [['\n\na'], ['b\n\n\nc']], path: [], source: src })
  const at = (maxOutputChars: number) => builder({ limits: { maxOutputChars } })
  const fits = at(9)
  expect(fits.addTable(table())).toBe('added')
  expect(fits.finish({}).text).toBe('a\nb c')
  // One less: cut after the first row ('a' and its two line breaks), as a table too long by its text is.
  const cut = at(8)
  expect(cut.addTable(table())).toBe('stopped')
  const r = cut.finish({})
  expect([r.text, (r.blocks[0] as TableBlock).rows, r.warnings.map((w) => w.limit)]).toEqual([
    'a',
    [['\n\na']],
    ['maxOutputChars'],
  ])
  expect(() => builder({ limits: { maxOutputChars: 8 }, onOutputLimit: 'error' }).addTable(table())).toThrow(
    expect.objectContaining({ code: 'LIMIT_EXCEEDED', limit: 'maxOutputChars' }),
  )
  // The blocks after it count them too: 9, '\n\n' and 'z' fit 12, not 11.
  const after = (max: number) => {
    const b = at(max)
    b.addTable(table())
    return b.add(p('z'))
  }
  expect([after(12), after(11)]).toEqual(['added', 'stopped'])
  // A rollback and a fill's eviction give them back with the table.
  const back = at(9)
  const m = back.mark()
  back.addTable(table())
  back.rollback(m)
  expect(back.add(p('x'.repeat(9)))).toBe('added')
  const evicted = at(9)
  const slot = evicted.placeholder()
  evicted.addTable(table())
  expect(evicted.fill(slot, [p('x'.repeat(9))])).toBe('stopped')
  expect(evicted.finish({}).text).toBe('x'.repeat(9))
})
it('counts all that a raw table value holds past its line towards maxOutputChars: blanks and deleted characters too', () => {
  // 'a    b ' is 'a b' in the text and 4 characters more in rows; '\tc\u200b\u200bd\r\n' is 'cd' and 5 more: 15 in all.
  const rows = [['a    b '], ['\tc\u200b\u200bd\r\n']]
  const table = (rawStrings: boolean) => ({ rows: rows.map((row) => row.slice()), path: [], source: src, rawStrings })
  const at = (maxOutputChars: number, rawStrings = true) => {
    const b = builder({ limits: { maxOutputChars } })
    return [b.addTable(table(rawStrings)), b.finish({}).text]
  }
  expect([at(15), at(14), at(7), at(6)]).toEqual([
    ['added', 'a b\ncd'],
    ['stopped', 'a b'],
    ['stopped', 'a b'],
    ['stopped', ''],
  ])
  // Normalized, the values are 'a b' and 'cd': only their text counts.
  expect([at(6, false), at(5, false)]).toEqual([
    ['added', 'a b\ncd'],
    ['stopped', 'a b'],
  ])
})

it('writes a table row by the tableText option and counts the characters it writes', () => {
  const written = (['tab', 'pipe', 'csv'] as const).map((tableText) => {
    const out = new ResultBuilder('docx', resolveOptions({ tableText }))
    expect(out.tableText).toBe(tableText)
    out.addTable({
      rows: [
        ['a', null, 'b | c'],
        [null, 'd, "e"', null],
        ['x', null, null],
      ],
      path: [],
      source: { format: 'docx', part: 'body' },
    })
    const r = out.finish({})
    return [r.text, r.stats.chars, r.blocks[0]?.kind === 'table' && r.blocks[0].rows]
  })
  const rows = [
    ['a', null, 'b | c'],
    [null, 'd, "e"', null],
    ['x', null, null],
  ]
  expect(written).toEqual([
    ['a\t\tb | c\n\td, "e"\nx', 18, rows],
    ['a |  | b \\| c\n | d, "e"\nx', 25, rows],
    ['a,,b | c\n,"d, ""e"""\nx', 22, rows],
  ])
})
it('cuts a table where its text no longer fits, counting the separator of the format', () => {
  const cut = (tableText: 'tab' | 'pipe' | 'csv', maxOutputChars: number) => {
    const out = new ResultBuilder('docx', resolveOptions({ tableText, limits: { maxOutputChars } }))
    const added = out.addTable({
      rows: [
        ['ab', 'cd'],
        ['ef', 'gh'],
      ],
      path: [],
      source: { format: 'docx', part: 'body' },
    })
    return [added, out.finish({}).text]
  }
  // 'ab\tcd\nef\tgh' and 'ab,cd\nef,gh' are 11 characters, 'ab | cd\nef | gh' is 15.
  expect([cut('tab', 4), cut('tab', 5), cut('tab', 10), cut('tab', 11)]).toEqual([
    ['stopped', ''],
    ['stopped', 'ab\tcd'],
    ['stopped', 'ab\tcd'],
    ['added', 'ab\tcd\nef\tgh'],
  ])
  expect([cut('csv', 10), cut('csv', 11)]).toEqual([
    ['stopped', 'ab,cd'],
    ['added', 'ab,cd\nef,gh'],
  ])
  expect([cut('pipe', 6), cut('pipe', 7), cut('pipe', 14), cut('pipe', 15)]).toEqual([
    ['stopped', ''],
    ['stopped', 'ab | cd'],
    ['stopped', 'ab | cd'],
    ['added', 'ab | cd\nef | gh'],
  ])
})
it('drops the leading empty columns of a cut xlsx table with the separator of the format', () => {
  const texts = (['tab', 'pipe', 'csv'] as const).map((tableText) => {
    const out = new ResultBuilder('xlsx', resolveOptions({ tableText, limits: { maxCells: 4 } }))
    out.addTable({
      rows: [
        [null, 'a', 'b'],
        [null, 'c', null],
        ['z', null, null],
      ],
      display: [
        ['', 'a', 'b'],
        ['', 'c', ''],
        ['z', '', ''],
      ],
      path: [],
      source: {
        format: 'xlsx',
        sheet: 'S',
        sheetNumber: 1,
        hidden: false,
        part: 'table',
        firstRow: 1,
        lastRow: 3,
        firstColumn: 1,
        lastColumn: 3,
      },
      rowNumbers: [1, 2, 3],
      columnNumbers: [1, 2, 3],
      rawStrings: true,
    })
    const block = out.finish({}).blocks[0]
    return block?.kind === 'table' && [block.text, block.rows, block.columnNumbers]
  })
  const kept = [
    [
      ['a', 'b'],
      ['c', null],
    ],
    [2, 3],
  ]
  expect(texts).toEqual([
    ['a\tb\nc', ...kept],
    ['a | b\nc', ...kept],
    ['a,b\nc', ...kept],
  ])
})
