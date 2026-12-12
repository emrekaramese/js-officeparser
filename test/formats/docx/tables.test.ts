import type { ExtractOptions } from '../../../src/api/types.ts'
import { asSuccess } from '../../helpers/common.ts'
import { type DocxSpec, w } from '../../helpers/docx.ts'
import { readDocument } from '../../helpers/read.ts'

const read = async (spec: DocxSpec, opts?: ExtractOptions) => asSuccess(await readDocument(spec, opts))
const tc = (text: string, tcPr?: string) => w.tc(text === '' ? '' : w.para(text), tcPr)
const span = (n: number) => `<w:gridSpan w:val="${n}"/>`
const table = async (body: string, opts?: ExtractOptions) => {
  const r = await read({ body }, opts)
  const t = r.blocks.find((b) => b.kind === 'table')
  return t?.kind === 'table' ? t.rows : undefined
}

it('reads a table into one block: text and rows (spec §7.1)', async () => {
  const r = await read({ body: w.tbl(w.tr(tc('Ad') + tc('Soyad')) + w.tr(tc('Ayşe') + tc('Yılmaz')), 2) })
  expect(r.blocks).toEqual([
    {
      kind: 'table',
      text: 'Ad | Soyad\nAyşe | Yılmaz',
      rows: [
        ['Ad', 'Soyad'],
        ['Ayşe', 'Yılmaz'],
      ],
      path: [],
      source: { format: 'docx', part: 'body' },
    },
  ])
})
it('opens gridSpan and vMerge: the value top-left, null elsewhere; covered content is not read (DOCX-07)', async () => {
  const rows =
    w.tr(tc('a', span(2)) + tc('b')) +
    w.tr(tc('c', '<w:vMerge w:val="restart"/>') + tc('d') + tc('e')) +
    w.tr(tc('eski', '<w:vMerge/>') + tc('f', span(2)))
  expect(await table(w.tbl(rows, 3))).toEqual([
    ['a', null, 'b'],
    ['c', 'd', 'e'],
    [null, 'f', null],
  ])
})
it('counts gridBefore, gridAfter and the legacy hMerge in the grid (DOCX-06, D8)', async () => {
  const rows =
    w.tr(tc('x') + tc('y'), '<w:gridBefore w:val="1"/>') +
    w.tr(tc('p', '<w:hMerge w:val="restart"/>') + tc('', '<w:hMerge w:val="continue"/>') + tc('q')) +
    w.tr(tc('z'), '<w:gridAfter w:val="2"/>') +
    w.tr(tc('r', '<w:hMerge w:val="restart"/>') + tc('eski', '<w:hMerge/>') + tc('s'))
  expect(await table(w.tbl(rows, 3))).toEqual([
    [null, 'x', 'y'],
    ['p', null, 'q'],
    ['z', null, null],
    ['r', null, 's'],
  ])
})
it('rows and cells inside w:sdt and w:customXml are part of the table; a placeholder keeps the shape', async () => {
  const sdt = (pr: string, content: string) =>
    `<w:sdt><w:sdtPr>${pr}</w:sdtPr><w:sdtContent>${content}</w:sdtContent></w:sdt>`
  const rows =
    sdt('<w:alias w:val="Yinelenen"/>', w.tr(tc('a') + tc('b'))) +
    w.tr(`<w:customXml w:element="hucre">${tc('c')}</w:customXml>${sdt('', tc('d'))}`) +
    sdt('<w:showingPlcHdr/>', w.tr(tc('yer tutucu') + tc('metni'))) +
    w.tr(tc('e') + sdt('<w:showingPlcHdr/>', tc('Tıklayın'))) +
    w.tr(sdt('<w14:checkbox><w14:checked w14:val="1"/></w14:checkbox>', tc('☐')) + tc('f'))
  const r = await read({ body: w.tbl(rows, 2) })
  expect(r.blocks).toHaveLength(1)
  expect(r.blocks[0]?.kind === 'table' && r.blocks[0].rows).toEqual([
    ['a', 'b'],
    ['c', 'd'],
    ['', ''],
    ['e', ''],
    ['☒', 'f'],
  ])
})
it('caps gridSpan to the columns left; without tblGrid the widest row sets the width', async () => {
  expect(await table(w.tbl(w.tr(tc('a', span(1_000_000))) + w.tr(tc('b') + tc('c')), 2))).toEqual([
    ['a', null],
    ['b', 'c'],
  ])
  expect(await table(w.tbl(w.tr(tc('a')) + w.tr(tc('b') + tc('c'))))).toEqual([
    ['a', null],
    ['b', 'c'],
  ])
})
it('joins the paragraphs of a cell with \\n and flattens a nested table into it (spec §7.1)', async () => {
  const styles = w.style('paragraph', 'B1', '<w:name w:val="heading 1"/>')
  const nested = w.tbl(w.tr(tc('n1') + tc('n2')) + w.tr(tc('n3') + tc('n4')), 2)
  const cell = w.tc(w.para('Hücre başlığı', '<w:pStyle w:val="B1"/>') + w.para('satır') + nested + w.para('son'))
  const r = await read({
    styles,
    body: w.para('Bölüm', '<w:pStyle w:val="B1"/>') + w.tbl(w.tr(cell), 1) + w.para('sonra'),
  })
  expect(r.blocks.map((b) => [b.kind, b.path])).toEqual([
    ['heading', []],
    ['table', ['Bölüm']],
    ['paragraph', ['Bölüm']],
  ])
  expect(r.blocks[1]?.kind === 'table' && r.blocks[1].rows).toEqual([['Hücre başlığı\nsatır\nn1 | n2\nn3 | n4\nson']])
})
it('leaves out a deleted table row and keeps an inserted one (Review Focus 4)', async () => {
  const rows =
    w.tr(tc('kalan') + tc('1')) +
    w.tr(tc('silinen') + tc('2'), '<w:del w:id="1" w:author="a"/>') +
    w.tr(tc('eklenen') + tc('3'), '<w:ins w:id="2" w:author="a"/>') +
    w.tr(w.tc(w.p('<w:del w:id="3" w:author="a"><w:r><w:delText>eski</w:delText></w:r></w:del>')) + tc('4'))
  expect(await table(w.tbl(rows, 2))).toEqual([
    ['kalan', '1'],
    ['eklenen', '3'],
    ['', '4'],
  ])
})
it('a table with no text adds nothing; one over maxCells is cut', async () => {
  expect((await read({ body: w.tbl(w.tr(tc('') + tc('')), 2) })).blocks).toEqual([])
  const rows = Array.from({ length: 5 }, (_, i) => w.tr(tc(`r${i}`) + tc('x'))).join('')
  const r = await read({ body: w.tbl(rows, 2) }, { limits: { maxCells: 4 } })
  expect(r).toMatchObject({ status: 'partial', warnings: [{ code: 'OUTPUT_TRUNCATED', limit: 'maxCells' }] })
  expect(r.blocks[0]?.kind === 'table' && r.blocks[0].rows).toEqual([
    ['r0', 'x'],
    ['r1', 'x'],
  ])
})

describe('choices the rules leave open', () => {
  const sdt = (pr: string, content: string) =>
    `<w:sdt><w:sdtPr>${pr}</w:sdtPr><w:sdtContent>${content}</w:sdtContent></w:sdt>`
  const box = (checked: string) => `<w14:checkbox><w14:checked w14:val="${checked}"/></w14:checkbox>`
  const texts = async (body: string) => (await read({ body })).blocks.map((b) => b.text)

  it('a table starts with its first row read: one whose rows are all deleted, or with no row, is left out whole', async () => {
    const dropCap = w.para('B', '<w:framePr w:dropCap="drop"/>')
    const deleted = w.tbl(w.tr(tc('silinen'), '<w:del w:id="1" w:author="a"/>'), 1)
    // A table that starts adds the pending join first (WordprocBuilder): one that never starts lets it go on.
    expect(await texts(dropCap + deleted + w.para('ugün'))).toEqual(['Bugün'])
    expect(
      await texts(`${dropCap}<w:tbl><w:tblPr/><w:tblGrid><w:gridCol/></w:tblGrid></w:tbl>${w.para('ugün')}`),
    ).toEqual(['Bugün'])
    expect(await texts(dropCap + w.tbl(w.tr(tc('kalan')), 1) + w.para('ugün'))).toEqual(['B', 'kalan', 'ugün'])
  })
  it("the columns are the w:gridCol children of the table's own first w:tblGrid", async () => {
    const grid = (inner: string) => `<w:tbl><w:tblPr/>${inner}${w.tr(tc('a', span(5)))}</w:tbl>`
    const unknown = [['a', null, null, null, null]]
    expect(await table(grid('<w:tblGrid><w:gridCol/><w:gridCol/></w:tblGrid>'))).toEqual([['a', null]])
    expect(await table(grid('<w:tblGrid/>'))).toEqual(unknown)
    expect(await table(grid('<w:tblGrid><w:x><w:gridCol/></w:x></w:tblGrid>'))).toEqual(unknown)
    expect(await table(grid('<w:customXml><w:tblGrid><w:gridCol/></w:tblGrid></w:customXml>'))).toEqual(unknown)
    const twice = '<w:tblGrid><w:gridCol/></w:tblGrid><w:tblGrid><w:gridCol/><w:gridCol/><w:gridCol/></w:tblGrid>'
    expect(await table(grid(twice))).toEqual([['a']])
  })
  it("of a row's and a cell's own properties the first with a value counts: an integer as written, else 1 or 0", async () => {
    const rows =
      w.tr(tc('a', '<w:gridSpan w:val=" +2 "/>') + tc('b')) +
      w.tr(tc('c', '<w:gridSpan w:val="1.5"/><w:gridSpan w:val="2"/>') + tc('d') + tc('e')) +
      w.tr(tc('f', '<w:gridSpan/><w:gridSpan w:val="2"/>') + tc('g')) +
      w.tr(tc('h', span(0)) + tc('i', span(-2)) + tc('j')) +
      w.tr(tc('k', `<w:gridSpan w:val="${'9'.repeat(400)}"/>`) + tc('l')) +
      w.tr(tc('m', '<w:x><w:gridSpan w:val="2"/></w:x>') + tc('n')) +
      w.tr(tc('o'), '<w:gridBefore w:val="-1"/><w:gridAfter w:val="x"/>') +
      w.tr(tc('p'), '<w:gridBefore/><w:gridBefore w:val="2"/>') +
      w.tr(tc('q'), '<w:gridBefore w:val="1"/><w:gridBefore w:val="2"/>') +
      w.tr(tc('r'), '<w:x><w:gridBefore w:val="1"/></w:x>')
    expect(await table(w.tbl(rows, 3))).toEqual([
      ['a', null, 'b'],
      ['c', 'd', 'e'],
      ['f', null, 'g'],
      ['h', 'i', 'j'],
      ['k', 'l', null],
      ['m', 'n', null],
      ['o', null, null],
      [null, null, 'p'],
      [null, 'q', null],
      ['r', null, null],
    ])
  })
  it('vMerge and hMerge values are compared as written; either one covering covers; of each the first counts', async () => {
    const rows =
      w.tr(tc('a', '<w:vMerge w:val="Continue"/>') + tc('b', '<w:hMerge w:val=""/>') + tc('c')) +
      w.tr(tc('eski', '<w:vMerge w:val="restart"/><w:hMerge/>') + tc('d') + tc('e')) +
      w.tr(tc('f', '<w:vMerge w:val="restart"/><w:vMerge/>') + tc('g') + tc('h')) +
      w.tr(tc('eski', '<w:hMerge/><w:hMerge w:val="restart"/>') + tc('i') + tc('j'))
    expect(await table(w.tbl(rows, 3))).toEqual([
      ['a', 'b', 'c'],
      [null, 'd', 'e'],
      ['f', 'g', 'h'],
      [null, 'i', 'j'],
    ])
  })
  it('a row and a cell are decided at their first content element, else at their end; later properties do not count', async () => {
    const rows =
      w.tr(`${tc('a')}<w:trPr><w:del w:id="1" w:author="a"/></w:trPr>${tc('b')}`) +
      w.tr(w.tc(`${w.para('c')}<w:tcPr><w:vMerge/></w:tcPr>`) + tc('d')) +
      w.tr(w.tc(`<w:bookmarkStart w:id="0" w:name="x"/><w:tcPr>${span(2)}</w:tcPr>${w.para('e')}`)) +
      w.tr(tc('f') + w.tc('<w:tcPr><w:vMerge/></w:tcPr>')) +
      w.tr('', '<w:del w:id="2" w:author="a"/>') +
      w.tr(w.tc(`<w:tcPr>${span(2)}</w:tcPr>`))
    expect(await table(w.tbl(rows, 2))).toEqual([
      ['a', 'b'],
      ['c', 'd'],
      ['e', null],
      ['f', null],
      ['', null],
    ])
  })
  it('only a deleted row is left out: a cell with w:cellDel, w:cellIns or w:cellMerge is read as any other', async () => {
    const tracked = (el: string) => `<w:${el} w:id="1" w:author="a"/>`
    const rows = w.tr(tc('a', tracked('cellDel')) + tc('b', tracked('cellIns')) + tc('c', tracked('cellMerge')))
    expect(await table(w.tbl(rows, 3))).toEqual([['a', 'b', 'c']])
  })
  it('a paragraph or a table outside the cells of a table is not read; a stray w:tr or w:tc is read through', async () => {
    // The last w:tr is inside the row: its cell is one of that row's.
    const row = w.tr(w.para('satır dışı') + tc('a') + w.tbl(w.tr(tc('iç')), 1) + w.tr(tc('b')))
    const stray = w.tbl(w.para('tablo dışı') + row + w.tc(w.para('hücre dışı')), 2)
    const r = await read({ body: stray + w.tc(w.para('başıboş')) })
    expect(r.blocks.map((b) => (b.kind === 'table' ? b.rows : b.text))).toEqual([[['a', 'b']], 'başıboş'])
  })
  it('the state of a row or cell checkbox is the text of the first cell read in it; none, none written', async () => {
    const rows =
      sdt(box('1'), w.tr(tc('☐') + tc('metin'))) +
      w.tr(sdt(box('0'), tc('eski', '<w:vMerge/>') + tc('☒'))) +
      w.tr(tc('a') + sdt(box('1'), '') + tc('b')) +
      sdt(box('1'), w.tr(tc('silinen'), '<w:del w:id="1" w:author="a"/>') + w.tr(tc('☐') + tc('ikinci')))
    expect(await table(w.tbl(rows, 2))).toEqual([
      ['☒', ''],
      [null, '☐'],
      ['a', 'b'],
      ['☒', ''],
    ])
    expect(await texts(w.tbl(w.tr(tc('x')) + sdt(box('1'), ''), 1) + w.para('sonra'))).toEqual(['x', 'sonra'])
  })
  it('a checkbox around a whole table is a block one: its state is a paragraph after it; in a cell, a line', async () => {
    expect(await texts(sdt(box('1'), w.tbl(w.tr(tc('☐') + tc('metin')), 2)))).toEqual(['☒'])
    const cell = w.tc(w.para('Onay:') + sdt(box('0'), w.para('☒')))
    expect(await table(w.tbl(w.tr(cell), 1))).toEqual([['Onay:\n☐']])
  })
  it("a cell checkbox's state is hidden as the last run of its content; a control in a placeholder gives none", async () => {
    const rows = w.tr(sdt(box('1'), w.tc(w.p(w.r('☐', '<w:vanish/>')))) + tc('f'))
    const shown = await read({ body: w.tbl(rows, 2) })
    expect([shown.blocks[0]?.kind === 'table' && shown.blocks[0].rows, shown.hidden.paragraphs]).toEqual([
      [['', 'f']],
      1,
    ])
    const all = await read({ body: w.tbl(rows, 2) }, { include: { hidden: true } })
    expect([all.blocks[0]?.kind === 'table' && all.blocks[0].rows, all.hidden.paragraphs]).toEqual([[['☒', 'f']], 1])
    const inPlaceholder = sdt('<w:showingPlcHdr/>', w.tr(sdt(box('1'), tc('☐')) + tc('yer')))
    expect(await table(w.tbl(inPlaceholder + w.tr(tc('a') + tc('b')), 2))).toEqual([
      ['', ''],
      ['a', 'b'],
    ])
  })
  it('text that is not read is not counted as hidden: a covered cell, a deleted row, a placeholder cell', async () => {
    const hidden = (text: string) => w.p(w.r(text, '<w:vanish/>'))
    const rows =
      w.tr(tc('a') + tc('b')) +
      w.tr(w.tc(hidden('kaplı'), '<w:vMerge/>') + tc('c')) +
      w.tr(w.tc(hidden('silinen')) + tc('d'), '<w:del w:id="1" w:author="a"/>') +
      w.tr(tc('e') + sdt('<w:showingPlcHdr/>', w.tc(hidden('yer tutucu'))))
    for (const include of [{ hidden: false }, { hidden: true }]) {
      const r = await read({ body: w.tbl(rows, 2) }, { include })
      expect([r.blocks[0]?.kind === 'table' && r.blocks[0].rows, r.hidden.paragraphs]).toEqual([
        [
          ['a', 'b'],
          [null, 'c'],
          ['e', ''],
        ],
        0,
      ])
    }
  })
  it('a table in a text box keeps its events in order (until text boxes are read: Task 14)', async () => {
    const box = (content: string) =>
      `<w:r><w:pict><v:shape><v:textbox><w:txbxContent>${content}</w:txbxContent></v:textbox></v:shape></w:pict></w:r>`
    const body = w.p(w.r('Çapa ') + box(w.tbl(w.tr(tc('k')), 1)) + w.r('devam'))
    const r = await read({ body })
    expect(r.blocks.map((b) => (b.kind === 'table' ? b.rows : b.text))).toEqual([[['Çapa k']], 'devam'])
  })
})
