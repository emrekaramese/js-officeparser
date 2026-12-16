import type { ExtractOptions } from '../../../src/api/types.ts'
import { asSuccess, tt } from '../../helpers/common.ts'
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
      text: tt('Ad | Soyad\nAyşe | Yılmaz'),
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
it('a vMerge continuation with no merge above it is read as a cell of its own (DOCX-22)', async () => {
  const restart = '<w:vMerge w:val="restart"/>'
  const rows =
    w.tr(tc('YETİM-1', '<w:vMerge/>') + tc('B1')) +
    w.tr(tc('YETİM-2', '<w:vMerge w:val="continue"/>') + tc('B2')) +
    w.tr(tc('üst', restart) + tc('B3')) +
    w.tr(tc('örtülü', '<w:vMerge/>') + tc('B4')) +
    w.tr(tc('yeni') + tc('B5')) +
    w.tr(tc('YETİM-3', '<w:vMerge/>') + tc('B6'))
  const r = await read({ body: w.tbl(rows, 2) })
  expect(r.blocks[0]?.kind === 'table' && r.blocks[0].rows).toEqual([
    ['YETİM-1', 'B1'],
    ['YETİM-2', 'B2'],
    ['üst', 'B3'],
    [null, 'B4'],
    ['yeni', 'B5'],
    ['YETİM-3', 'B6'],
  ])
  expect(r.text).not.toContain('örtülü')
})
it('a merge is followed by its grid position: gridBefore and spans count, a deleted row does not end it', async () => {
  const restart = '<w:vMerge w:val="restart"/>'
  const rows =
    w.tr(tc('a') + tc('üst', restart) + tc('c')) +
    w.tr(tc('sol', span(1)) + tc('eski', '<w:vMerge/>'), '<w:gridBefore w:val="0"/>') +
    w.tr(tc('silinen') + tc('x') + tc('y'), '<w:del w:id="1" w:author="a"/>') +
    w.tr(tc('eski', '<w:vMerge/>') + tc('d'), '<w:gridBefore w:val="1"/>') +
    w.tr(tc('kaymış', '<w:vMerge/>') + tc('e') + tc('f'))
  expect(await table(w.tbl(rows, 3))).toEqual([
    ['a', 'üst', 'c'],
    ['sol', null, null],
    [null, null, 'd'],
    ['kaymış', 'e', 'f'],
  ])
})
it('a merge is followed at the position the grid writes the cell at: a gridBefore or span past the columns is cut', async () => {
  // Two columns: gridBefore=2000 and a span of 5 take two positions, as in the grid; a cell past them widens it.
  const rows =
    w.tr(tc('YETİM', '<w:vMerge/>'), '<w:gridBefore w:val="2000"/>') +
    w.tr(tc('x', span(5)) + tc('üst', '<w:vMerge w:val="restart"/>')) +
    w.tr(tc('y', span(2)) + tc('alt', '<w:vMerge/>'))
  expect(await table(w.tbl(rows, 2))).toEqual([
    [null, null, 'YETİM'],
    ['x', null, 'üst'],
    ['y', null, null],
  ])
})
it('a vMerge continuation far to the right is read like the others: past column 1,024 too', async () => {
  // Position 1,500 (from 0) of a grid of 1,501 columns. Only the merges below 1,024 were followed: from there on a
  // continuation was covered, so the text of one with no merge above it was dropped without a warning.
  const far = '<w:gridBefore w:val="1500"/>'
  const rows =
    w.tr(tc('FAR', '<w:vMerge w:val="continue"/>'), far) +
    w.tr(tc('üst', '<w:vMerge w:val="restart"/>'), far) +
    w.tr(tc('örtülü', '<w:vMerge/>'), far) +
    w.tr(tc('YETİM', '<w:vMerge/>'), '<w:gridBefore w:val="1499"/>')
  const r = await read({ body: w.tbl(rows, 1501) })
  const t = r.blocks[0]
  const last = t?.kind === 'table' ? t.rows.map((row) => [row.length, row[1499], row[1500]]) : []
  expect([r.status, r.warnings, last]).toEqual([
    'ok',
    [],
    [
      [1501, null, 'FAR'],
      [1501, null, 'üst'],
      [1501, null, null],
      [1501, 'YETİM', null],
    ],
  ])
  expect(r.text).not.toContain('örtülü')
})
it('a row follows its vertical merges at the positions a row the output can hold has, at least 1,024', async () => {
  // A table of 1,501 columns in a cell, flattened into its text. At the default limits the continuation at position
  // 1,500 is covered by the merge above it; at maxCells 100 the merges are followed up to position 1,023 (PPTX's rule),
  // so it is a cell of its own and its text is written.
  const far = '<w:gridBefore w:val="1500"/>'
  const top = '<w:vMerge w:val="restart"/>'
  const inner = w.tbl(w.tr(tc('top', top), far) + w.tr(tc('below', '<w:vMerge/>'), far), 1501)
  // In a text box the table is flattened too.
  const textbox = `<v:textbox><w:txbxContent>${inner}</w:txbxContent></v:textbox>`
  const box = `<w:pict><v:shape id="s1" type="#_x0000_t202">${textbox}</v:shape></w:pict>`
  const flat = async (body: string, opts?: ExtractOptions) => {
    const r = await read({ body }, opts)
    return [r.status, r.warnings, r.text.includes('top'), r.text.includes('below')]
  }
  for (const body of [w.tbl(w.tr(w.tc(inner + w.para(''))), 1), w.p(`${w.r('kutu ')}<w:r>${box}</w:r>`)]) {
    expect(await flat(body)).toEqual(['ok', [], true, false])
    expect(await flat(body, { limits: { maxCells: 100 } })).toEqual(['ok', [], true, true])
  }
  // At the grid of a table, a row with a cell past those positions is wider than maxCells allows: the output stops
  // before the table, with a warning (its first row already does not fit), so nothing is dropped without one.
  const rows = w.tr(tc('a', span(1500)) + tc('top', top)) + w.tr(tc('b', span(1500)) + tc('below', '<w:vMerge/>'))
  const r = await read({ body: w.para('before') + w.tbl(rows, 1501) + w.para('after') }, { limits: { maxCells: 100 } })
  expect([r.status, r.text, r.warnings.map((x) => [x.code, x.limit])]).toEqual([
    'partial',
    'before',
    [['OUTPUT_TRUNCATED', 'maxCells']],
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
      ['f', ''],
      ['', null],
    ])
  })
  it('a tracked-deleted cell (w:cellDel) is left out whole, as a deleted row; w:cellIns and w:cellMerge change nothing', async () => {
    const tracked = (el: string) => `<w:${el} w:id="1" w:author="a"/>`
    const rows =
      w.tr(tc('silinen', tracked('cellDel')) + tc('a') + tc('b')) +
      w.tr(tc('c', tracked('cellIns')) + tc('d', tracked('cellMerge')) + tc('e')) +
      w.tr(tc('kaplı silinen', `<w:vMerge/>${tracked('cellDel')}`) + tc('f') + tc('g', span(2))) +
      w.tr(sdt(box('1'), tc('silinen', tracked('cellDel')) + tc('☐')) + tc('h')) +
      w.tr(tc('i') + w.tc(`<w:tcPr>${tracked('cellDel')}</w:tcPr>`) + tc('j'))
    const r = await read({ body: w.tbl(rows, 3) })
    expect(r.blocks[0]?.kind === 'table' && r.blocks[0].rows).toEqual([
      ['a', 'b', null],
      ['c', 'd', 'e'],
      ['f', 'g', null],
      ['☒', 'h', null],
      ['i', 'j', null],
    ])
    expect(r.text).not.toContain('silinen')
  })
  it('zero-width range markup before the properties decides neither a row nor a cell', async () => {
    const markers =
      '<w:bookmarkStart w:id="0" w:name="b"/><w:bookmarkEnd w:id="0"/><w:commentRangeStart w:id="1"/>' +
      '<w:commentRangeEnd w:id="1"/><w:permStart w:id="2"/><w:permEnd w:id="2"/><w:proofErr w:type="spellStart"/>' +
      '<w:moveFromRangeStart w:id="3" w:name="m"/><w:moveFromRangeEnd w:id="3"/>' +
      '<w:moveToRangeStart w:id="4" w:name="m"/><w:moveToRangeEnd w:id="4"/>' +
      '<w:customXmlInsRangeStart w:id="5"/><w:customXmlInsRangeEnd w:id="5"/>' +
      '<w:customXmlDelRangeStart w:id="6"/><w:customXmlDelRangeEnd w:id="6"/>' +
      '<w:customXmlMoveFromRangeStart w:id="7"/><w:customXmlMoveFromRangeEnd w:id="7"/>' +
      '<w:customXmlMoveToRangeStart w:id="8"/><w:customXmlMoveToRangeEnd w:id="8"/>'
    const rows =
      w.tr(tc('a') + tc('b') + tc('c')) +
      `<w:tr>${markers}<w:trPr><w:del w:id="9" w:author="a"/></w:trPr>${tc('silinen') + tc('x') + tc('y')}</w:tr>` +
      `<w:tr>${markers}<w:trPr><w:gridBefore w:val="1"/></w:trPr>${tc('d') + tc('e')}</w:tr>` +
      w.tr(w.tc(`${markers}<w:tcPr>${span(2)}<w:vMerge w:val="restart"/></w:tcPr>${w.para('f')}`) + tc('g')) +
      w.tr(w.tc(`${markers}<w:tcPr><w:vMerge/></w:tcPr>${w.para('kaplı')}`) + tc('h') + tc('i'))
    const r = await read({ body: w.tbl(rows, 3) })
    expect(r.blocks[0]?.kind === 'table' && r.blocks[0].rows).toEqual([
      ['a', 'b', 'c'],
      [null, 'd', 'e'],
      ['f', null, 'g'],
      [null, 'h', 'i'],
    ])
    expect(r.text).not.toMatch(/silinen|kaplı/)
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
      sdt(box('1'), w.tr(tc('☐', '<w:vMerge w:val="restart"/>') + tc('metin'))) +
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
      w.tr(tc('a', '<w:vMerge w:val="restart"/>') + tc('b')) +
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
  it("a table in a text box is flattened into the box's text, after the anchor", async () => {
    const box = (content: string) =>
      `<w:r><w:pict><v:shape><v:textbox><w:txbxContent>${content}</w:txbxContent></v:textbox></v:shape></w:pict></w:r>`
    const table = w.tbl(w.tr(tc('k1') + tc('k2')) + w.tr(tc('k3') + tc('')), 2)
    const body = w.p(w.r('Çapa ') + box(w.para('önce') + table + w.para('sonra')) + w.r('devam'))
    expect((await read({ body })).blocks.map((b) => [b.kind, b.text])).toEqual([
      ['paragraph', 'Çapa devam'],
      ['paragraph', 'önce'],
      ['paragraph', 'k1 | k2\nk3'],
      ['paragraph', 'sonra'],
    ])
  })
  it('adversarial table shapes read without error and give no text that is not read', async () => {
    const nested = (text: string) => w.tbl(w.tr(tc(text)), 1)
    const placeholder = '<w:showingPlcHdr/>'
    const shape = async (body: string) => {
      const r = await read({ body })
      expect(r.text).not.toContain('gizli')
      return r.blocks.map((b) => (b.kind === 'table' ? b.rows : b.text))
    }
    const custom = (content: string) => `<w:customXml w:element="x">${content}</w:customXml>`
    // Nested tables inside wrappers, in a cell and at the story level.
    expect(await shape(w.tbl(w.tr(w.tc(sdt('', nested('n1')) + custom(nested('n2')))), 1))).toEqual([[['n1\nn2']]])
    expect(await shape(sdt('', nested('b1')) + custom(nested('b2')))).toEqual([[['b1']], [['b2']]])
    // A deleted row holding a nested table.
    const deleted = w.tr(w.tc(nested('gizli silinen')), '<w:del w:id="1" w:author="a"/>')
    expect(await shape(w.tbl(w.tr(tc('a')) + deleted, 1))).toEqual([[['a']]])
    // A placeholder around a whole table, and around a row with a nested table; a checkbox around such a cell.
    expect(await shape(sdt(placeholder, w.tbl(w.tr(tc('gizli yer tutucu')), 1)))).toEqual([])
    const quietRow = sdt(placeholder, w.tr(w.tc(nested('gizli iç') + w.para('gizli metin'))))
    expect(await shape(w.tbl(quietRow + w.tr(tc('b')), 1))).toEqual([[[''], ['b']]])
    const boxed = w.tr(sdt(box('1'), w.tc(nested('gizli kutu'))))
    expect(await shape(w.tbl(boxed, 1))).toEqual([[['☒']]])
    // A stray w:tr in the body; a w:tc outside a w:tr holding a nested table, in a table and in the body.
    expect(await shape(w.tr(tc('a') + tc('b')))).toEqual(['a', 'b'])
    expect(await shape(w.tbl(w.tc(nested('gizli dışarıda')) + w.tr(tc('c')), 1))).toEqual([[['c']]])
    expect(await shape(w.tc(nested('d')))).toEqual([[['d']]])
  })
})

it('keeps the empty paragraphs at the start of a cell as line breaks in rows, so the lines of its neighbours stay aligned', async () => {
  const cell = (...paras: string[]) => w.tc(paras.map((t) => (t === '' ? '<w:p/>' : w.para(t))).join(''))
  const r = await read({
    body: w.tbl(
      w.tr(cell('', 'Gross Income', 'Tax') + cell('€', '32,000', '6,400')) +
        w.tr(cell('a', '', 'c', '') + cell('', '')),
      2,
    ),
  })
  const t = r.blocks[0]
  expect(t?.kind === 'table' && [t.rows, t.text]).toEqual([
    [
      ['\nGross Income\nTax', '€\n32,000\n6,400'],
      ['a\n\nc', ''],
    ],
    tt('Gross Income Tax | € 32,000 6,400\na c'),
  ])
})

it('counts the line breaks a cell keeps in rows beyond its text towards maxOutputChars', async () => {
  const limit = { limits: { maxOutputChars: 100 } }
  const cut = (r: Awaited<ReturnType<typeof read>>) => [r.status, r.blocks, r.warnings.map((x) => [x.code, x.limit])]
  const truncated = ['partial', [], [['OUTPUT_TRUNCATED', 'maxOutputChars']]]
  // The review's case: 200,000 empty paragraphs and 'x' were a value of 200,001 characters at a limit of 100.
  const lead = w.tbl(w.tr(w.tc('<w:p/>'.repeat(200_000) + w.para('x'))), 1)
  expect(cut(await read({ body: lead }, limit))).toEqual(truncated)
  // Between two lines: 'a b' in the text, 200,000 line breaks more in rows.
  const middle = w.tbl(w.tr(w.tc(w.para('a') + '<w:p/>'.repeat(200_000) + w.para('b'))), 1)
  expect(cut(await read({ body: middle }, limit))).toEqual(truncated)
  // Cut at a row: 'x' and 40 line breaks fit 100; with 'y' and 60 more ('x\ny' and 100) the table does not.
  const rows = w.tbl(w.tr(w.tc('<w:p/>'.repeat(40) + w.para('x'))) + w.tr(w.tc('<w:p/>'.repeat(60) + w.para('y'))), 1)
  const r = await read({ body: rows }, limit)
  const t = r.blocks[0]
  expect([t?.kind === 'table' && t.rows, t?.text, r.warnings.map((x) => x.limit)]).toEqual([
    [[`${'\n'.repeat(40)}x`]],
    'x',
    ['maxOutputChars'],
  ])
  // Within the limits nothing changes.
  const whole = (await read({ body: rows })).blocks[0]
  expect(whole?.kind === 'table' && whole.rows).toEqual([[`${'\n'.repeat(40)}x`], [`${'\n'.repeat(60)}y`]])
  // A table in a cell is flattened into lines, where a run of line breaks is one space: they cut nothing.
  const p = w.p(`<w:r><w:t>a</w:t>${'<w:br/>'.repeat(20)}<w:t>bcd</w:t></w:r>`)
  const flat = await read({ body: w.tbl(w.tr(w.tc(w.tbl(w.tr(w.tc(p)), 1))), 1) }, { limits: { maxOutputChars: 10 } })
  expect([flat.status, flat.text, flat.warnings]).toEqual(['ok', 'a bcd', []])
})
it('in csv, a cell that holds a table with a comma is quoted whole; the nested table keeps " | "', async () => {
  const nested = w.tbl(w.tr(tc('1,5') + tc('x')), 2)
  const block = (await read({ body: w.tbl(w.tr(w.tc(nested + w.para('')) + tc('y')), 2) }, { tableText: 'csv' }))
    .blocks[0]
  expect(block?.kind === 'table' && [block.text, block.rows]).toEqual(['"1,5 | x",y', [['1,5 | x', 'y']]])
})
// Review Focus 1
it('writes the rows by tableText; a nested table keeps " | ", and rows are the same in every format', async () => {
  const nested = w.tbl(w.tr(tc('a') + tc('b')) + w.tr(tc('c') + tc('d')), 2)
  const body = w.tbl(
    w.tr(w.tc(w.para('In:') + nested + w.para('')) + tc('x | y') + tc('1,5')) +
      w.tr(w.tc(w.para('l1') + w.para('l2')) + tc('') + tc('say "hi"')),
    3,
  )
  const by = async (tableText: 'tab' | 'pipe' | 'csv') => {
    const block = (await read({ body }, { tableText })).blocks[0]
    return block?.kind === 'table' ? [block.text, JSON.stringify(block.rows)] : []
  }
  const [tab, pipe, csv] = [await by('tab'), await by('pipe'), await by('csv')]
  expect([tab[0], pipe[0], csv[0]]).toEqual([
    'In: a | b c | d\tx | y\t1,5\nl1 l2\t\tsay "hi"',
    'In: a \\| b c \\| d | x \\| y | 1,5\nl1 l2 |  | say "hi"',
    'In: a | b c | d,x | y,"1,5"\nl1 l2,,"say ""hi"""',
  ])
  expect(tab[1]).toBe(
    JSON.stringify([
      ['In:\na | b\nc | d', 'x | y', '1,5'],
      ['l1\nl2', '', 'say "hi"'],
    ]),
  )
  expect([pipe[1], csv[1]]).toEqual([tab[1], tab[1]])
})
