import type { ExtractOptions } from '../../../src/api/types.ts'
import { FieldStack } from '../../../src/formats/docx/fields.ts'
import { asFailure, asSuccess } from '../../helpers/common.ts'
import { type DocxSpec, w } from '../../helpers/docx.ts'
import { readDocument } from '../../helpers/read.ts'

const read = async (spec: DocxSpec, opts?: ExtractOptions) => asSuccess(await readDocument(spec, opts))
const fld = (type: 'begin' | 'separate' | 'end', inner = '') =>
  `<w:r><w:fldChar w:fldCharType="${type}">${inner}</w:fldChar></w:r>`
const instr = (t: string) => `<w:r><w:instrText xml:space="preserve">${t}</w:instrText></w:r>`
const texts = async (body: string) => (await read({ body })).blocks.map((b) => b.text)

it('keeps the result of the outermost field only; nested cached values do not leak (DOCX-03, D6)', async () => {
  const gender = fld('begin') + instr(' MERGEFIELD Gender ') + fld('separate') + w.r('«Gender»') + fld('end')
  const p = w.p(
    w.r('Sayın ') +
      fld('begin') +
      instr(' IF ') +
      gender +
      instr(' = "F" "Hanım" "Bey" ') +
      fld('separate') +
      w.r('Bey') +
      fld('end'),
  )
  expect(await texts(p)).toEqual(['Sayın Bey'])
})
it('a TOC field spanning paragraphs keeps its entries and page numbers (Review Focus 2)', async () => {
  const pageRef = (anchor: string, page: string) =>
    fld('begin') +
    instr(` PAGEREF ${anchor} \\h `) +
    fld('separate') +
    `<w:r><w:rPr><w:webHidden/></w:rPr><w:t>${page}</w:t></w:r>` +
    fld('end')
  const entry = (text: string, page: string, anchor: string) =>
    `<w:hyperlink w:anchor="${anchor}">${w.r(text)}<w:r><w:rPr><w:webHidden/></w:rPr><w:tab/></w:r>${pageRef(anchor, page)}</w:hyperlink>`
  const body =
    w.p(fld('begin') + instr(' TOC \\o "1-3" \\h \\z \\u ') + fld('separate') + entry('Giriş', '1', '_Toc1')) +
    w.p(entry('Yöntem', '3', '_Toc2')) +
    w.p(fld('end')) +
    w.para('Gövde')
  expect(await texts(body)).toEqual(['Giriş 1', 'Yöntem 3', 'Gövde'])
})
const FIELD = (part: string, count: number) => ({
  code: 'CONTENT_SKIPPED',
  message:
    'Text of fields is left out: the text after a field that never ends, or the display text of a MACROBUTTON field past the first 255 characters of its instruction',
  part,
  kind: 'field',
  count,
})
const vml = (paras: string) =>
  `<w:r><w:pict><v:shape><v:textbox><w:txbxContent>${paras}</w:txbxContent></v:textbox></v:shape></w:pict></w:r>`

it('a stray end is ignored; a field that never ends hides the rest of its story, with a warning (DOCX-7)', async () => {
  expect(await texts(w.p(fld('end') + w.r('metin')))).toEqual(['metin'])
  const r = await read({
    body: w.para('önce') + w.p(fld('begin') + instr(' REF x ') + w.r('kayıp')) + w.para('kayıp da'),
  })
  expect([r.status, r.text, r.warnings]).toEqual(['partial', 'önce', [FIELD('word/document.xml', 13)]])
})
it('a field left open after its separator, or with no text after it, hides nothing and gives no warning', async () => {
  const shown = await read({
    body: w.p(fld('begin') + instr(' DATE ') + fld('separate') + w.r('01.01.2024')) + w.para('sonra'),
  })
  expect([shown.status, shown.text, shown.warnings]).toEqual(['ok', '01.01.2024\n\nsonra', []])
  const last = await read({ body: w.para('önce') + w.p(fld('begin') + instr(' PAGE ')) })
  expect([last.status, last.text, last.warnings]).toEqual(['ok', 'önce', []])
})
it('counts what the open field hides in the cells and paragraphs after it', async () => {
  const open = w.p(w.r('H1') + fld('begin') + instr(' REF x ') + w.r('gizli'))
  const r = await read({
    body:
      w.tbl(w.tr(w.tc(open) + w.tc(w.para('H2'))) + w.tr(w.tc(w.para('A2')) + w.tc(w.para('B2'))), 2) +
      w.para('Sonra.'),
  })
  // gizli (5) + H2 (2) + A2 (2) + B2 (2) + Sonra. (6)
  expect([r.status, r.text, r.warnings]).toEqual(['partial', 'H1', [FIELD('word/document.xml', 17)]])
})
it('a text box and a header report their own open fields; a box in a hidden field counts for the field around it', async () => {
  const box = await read({
    body:
      w.p(w.r('Çapa') + vml(w.p(fld('begin') + instr(' REF y ') + w.r('kutu-gizli')) + w.para('kutu-ikinci'))) +
      w.para('Gövde devam.'),
  })
  // kutu-gizli (10) + kutu-ikinci (11); the body goes on after the box.
  expect([box.text, box.warnings]).toEqual(['Çapa\n\nGövde devam.', [FIELD('word/document.xml', 21)]])
  const around = await read({ body: w.p(fld('begin') + instr(' REF z ') + w.r('a') + vml(w.para('kutu'))) })
  expect([around.status, around.warnings]).toEqual(['partial', [FIELD('word/document.xml', 5)]])
  const header = await read({
    body: `${w.para('x')}<w:sectPr><w:headerReference w:type="default" r:id="rIdH1"/></w:sectPr>`,
    headers: { rIdH1: w.p(fld('begin') + instr(' REF x ') + w.r('gizli üst')) },
  })
  expect([header.text, header.warnings]).toEqual(['x', [FIELD('word/header-rIdH1.xml', 9)]])
})
it('fields nested deeper than maxXmlDepth fail the document with LIMIT_EXCEEDED', async () => {
  const nested = (n: number) => w.p(fld('begin').repeat(n) + w.r('x'))
  expect((await read({ body: nested(8) }, { limits: { maxXmlDepth: 8 } })).status).toBe('partial')
  expect(asFailure(await readDocument({ body: nested(9) }, { limits: { maxXmlDepth: 8 } })).error).toEqual({
    code: 'LIMIT_EXCEEDED',
    message: 'Fields are nested deeper than maxXmlDepth (8)',
    limit: 'maxXmlDepth',
    part: 'word/document.xml',
  })
})
it('legacy checkboxes become ☒/☐: checked beats default (DOCX-26)', async () => {
  const box = (state: string) =>
    fld(
      'begin',
      `<w:ffData><w:name w:val="Onay"/><w:enabled/><w:checkBox><w:sizeAuto/>${state}</w:checkBox></w:ffData>`,
    ) +
    instr(' FORMCHECKBOX ') +
    fld('end')
  const body = [
    '<w:default w:val="1"/>',
    '<w:default w:val="1"/><w:checked w:val="0"/>',
    '<w:default w:val="0"/><w:checked/>',
    '',
  ]
    .map((s) => w.p(w.r('Kabul ') + box(s)))
    .join('')
  expect(await texts(body)).toEqual(['Kabul ☒', 'Kabul ☐', 'Kabul ☒', 'Kabul ☐'])
})
it('a dropdown gives its selected entry, not its cached result (DOCX-26)', async () => {
  const dd = (pick: string) =>
    fld(
      'begin',
      `<w:ffData><w:ddList>${pick}<w:listEntry w:val="Kırmızı"/><w:listEntry w:val="Yeşil"/><w:listEntry w:val="Mavi"/></w:ddList></w:ffData>`,
    ) +
    instr(' FORMDROPDOWN ') +
    fld('separate') +
    w.r('eski') +
    fld('end')
  const body = ['<w:result w:val="1"/>', '<w:default w:val="2"/>', '', '<w:result w:val="5"/>']
    .map((s) => w.p(w.r('Renk: ') + dd(s)))
    .join('')
  expect(await texts(body)).toEqual(['Renk: Yeşil', 'Renk: Mavi', 'Renk: Kırmızı', 'Renk:'])
})
it('reads content controls; skips those showing placeholder text (DOCX-25)', async () => {
  const sdt = (pr: string, content: string) =>
    `<w:sdt><w:sdtPr>${pr}</w:sdtPr><w:sdtContent>${content}</w:sdtContent></w:sdt>`
  const body =
    sdt('<w:alias w:val="Ad"/>', w.para('Ayşe Yılmaz')) +
    sdt('<w:showingPlcHdr/>', w.para('Metin girmek için buraya tıklayın.')) +
    w.p(w.r('Tarih: ') + sdt('<w:showingPlcHdr/><w:date/>', w.r('Tarih girmek için tıklayın.'))) +
    sdt('<w:showingPlcHdr w:val="0"/>', w.para('dolu'))
  expect(await texts(body)).toEqual(['Ayşe Yılmaz', 'Tarih:', 'dolu'])
})
it('the state of a w14 checkbox an open field hides is counted; the content of the checkbox is not', async () => {
  const box =
    '<w:sdt><w:sdtPr><w14:checkbox><w14:checked w14:val="1"/></w14:checkbox></w:sdtPr>' +
    '<w:sdtContent><w:r><w:t>☒☒</w:t></w:r></w:sdtContent></w:sdt>'
  const inline = await read({ body: w.para('önce') + w.p(fld('begin') + instr(' REF x ') + box) })
  expect([inline.status, inline.text, inline.warnings]).toEqual(['partial', 'önce', [FIELD('word/document.xml', 1)]])
  const block = `<w:sdt><w:sdtPr><w14:checkbox/></w:sdtPr><w:sdtContent>${w.para('☒☒')}</w:sdtContent></w:sdt>`
  const asBlock = await read({ body: w.para('önce') + w.p(fld('begin') + instr(' REF x ')) + block })
  expect([asBlock.status, asBlock.text, asBlock.warnings]).toEqual(['partial', 'önce', [FIELD('word/document.xml', 1)]])
})
it('w14 checkboxes give their state, not their glyph (DOCX-26)', async () => {
  const box = (checked: string) =>
    `<w:sdt><w:sdtPr><w14:checkbox>${checked}<w14:checkedState w14:val="2612" w14:font="MS Gothic"/><w14:uncheckedState w14:val="2610" w14:font="MS Gothic"/></w14:checkbox></w:sdtPr>` +
    '<w:sdtContent><w:r><w:t>☒</w:t></w:r></w:sdtContent></w:sdt>'
  const body = w.p(
    w.r('Evet ') + box('<w14:checked w14:val="1"/>') + w.r(' Hayır ') + box('<w14:checked w14:val="0"/>'),
  )
  const block = `<w:sdt><w:sdtPr><w14:checkbox/></w:sdtPr><w:sdtContent>${w.para('☒')}</w:sdtContent></w:sdt>`
  expect(await texts(body + block)).toEqual(['Evet ☒ Hayır ☐', '☐'])
})

describe('choices the rules leave open', () => {
  const sdt = (pr: string, content: string) =>
    `<w:sdt><w:sdtPr>${pr}</w:sdtPr><w:sdtContent>${content}</w:sdtContent></w:sdt>`
  const checkbox = (checked: string) => `<w14:checkbox><w14:checked w14:val="${checked}"/></w14:checkbox>`
  const legacyBox = (state: string) =>
    fld('begin', `<w:ffData><w:checkBox>${state}</w:checkBox></w:ffData>`) + instr(' FORMCHECKBOX ') + fld('end')
  const entries = (...values: string[]) => values.map((v) => `<w:listEntry w:val="${v}"/>`).join('')
  const dropDown = (list: string) =>
    fld('begin', `<w:ffData>${list}</w:ffData>`) + instr(' FORMDROPDOWN ') + fld('separate') + w.r('eski') + fld('end')

  it('field characters and instructions count only in a paragraph, outside properties; fldCharType as written', async () => {
    expect(await texts(`${fld('begin')}${w.para('dışarıda açılmaz')}`)).toEqual(['dışarıda açılmaz'])
    expect(
      await texts(w.p('<w:r><w:rPr><w:fldChar w:fldCharType="begin"/></w:rPr><w:t>özellikte</w:t></w:r>')),
    ).toEqual(['özellikte'])
    const other = (type: string) => `<w:r><w:fldChar w:fldCharType="${type}"/></w:r>`
    expect(await texts(w.p(other('Begin') + other(' begin') + other('') + w.r('yazılır')))).toEqual(['yazılır'])
    expect(await texts(w.p(instr(' FORMCHECKBOX ') + w.r('alan yok')))).toEqual(['alan yok'])
    const deleted = `<w:del w:id="1" w:author="a"><w:r><w:fldChar w:fldCharType="begin"/></w:r>${instr(' REF x ')}</w:del>`
    expect(await texts(w.p(deleted + w.r('silinen alan açılmaz')))).toEqual(['silinen alan açılmaz'])
  })
  it('the content of a w:fldChar gives no text; only the w:ffData of a begin is read', async () => {
    const begin = fld(
      'begin',
      `<w:ffData><w:checkBox><w:checked/></w:checkBox></w:ffData>${w.r('içeride')}<w:t>de</w:t>`,
    )
    const separate = fld('separate', '<w:ffData><w:checkBox><w:checked w:val="0"/></w:checkBox></w:ffData>')
    expect(await texts(w.p(begin + instr(' FORMCHECKBOX ') + separate + w.r('sonuç') + fld('end')))).toEqual(['☒'])
  })
  it('a form field gives its value only where its text would be visible', async () => {
    const inIf =
      fld('begin') +
      instr(' IF ') +
      legacyBox('<w:checked/>') +
      instr(' = 1 "a" "b" ') +
      fld('separate') +
      w.r('b') +
      fld('end')
    expect(await texts(w.p(inIf))).toEqual(['b'])
    const inResult = fld('begin') + instr(' REF x ') + fld('separate') + legacyBox('<w:checked/>') + fld('end')
    expect(await texts(w.p(inResult))).toEqual(['☒'])
    const control =
      fld('begin') + instr(' IF ') + sdt(checkbox('1'), w.r('☐')) + fld('separate') + w.r('c') + fld('end')
    expect(await texts(w.p(control))).toEqual(['c'])
  })
  it('of a w:ffData the first w:checkBox and w:ddList count, and of each the first valid value', async () => {
    const twice = fld(
      'begin',
      '<w:ffData><w:checkBox><w:checked/><w:checked w:val="0"/></w:checkBox><w:checkBox><w:checked w:val="0"/></w:checkBox></w:ffData>',
    )
    expect(await texts(w.p(twice + instr(' FORMCHECKBOX ') + fld('end')))).toEqual(['☒'])
    const defaults = fld('begin', '<w:ffData><w:checkBox><w:default w:val="0"/><w:default/></w:checkBox></w:ffData>')
    expect(await texts(w.p(w.r('a') + defaults + instr(' FORMCHECKBOX ') + fld('end')))).toEqual(['a☐'])
    const lists = [
      `<w:ddList><w:result w:val="x"/><w:result w:val="2"/><w:default w:val="1"/>${entries('a', 'b', 'c')}</w:ddList>`,
      `<w:ddList><w:result w:val="x"/><w:default w:val=" 1 "/>${entries('a', 'b', 'c')}</w:ddList>`,
      `<w:ddList><w:result/><w:default w:val="1.0"/>${entries('a', 'b', 'c')}</w:ddList>`,
      `<w:ddList><w:result w:val="1"/>${entries('a', 'b')}</w:ddList><w:ddList><w:result w:val="0"/>${entries('c')}</w:ddList>`,
    ]
    expect(await texts(lists.map((l) => w.p(w.r('- ') + dropDown(l))).join(''))).toEqual(['- c', '- b', '- a', '- b'])
  })
  it("a dropdown's index is read before its entries; out of range or without a value it gives nothing", async () => {
    const lists = [
      `<w:ddList>${entries('a', 'b')}<w:result w:val="1"/></w:ddList>`,
      `<w:ddList><w:result w:val="-1"/>${entries('a')}</w:ddList>`,
      `<w:ddList><w:result w:val="99999999999999999999"/>${entries('a')}</w:ddList>`,
      '<w:ddList><w:result w:val="1"/><w:listEntry w:val="a"/><w:listEntry/></w:ddList>',
      '<w:ddList/>',
    ]
    expect(await texts(lists.map((l) => w.p(w.r('- ') + dropDown(l))).join(''))).toEqual(['- a', '-', '-', '-', '-'])
  })
  it('a dropdown entry gives what the same run text gives, cut by maxOutputChars alike; what is held is bounded', async () => {
    const entry = `  çok   boşluklu ${'x'.repeat(40)}`
    const asRun = await read({ body: w.p(w.r('Renk: ') + w.r(entry)) }, { limits: { maxOutputChars: 20 } })
    const asEntry = await read(
      { body: w.p(w.r('Renk: ') + dropDown(`<w:ddList>${entries(entry)}</w:ddList>`)) },
      { limits: { maxOutputChars: 20 } },
    )
    expect(asEntry).toEqual(asRun)
    expect(asEntry).toMatchObject({
      status: 'partial',
      warnings: [{ code: 'OUTPUT_TRUNCATED', limit: 'maxOutputChars' }],
    })
    const given: number[] = []
    const spy = vi.spyOn(FieldStack.prototype, 'dropDown').mockImplementation((e) => void given.push(e.length))
    try {
      await read(
        { body: w.p(dropDown(`<w:ddList>${entries('y'.repeat(100_000))}</w:ddList>`)) },
        { limits: { maxOutputChars: 100 } },
      )
    } finally {
      spy.mockRestore()
    }
    expect(given).toHaveLength(1)
    expect(given[0]).toBeLessThanOrEqual(300)
  })
  it('fields inside a content control showing its placeholder still open and close', async () => {
    const p = w.p(
      w.r('x ') +
        fld('begin') +
        instr(' REF a ') +
        fld('separate') +
        w.r('sonuç') +
        sdt('<w:showingPlcHdr/>', w.r('yer tutucu') + fld('end')) +
        w.r(' sonra'),
    )
    expect(await texts(p)).toEqual(['x sonuç sonra'])
  })
  it('a checkbox showing its placeholder gives its state; a control inside a placeholder gives nothing', async () => {
    expect(
      await texts(sdt('<w:showingPlcHdr/><w14:checkbox><w14:checked/></w14:checkbox>', w.para('yer tutucu'))),
    ).toEqual(['☒'])
    const inner = w.p(w.r('a') + sdt(checkbox('1'), w.r('☐')))
    expect(await texts(sdt('<w:showingPlcHdr/>', inner + sdt(checkbox('1'), w.para('☐'))) + w.para('sonra'))).toEqual([
      'sonra',
    ])
  })
  it('a control in an open paragraph is inline; a block checkbox is a plain paragraph of its own', async () => {
    const styles = w.style('paragraph', 'H1', '<w:name w:val="heading 1"/>')
    const block = sdt(checkbox('true'), w.para('Başlık', '<w:pStyle w:val="H1"/>') + w.para('ikinci'))
    const inline = w.p(`${w.r('bağ: ')}<w:hyperlink w:anchor="x">${sdt(checkbox('off'), w.r('☒'))}</w:hyperlink>`)
    const r = await read({ styles, body: block + inline })
    expect(r.blocks.map((b) => [b.kind, b.text])).toEqual([
      ['paragraph', '☒'],
      ['paragraph', 'bağ: ☐'],
    ])
  })
  it('character elements give nothing where text is not written: an instruction, a nested cached value, a placeholder', async () => {
    const chars = '<w:r><w:tab/><w:br/><w:sym w:font="Symbol" w:char="F0B7"/><w:noBreakHyphen/></w:r>'
    const inInstruction =
      fld('begin') + instr(' IF ') + chars + instr(' = 1 "x" "y" ') + fld('separate') + w.r('y') + fld('end')
    const nested = fld('begin') + instr(' MERGEFIELD Ad ') + fld('separate') + chars + fld('end')
    const inNestedValue =
      fld('begin') + instr(' IF ') + nested + instr(' = 1 "x" "y" ') + fld('separate') + w.r('y') + fld('end')
    const body =
      w.p(w.r('a') + inInstruction) +
      w.p(w.r('b') + inNestedValue) +
      w.p(w.r('c') + sdt('<w:showingPlcHdr/>', chars)) +
      sdt('<w:showingPlcHdr/>', w.p(chars)) +
      w.p(w.r('d') + chars)
    // The last paragraph shows what the same characters give where text is written.
    expect(await texts(body)).toEqual(['ay', 'by', 'c', 'd\n•-'])
  })
  it('a stray separate, in a paragraph or at the document level, neither throws nor hides text', async () => {
    const body = `<w:r><w:fldChar w:fldCharType="separate"/></w:r>${w.para('önce')}${w.p(fld('separate') + w.r('metin'))}`
    expect(await texts(body + w.para('sonra'))).toEqual(['önce', 'metin', 'sonra'])
  })
  it('only the own w:sdtPr of a control counts, and of each property the first', async () => {
    const body =
      sdt('<w:x><w:showingPlcHdr/></w:x>', w.para('derinde değil')) +
      sdt('<w:showingPlcHdr w:val="0"/><w:showingPlcHdr/>', w.para('ilki sayılır')) +
      sdt('<w:x><w14:checkbox/></w:x>', w.para('kutu değil')) +
      sdt('<w14:checkbox><w14:checked w14:val="0"/><w14:checked w14:val="1"/></w14:checkbox>', w.para('☒')) +
      sdt('<w:alias w:val="dış"/>', sdt('<w:showingPlcHdr/>', w.para('iç yer tutucu')) + w.para('dış metin'))
    expect(await texts(body)).toEqual(['derinde değil', 'ilki sayılır', 'kutu değil', '☐', 'dış metin'])
  })
})
it('a SYMBOL field gives its character and a MACROBUTTON field its display text (DOCX-18)', async () => {
  const f = (instruction: string) => fld('begin') + instr(instruction) + fld('end')
  expect(await texts(w.p(w.r('Sıcaklık 25') + f(' SYMBOL 176 \\f "Symbol" ') + w.r('C')))).toEqual(['Sıcaklık 25°C'])
  expect(await texts(w.p(f(' MACROBUTTON NoMacro [Adınızı yazmak için tıklayın] ') + w.r(' ← istem')))).toEqual([
    '[Adınızı yazmak için tıklayın] ← istem',
  ])
  // Nested in the instruction of another field it is not text; with a result of its own the result is.
  const outer =
    fld('begin') + instr(' IF ') + f(' SYMBOL 176 ') + instr(' = 1 "a" "b" ') + fld('separate') + w.r('b') + fld('end')
  expect(await texts(w.p(outer))).toEqual(['b'])
  const withResult = fld('begin') + instr(' SYMBOL 176 ') + fld('separate') + w.r('sonuç') + fld('end')
  expect(await texts(w.p(withResult))).toEqual(['sonuç'])
})
it('a MACROBUTTON display text cut at the instruction limit is reported; a shorter one or another long field is not', async () => {
  const f = (instruction: string, end = fld('end')) => fld('begin') + instr(instruction) + end
  // ' MACROBUTTON NoMacro ' is 21 characters: 234 of the 300 are kept and 66 cut.
  const long = await read({ body: w.p(f(` MACROBUTTON NoMacro ${'x'.repeat(300)}`)) })
  expect([long.status, long.text, long.warnings]).toEqual([
    'partial',
    'x'.repeat(234),
    [FIELD('word/document.xml', 66)],
  ])
  // One warning for the part: the characters of each field add up.
  const two = await read({
    body: w.p(f(` MACROBUTTON A ${'a'.repeat(250)}`)) + w.p(f(` MACROBUTTON B ${'b'.repeat(260)}`)),
  })
  expect([two.status, two.warnings]).toEqual(['partial', [FIELD('word/document.xml', 10 + 20)]])
  // A character outside the BMP that the limit would split is cut whole: the text never ends in half of it.
  const pair = await read({ body: w.p(f(` MACROBUTTON NoMacro ${'x'.repeat(233)}😀y`)) })
  expect([pair.text, pair.warnings]).toEqual(['x'.repeat(233), [FIELD('word/document.xml', 3)]])
  const short = await read({ body: w.p(f(` MACROBUTTON NoMacro ${'x'.repeat(200)}`)) })
  expect([short.status, short.text, short.warnings]).toEqual(['ok', 'x'.repeat(200), []])
  const others = await read({
    body: w.p(
      f(` HYPERLINK "https://example.com/${'p'.repeat(400)}" `) +
        f(` TOC \\o "1-3" ${'\\h '.repeat(150)}`) +
        w.r('metin'),
    ),
  })
  expect([others.status, others.text, others.warnings]).toEqual(['ok', 'metin', []])
  // Hidden, it is not written, so nothing of it is lost; with include.hidden it is written, cut, and reported.
  const hiddenEnd = '<w:r><w:rPr><w:vanish/></w:rPr><w:fldChar w:fldCharType="end"/></w:r>'
  const body = w.para('önce') + w.p(f(` MACROBUTTON NoMacro ${'x'.repeat(300)}`, hiddenEnd))
  const hidden = await read({ body })
  expect([hidden.status, hidden.text, hidden.warnings]).toEqual(['ok', 'önce', []])
  const shown = await read({ body }, { include: { hidden: true } })
  expect([shown.status, shown.text, shown.warnings]).toEqual([
    'partial',
    `önce\n\n${'x'.repeat(234)}`,
    [FIELD('word/document.xml', 66)],
  ])
})
it('the cut display text of a MACROBUTTON field counts with what a field that never ends hides; past the output limit it is not reported', async () => {
  const macro = fld('begin') + instr(` MACROBUTTON M ${'a'.repeat(300)}`) + fld('end')
  const never = fld('begin') + instr(' IF ')
  // In the instruction of an IF that never ends: its 240 characters, the 60 cut and 'sonra' (5) are hidden.
  const r = await read({ body: w.para('önce') + w.p(never + macro) + w.para('sonra') })
  expect([r.status, r.text, r.warnings]).toEqual(['partial', 'önce', [FIELD('word/document.xml', 305)]])
  // In a text box there, the box's own fields hand what they hide to the IF: 300 and 'sonra'.
  const box = await read({ body: w.para('önce') + w.p(never + vml(w.p(macro))) + w.para('sonra') })
  expect([box.status, box.text, box.warnings]).toEqual(['partial', 'önce', [FIELD('word/document.xml', 305)]])
  // Past maxOutputChars the paragraph is cut, which OUTPUT_TRUNCATED says: the characters cut after it are not.
  const cut = await read({ body: w.p(w.r('x'.repeat(50)) + macro) }, { limits: { maxOutputChars: 20 } })
  expect([cut.status, cut.warnings.map((x) => [x.code, x.limit])]).toEqual([
    'partial',
    [['OUTPUT_TRUNCATED', 'maxOutputChars']],
  ])
})
