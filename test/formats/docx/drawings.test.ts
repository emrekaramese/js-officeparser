import type { ExtractOptions } from '../../../src/api/types.ts'
import { opcReader } from '../../../src/core/run.ts'
import { Numbering } from '../../../src/formats/docx/numbering.ts'
import { readDocx } from '../../../src/formats/docx/read.ts'
import { StoryReader } from '../../../src/formats/docx/story.ts'
import { StyleSheet } from '../../../src/formats/docx/styles.ts'
import type { WordprocSink } from '../../../src/formats/wordproc/builder.ts'
import { parseXml } from '../../../src/xml/parse.ts'
import { asFailure, asSuccess, ctx, enc } from '../../helpers/common.ts'
import { buildDocx, DOCX_REL, type DocxSpec, docxFiles, w } from '../../helpers/docx.ts'
import { SMARTART_REL_ID } from '../../helpers/pptx.ts'
import { extractWith, readDocument } from '../../helpers/read.ts'

const read = async (spec: DocxSpec, opts?: ExtractOptions) => asSuccess(await readDocument(spec, opts))
const texts = async (spec: DocxSpec, opts?: ExtractOptions) => (await read(spec, opts)).blocks.map((b) => b.text)

const txbx = (paras: string) => `<w:txbxContent>${paras}</w:txbxContent>`
const wps = (paras: string) =>
  `<a:graphic><a:graphicData uri="http://schemas.microsoft.com/office/word/2010/wordprocessingShape"><wps:wsp><wps:txbx>${txbx(paras)}</wps:txbx><wps:bodyPr/></wps:wsp></a:graphicData></a:graphic>`
const vml = (paras: string) =>
  `<w:pict><v:shape id="s1" type="#_x0000_t202"><v:textbox>${txbx(paras)}</v:textbox></v:shape></w:pict>`
const anchored = (graphic: string) =>
  `<w:drawing><wp:anchor><wp:docPr id="1" name="Kutu"/>${graphic}</wp:anchor></w:drawing>`
const both = (paras: string) =>
  `<w:r><mc:AlternateContent><mc:Choice Requires="wps">${anchored(wps(paras))}</mc:Choice><mc:Fallback>${vml(paras)}</mc:Fallback></mc:AlternateContent></w:r>`

it('a text box written as wps Choice and VML Fallback appears once, after its anchor (Review Focus 1)', async () => {
  const r = await read({ body: w.p(w.r('Çapa ') + both(w.para('Kutu metni')) + w.r('devam')) + w.para('Sonraki') })
  expect(r.blocks.map((b) => b.text)).toEqual(['Çapa devam', 'Kutu metni', 'Sonraki'])
})
it('reads the Fallback of a text box whose Choice requires a namespace outside Office (DOCX-23)', async () => {
  const run = `<w:r><mc:AlternateContent><mc:Choice xmlns:v9="urn:vendor:future" Requires="v9">${anchored(wps(w.para('Gelecek')))}</mc:Choice><mc:Fallback>${vml(w.para('Eski kutu'))}</mc:Fallback></mc:AlternateContent></w:r>`
  expect(await texts({ body: w.p(w.r('Çapa') + run) })).toEqual(['Çapa', 'Eski kutu'])
})
it('reads a VML-only text box once', async () => {
  expect(
    (await read({ body: w.p(`${w.r('Eski')}<w:r>${vml(w.para('VML kutusu'))}</w:r>`) })).blocks.map((b) => b.text),
  ).toEqual(['Eski', 'VML kutusu'])
})
it('reads each text box of a group once (Review Focus 1)', async () => {
  const shape = (t: string) => `<wps:wsp><wps:txbx>${txbx(w.para(t))}</wps:txbx><wps:bodyPr/></wps:wsp>`
  const group = `<a:graphic><a:graphicData uri="http://schemas.microsoft.com/office/word/2010/wordprocessingGroup"><wpg:wgp>${shape('Bir')}${shape('İki')}</wpg:wgp></a:graphicData></a:graphic>`
  const r = await read({
    body: w.p(
      `<w:r><mc:AlternateContent><mc:Choice Requires="wpg">${anchored(group)}</mc:Choice><mc:Fallback>${vml(w.para('Bir') + w.para('İki'))}</mc:Fallback></mc:AlternateContent></w:r>${w.r('Çapa')}`,
    ),
  })
  expect(r.blocks.map((b) => b.text)).toEqual(['Çapa', 'Bir', 'İki'])
})
it('appends a text box in a table cell to the cell text', async () => {
  const r = await read({ body: w.tbl(w.tr(w.tc(w.p(w.r('Hücre') + both(w.para('kutu'))))), 1) })
  expect(r.blocks[0]?.kind === 'table' && r.blocks[0].rows).toEqual([['Hücre\nkutu']])
})
it('turns equations into linear text (DOCX-23, DOCX-24)', async () => {
  const frac = '<m:f><m:num><m:r><m:t>a</m:t></m:r></m:num><m:den><m:r><m:t>b</m:t></m:r></m:den></m:f>'
  const sup = '<m:sSup><m:e><m:r><m:t>x</m:t></m:r></m:e><m:sup><m:r><m:t>2</m:t></m:r></m:sup></m:sSup>'
  const deleted = '<w:del w:id="1" w:author="a"><m:r><m:t>9</m:t></m:r></w:del>'
  const body =
    w.p(`${w.r('Oran ')}<m:oMath>${frac}</m:oMath>`) +
    w.p(`<m:oMathPara><m:oMath>${sup}${deleted}</m:oMath><m:oMath><m:r><m:t>y</m:t></m:r></m:oMath></m:oMathPara>`)
  expect((await read({ body })).blocks.map((b) => b.text)).toEqual(['Oran (a)/(b)', 'x^(2) y'])
})
it('reads SmartArt like a text box: drawing text first, data model otherwise (DOCX-36)', async () => {
  const frame = `<w:r><w:drawing><wp:inline><a:graphic><a:graphicData uri="http://schemas.openxmlformats.org/drawingml/2006/diagram"><dgm:relIds r:dm="${SMARTART_REL_ID.dm}" r:lo="${SMARTART_REL_ID.lo}" r:qs="${SMARTART_REL_ID.qs}" r:cs="${SMARTART_REL_ID.cs}"/></a:graphicData></a:graphic></wp:inline></w:drawing></w:r>`
  const fromDrawing = await read({
    body: w.p(w.r('Şema') + frame) + w.para('son'),
    smartArt: { data: [{ type: 'doc' }, { text: 'veri' }], cxn: [{ src: 0, dest: 1 }], drawing: ['Adım 1', 'Adım 2'] },
  })
  expect([fromDrawing.blocks.map((b) => b.text), fromDrawing.warnings]).toEqual([
    ['Şema', 'Adım 1', 'Adım 2', 'son'],
    [],
  ])
  const fromData = await read({
    body: w.p(frame),
    smartArt: {
      data: [{ type: 'doc' }, { text: 'Bir' }, { text: 'İki' }],
      cxn: [
        { src: 0, dest: 1, srcOrd: 0 },
        { src: 0, dest: 2, srcOrd: 1 },
      ],
    },
  })
  expect(fromData.blocks.map((b) => b.text)).toEqual(['Bir', 'İki'])
})
it('warns once per part and kind for charts and OLE objects, without placeholders (DOCX-37)', async () => {
  const chart = (uri: string) =>
    `<w:r><w:drawing><wp:inline><a:graphic><a:graphicData uri="${uri}"><c:chart r:id="rIdX"/></a:graphicData></a:graphic></wp:inline></w:drawing></w:r>`
  const ole =
    '<w:r><w:object><v:shape id="o1"/><o:OLEObject Type="Embed" ProgID="Excel.Sheet.12" ShapeID="o1" r:id="rIdY"/></w:object></w:r>'
  const body =
    w.p(
      w.r('Grafik') +
        chart('http://schemas.openxmlformats.org/drawingml/2006/chart') +
        chart('http://schemas.microsoft.com/office/drawing/2014/chartex'),
    ) + w.p(ole + ole)
  const r = await read({ body })
  expect(r).toMatchObject({ status: 'ok', text: 'Grafik' })
  expect(r.warnings).toEqual([
    {
      code: 'UNSUPPORTED_CONTENT',
      message: 'Charts are not extracted',
      part: 'word/document.xml',
      kind: 'chart',
      count: 2,
    },
    {
      code: 'UNSUPPORTED_CONTENT',
      message: 'Embedded OLE objects are not extracted',
      part: 'word/document.xml',
      kind: 'ole',
      count: 2,
    },
  ])
})

describe('choices the rules leave open', () => {
  const vanish = '<w:vanish/>'
  const box = (paras: string, rPr = '') => `<w:r>${rPr === '' ? '' : `<w:rPr>${rPr}</w:rPr>`}${vml(paras)}</w:r>`
  const frame = (rPr = '', dm: string = SMARTART_REL_ID.dm) =>
    `<w:r>${rPr === '' ? '' : `<w:rPr>${rPr}</w:rPr>`}<w:drawing><wp:inline><a:graphic><a:graphicData uri="http://schemas.openxmlformats.org/drawingml/2006/diagram"><dgm:relIds r:dm="${dm}"/></a:graphicData></a:graphic></wp:inline></w:drawing></w:r>`
  const smartArt = {
    data: [{ type: 'doc' }, { text: 'Bir' }, { text: 'İki' }],
    cxn: [
      { src: 0, dest: 1 },
      { src: 0, dest: 2 },
    ],
  }
  const chart = (rPr = '') =>
    `<w:r>${rPr === '' ? '' : `<w:rPr>${rPr}</w:rPr>`}<w:drawing><wp:inline><a:graphic><a:graphicData uri="http://schemas.openxmlformats.org/drawingml/2006/chart"><c:chart r:id="rIdX"/></a:graphicData></a:graphic></wp:inline></w:drawing></w:r>`
  const sdt = (pr: string, content: string) =>
    `<w:sdt><w:sdtPr>${pr}</w:sdtPr><w:sdtContent>${content}</w:sdtContent></w:sdt>`
  const placeholder = '<w:showingPlcHdr/>'
  const fld = (type: string) => `<w:r><w:fldChar w:fldCharType="${type}"/></w:r>`
  const instr = (t: string) => `<w:r><w:instrText xml:space="preserve">${t}</w:instrText></w:r>`
  /** The texts and the hidden paragraph count with include.hidden off, then on. */
  const both = async (spec: DocxSpec) =>
    Promise.all(
      [false, true].map(async (hidden) => {
        const r = await read(spec, { include: { hidden } })
        return [r.blocks.map((b) => b.text), r.hidden.paragraphs, r.warnings.map((x) => x.kind)]
      }),
    )

  it('a hidden run hides the text boxes, SmartArt and charts in it, whatever their own properties (Word hides its content)', async () => {
    const off = '<w:vanish w:val="0"/>'
    const body =
      w.p(w.r('a') + box(w.para('kutu') + w.p(w.r('açık', off)), vanish)) +
      w.p(w.r('b') + frame(vanish) + chart(vanish)) +
      w.p(w.r('c') + box(w.para('görünür kutu')) + chart()) +
      // A checkbox with no content run: its w:sdtPr/w:rPr shows it, the hidden run around its box hides it.
      w.p(w.r('d') + box(sdt(`<w:rPr>${off}</w:rPr><w14:checkbox/>`, ''), vanish))
    expect(await both({ body, smartArt })).toEqual([
      [['a', 'b', 'c', 'görünür kutu', 'd'], 5, ['chart']],
      [['a', 'kutu', 'açık', 'b', 'Bir', 'İki', 'c', 'görünür kutu', 'd', '☐'], 5, ['chart']],
    ])
    const r = await read({ body: w.p(chart(vanish)) }, { include: { hidden: true } })
    expect(r.warnings).toMatchObject([{ kind: 'chart', count: 1 }])
  })
  it('a hidden paragraph style hides the text boxes of its runs; a text box paragraph is decided by its own style too', async () => {
    const styles =
      w.style('paragraph', 'GizliP', `<w:rPr>${vanish}</w:rPr>`) +
      w.style('paragraph', 'Kutu', '<w:rPr><w:vanish w:val="0"/></w:rPr>')
    const body =
      w.p(box(w.para('kutu', '<w:pStyle w:val="Kutu"/>')), '<w:pStyle w:val="GizliP"/>') +
      w.p(box(w.para('gizli', '<w:pStyle w:val="GizliP"/>')) + w.r('dış'))
    expect(await both({ styles, body })).toEqual([
      [['dış'], 2, []],
      [['kutu', 'dış', 'gizli'], 2, []],
    ])
  })
  it("a block checkbox in a text box is a paragraph of its own in the box; an inline one goes to its paragraph's text", async () => {
    const check = (content: string) => sdt('<w14:checkbox><w14:checked w14:val="1"/></w14:checkbox>', content)
    const body = w.p(w.r('Çapa') + box(check(w.para('☒')) + w.p(w.r('seçim ') + check(w.r('☒')))) + w.r(' devam'))
    expect(await texts({ body })).toEqual(['Çapa devam', '☒', 'seçim ☒'])
  })
  it('text boxes nest, each after its own anchor; a box where blocks go waits for the next paragraph', async () => {
    const inner = box(w.para('iç kutu'))
    const body =
      w.p(w.r('dış') + box(w.p(w.r('kutu 1') + inner) + w.para('kutu 2'))) +
      w.para('sonra') +
      txbx(w.para('serbest kutu')) +
      w.para('bağlayan')
    expect(await texts({ body })).toEqual(['dış', 'kutu 1', 'iç kutu', 'kutu 2', 'sonra', 'bağlayan', 'serbest kutu'])
  })
  it('a heading in a text box is a heading and changes the heading stack when it is placed', async () => {
    const styles = w.style('paragraph', 'B1', '<w:name w:val="heading 1"/>')
    const r = await read({
      styles,
      body: w.p(w.r('önce') + box(w.para('Kutu başlığı', '<w:pStyle w:val="B1"/>'))) + w.para('sonra'),
    })
    expect(r.blocks.map((b) => [b.kind, b.text, b.path])).toEqual([
      ['paragraph', 'önce', []],
      ['heading', 'Kutu başlığı', []],
      ['paragraph', 'sonra', ['Kutu başlığı']],
    ])
  })
  it('text boxes and SmartArt are not read where text is not: a placeholder, a field instruction, a deleted run, a table outside its cells', async () => {
    const hidden = (t: string) => box(w.para(`gizli ${t}`))
    const body =
      w.p(sdt(placeholder, hidden('yer tutucu') + frame())) +
      w.p(fld('begin') + instr(' REF x ') + hidden('talimat') + fld('separate') + w.r('sonuç') + fld('end')) +
      w.p(`<w:del w:id="1" w:author="a">${hidden('silinen')}</w:del>`) +
      w.tbl(`<w:r>${vml(w.para('gizli tablo'))}</w:r>${w.tr(w.tc(w.para('hücre')))}`, 1) +
      w.p(frame())
    const r = await read({ body, smartArt })
    expect(r.text).not.toContain('gizli')
    // The placeholder's frame claimed the diagram: the later frame naming it plays nothing.
    expect(r.blocks.map((b) => (b.kind === 'table' ? b.rows : b.text))).toEqual(['sonuç', [['hücre']]])
    expect(r.hidden.paragraphs).toBe(0)
  })
  it('reads adversarial text box shapes without error, every box closed', async () => {
    const shapes = [
      txbx(txbx(w.para('kutuda kutu'))),
      w.tbl(w.tr(w.tc(txbx(w.para('hücrede')) + w.para('hücre'))), 1),
      w.tbl(w.tr(txbx(w.para('satırda')) + w.tc(w.para('h'))), 1),
      w.p(box(w.tbl(w.tr(w.tc(w.p(w.r('h') + box(w.para('hücre kutusu'))))), 1))),
      w.p(`<m:oMath><m:r>${box(w.para('denklemde'))}<m:t>x</m:t></m:r></m:oMath>`),
      w.p(box(sdt('', w.para('denetimde')) + w.tbl(w.tr(sdt(placeholder, w.tc(w.para('gizli')))), 1))),
      w.p(`<w:r><w:pict>${txbx(w.p(`${w.r('a')}<w:r><w:pict>${txbx('')}</w:pict></w:r>`))}</w:pict></w:r>`),
    ]
    for (const body of shapes) {
      const r = await readDocument({ body })
      expect(r.status, body).not.toBe('failed')
      expect(asSuccess(r).text).not.toContain('gizli')
    }
  })
  it('equations: a space only between equations of an equation paragraph that give text; none outside a paragraph or where text is not written', async () => {
    const math = (t: string) => `<m:oMath>${t === '' ? '' : `<m:r><m:t>${t}</m:t></m:r>`}</m:oMath>`
    const body =
      w.p(`<m:oMathPara>${math('a')}${math('')}<m:oMathParaPr/>${math('b')}</m:oMathPara>${math('c')}`) +
      math('gizli dışarıda') +
      w.p(sdt(placeholder, math('gizli yer tutucu')) + fld('begin') + math('gizli talimat') + fld('end') + w.r('son')) +
      w.tbl(w.tr(w.tc(w.p(math('h')))), 1) +
      // An equation of a text box in the equation paragraph is the box paragraph's, not one of the paragraph's.
      w.p(`${w.r('x')}<m:oMathPara>${box(w.p(math('k')))}${math('d')}${math('e')}</m:oMathPara>`)
    const r = await read({ body })
    expect(r.blocks.map((b) => (b.kind === 'table' ? b.rows : b.text))).toEqual(['a bc', 'son', [['h']], 'xd e', 'k'])
  })
  it("an equation is hidden as text outside a run is: by its paragraph's style", async () => {
    const styles = w.style('paragraph', 'GizliP', `<w:rPr>${vanish}</w:rPr>`)
    const math = '<m:oMath><m:r><m:t>x</m:t></m:r></m:oMath>'
    const shown = '<w:vanish w:val="0"/>'
    const body = w.p(w.r('a', shown) + math, `<w:pStyle w:val="GizliP"/><w:rPr>${shown}</w:rPr>`) + w.para('b')
    expect(await both({ styles, body })).toEqual([
      [['a', 'b'], 1, []],
      [['ax', 'b'], 1, []],
    ])
  })
  it('an OLE object warns once, whatever marks it; an object that is not OLE (an ActiveX control) does not', async () => {
    const object = (inner: string) => `<w:r><w:object><v:shape id="o"/>${inner}</w:object></w:r>`
    const body =
      w.p(object('<o:OLEObject Type="Embed" ProgID="Word.Document.12"/><w:objectEmbed r:id="rIdA"/>')) +
      w.p(object('<w:objectLink r:id="rIdB" w:updateMode="always"/>')) +
      // An OLE graphic in the object is the object's own.
      w.p(
        object(
          '<w:drawing><wp:inline><a:graphic><a:graphicData uri="http://schemas.openxmlformats.org/presentationml/2006/ole"/></a:graphic></wp:inline></w:drawing><w:objectEmbed r:id="rIdE"/>',
        ),
      ) +
      w.p(object('<w:control r:id="rIdC" w:name="CheckBox1"/>')) +
      w.p(`<w:r><w:object>${vml(w.p(w.r('kutu') + object('<w:objectEmbed r:id="rIdD"/>')))}</w:object></w:r>`) +
      w.p(object('<o:OLEObject Type="Embed"/>').replace('<w:r>', `<w:r><w:rPr>${vanish}</w:rPr>`)) +
      w.p(sdt(placeholder, object('<o:OLEObject Type="Embed"/>')))
    const r = await read({ body })
    expect([r.text, r.warnings]).toEqual([
      'kutu',
      [
        {
          code: 'UNSUPPORTED_CONTENT',
          message: 'Embedded OLE objects are not extracted',
          part: 'word/document.xml',
          kind: 'ole',
          count: 4,
        },
      ],
    ])
  })
  it('a SmartArt diagram plays once, at its first frame; a frame naming no diagram writes nothing; in a cell it ends the cell text', async () => {
    const body =
      w.p(w.r('a') + frame() + frame()) + w.p(frame('', 'rIdYok')) + w.tbl(w.tr(w.tc(w.p(w.r('h') + frame()))), 1)
    expect(await texts({ body, smartArt })).toEqual(['a', 'Bir', 'İki', 'h'])
    const cell = await read({ body: w.tbl(w.tr(w.tc(w.p(frame()) + w.para('hücre'))), 1), smartArt })
    expect(cell.blocks[0]?.kind === 'table' && cell.blocks[0].rows).toEqual([['\nhücre\nBir\nİki']])
  })
  it('a SmartArt data part that cannot be read is skipped before the body; a relationship to a missing part gives nothing', async () => {
    const broken = await read({ body: w.p(w.r('a') + frame()), smartArt: { rawData: '<dgm:dataModel' } })
    expect(broken).toMatchObject({
      status: 'partial',
      text: 'a',
      warnings: [{ code: 'PART_SKIPPED', part: 'word/diagrams/data1.xml' }],
    })
    const rels = [{ id: 'rIdYok', type: DOCX_REL.diagramData, target: 'diagrams/yok.xml' }]
    expect(await read({ body: w.p(w.r('a') + frame('', 'rIdYok')), rels })).toMatchObject({
      status: 'partial',
      text: 'a',
    })
  })
  it('a paragraph in a cell holds its text as a cell does, so line breaks a cell line makes one space cut nothing early', async () => {
    const p = w.p(`<w:r><w:t>a</w:t>${'<w:br/>'.repeat(20)}<w:t>bcd</w:t></w:r>`)
    // What the output needs: 'a bcd' and the 19 line breaks its line does not show (decision 13).
    const r = await read({ body: w.tbl(w.tr(w.tc(p)), 1) }, { limits: { maxOutputChars: 24 } })
    expect([r.status, r.text, r.warnings]).toEqual(['ok', 'a bcd', []])
  })
  it("equations read tracked insertions, content controls and other wrappers through: what they hold is the equation's (D02)", async () => {
    const m = (t: string) => `<m:r><m:t>${t}</m:t></m:r>`
    const ins = (x: string) => `<w:ins w:id="2" w:author="x">${x}</w:ins>`
    const fraction = `<m:f><m:num>${m('a')}</m:num><m:den>${m('b')}</m:den></m:f>`
    const math = (x: string) => w.p(`<m:oMath>${x}</m:oMath>`)
    const body =
      math(m('a') + ins(m('b') + m('c'))) +
      math(m('x=') + ins(fraction + m('c'))) +
      math(
        `<w:moveTo w:id="3" w:author="x">${m('d')}${m('e')}</w:moveTo>${sdt('<w:alias w:val="d"/>', m('f') + m('g'))}`,
      ) +
      math(
        `<w:customXml w:element="x">${m('h')}<w:smartTag w:element="y">${m('i')}${m('j')}</w:smartTag></w:customXml>`,
      ) +
      math(
        `<m:r><w:rPr><w:b/></w:rPr><m:t>k</m:t></m:r><w:del w:id="4" w:author="x">${m('silinen')}</w:del>${m('l')}`,
      ) +
      w.p(`<m:oMathPara><m:oMath>${ins(m('m') + m('n'))}</m:oMath><m:oMath>${m('o')}</m:oMath></m:oMathPara>`)
    expect(await texts({ body })).toEqual(['abc', 'x=(a)/(b)c', 'defg', 'hij', 'kl', 'mn o'])
  })
  it("a placeholder in an equation is not read; a checkbox there gives its state as the equation's text; a placeholder around one keeps it quiet", async () => {
    const m = (t: string) => `<m:r><m:t>${t}</m:t></m:r>`
    const math = (x: string) => w.p(`<m:oMath>${x}</m:oMath>`)
    const check = (checked: string) =>
      `<w14:checkbox>${checked === '' ? '' : `<w14:checked w14:val="${checked}"/>`}</w14:checkbox>`
    const body =
      math(m('x=') + sdt(placeholder, m('Type here'))) +
      math(m('y') + sdt(check(''), m('☒'))) +
      math(m('z') + sdt(check('1'), m('☐')) + m('w')) +
      // A placeholder that is off, a control with neither: read through.
      math(sdt('<w:showingPlcHdr w:val="0"/>', m('a')) + sdt('<w:alias w:val="b"/>', m('b'))) +
      // Inside a placeholder, a checkbox gives nothing, as outside equations.
      math(m('k') + sdt(placeholder, sdt(check('1'), m('x')))) +
      w.p(w.r('önce ') + sdt(placeholder, `<m:oMath>${m('gizli')}</m:oMath>`))
    expect(await texts({ body })).toEqual(['x=', 'y☐', 'z☒w', 'ab', 'k', 'önce'])
  })
  it('a text box has fields of its own: those it leaves open end with it, those around it go on after it', async () => {
    const body =
      w.p(w.r('a ') + box(w.p(fld('begin') + instr(' X ') + w.r('k')) + w.para('kutu sonra')) + w.r('görünmeli')) +
      w.para('sonraki') +
      // The result of a field around the box shows it; an end in the box does not end that field.
      w.p(
        fld('begin') +
          instr(' REF x ') +
          fld('separate') +
          w.r('sonuç') +
          box(w.p(fld('end') + w.r('kutu'))) +
          w.r(' devam') +
          fld('end') +
          w.r(' son'),
      ) +
      // In the instruction of a field around it, a box's text is not written, whatever its own fields show.
      w.p(
        fld('begin') +
          instr(' REF y ') +
          box(w.p(fld('begin') + instr(' PAGE ') + fld('separate') + w.r('gizli') + fld('end'))) +
          fld('separate') +
          w.r('s') +
          fld('end'),
      )
    expect(await texts({ body })).toEqual(['a görünmeli', 'sonraki', 'sonuç devam son', 'kutu', 's'])
    // The fields open around a box count towards the limit with its own.
    const deep = (n: number) => w.p(fld('begin').repeat(6) + box(w.p(fld('begin').repeat(n))))
    expect((await read({ body: deep(6) }, { limits: { maxXmlDepth: 12 } })).status).toBe('empty')
    expect(asFailure(await readDocument({ body: deep(7) }, { limits: { maxXmlDepth: 12 } })).error).toMatchObject({
      code: 'LIMIT_EXCEEDED',
      limit: 'maxXmlDepth',
    })
  })
  it('a text box in a cell whose text is hidden or not written adds no line to the cell; the hidden paragraphs count', async () => {
    const cell = (content: string) => w.tbl(w.tr(w.tc(w.p(w.r('h') + content + box(w.para('kutu'))))), 1)
    const rows = async (body: string, hidden = false) => {
      const r = await read({ body, smartArt }, { include: { hidden } })
      return [r.blocks.map((b) => (b.kind === 'table' ? b.rows : b.text)), r.hidden.paragraphs]
    }
    // A hidden box, hidden SmartArt, a box in a field instruction.
    expect(await rows(cell(box(w.para('x') + w.para('y'), vanish)))).toEqual([[[['h\nkutu']]], 2])
    expect(await rows(cell(box(w.para('x') + w.para('y'), vanish)), true)).toEqual([[[['h\nx\ny\nkutu']]], 2])
    expect(await rows(cell(frame(vanish)))).toEqual([[[['h\nkutu']]], 2])
    expect(await rows(cell(fld('begin') + instr(' REF x ') + box(w.para('talimat')) + fld('end')))).toEqual([
      [[['h\nkutu']]],
      0,
    ])
  })
  it('a heading with text on both sides of a text box keeps all its text; the box follows it', async () => {
    const styles = w.style('paragraph', 'B1', '<w:name w:val="heading 1"/>')
    const body = w.p(w.r('Baş ') + box(w.para('kutu')) + w.r('lık'), '<w:pStyle w:val="B1"/>') + w.para('sonra')
    const r = await read({ styles, body })
    expect(r.blocks.map((b) => [b.kind, b.text, b.path])).toEqual([
      ['heading', 'Baş lık', []],
      ['paragraph', 'kutu', ['Baş lık']],
      ['paragraph', 'sonra', ['Baş lık']],
    ])
  })
  it('bounds the text of a nested paragraph together with the paragraphs it is in: a text box paragraph, a malformed one (spec §5.2, §9)', async () => {
    const paragraphs = async (body: string, maxChars: number) => {
      const out: string[] = []
      const ignore = () => {}
      const sink: WordprocSink = {
        paragraph: (text) => out.push(text),
        beginTable: ignore,
        beginRow: ignore,
        beginCell: ignore,
        coveredCell: ignore,
        skipCells: ignore,
        endCell: ignore,
        endRow: ignore,
        endTable: ignore,
        beginTextBox: ignore,
        endTextBox: ignore,
      }
      const env = {
        part: 'word/document.xml',
        root: 'document',
        maxChars,
        maxDepth: 32,
        maxCells: 1000,
        styles: StyleSheet.EMPTY,
        numbering: Numbering.EMPTY,
        includeHidden: false,
        sectionKind: () => undefined,
        smartArt: new Map(),
        warn: ignore,
        skipped: ignore,
        chunks: new Map(),
        stop: (): never => {
          throw new Error('No altChunk is played here')
        },
      } as const
      async function* one() {
        yield enc(docxFiles({ body })['word/document.xml'] as string)
      }
      await parseXml(one(), new StoryReader(sink, env), ctx(), 'word/document.xml')
      return out
    }
    // In a box, after the anchor in the output: only what the anchor's text leaves (and one character to report a cut).
    expect(await paragraphs(w.p(w.r('abcdefghij') + box(w.para('klmnop')) + w.r('z')), 10)).toEqual([
      'k',
      'abcdefghijz',
    ])
    expect(await paragraphs(w.p(w.r('abcde') + box(w.p(w.r('fgh') + box(w.para('ijklmnop'))))), 10)).toEqual([
      'ijk',
      'fgh',
      'abcde',
    ])
    // Before the paragraph around it in the output (directly in it, in a table in it): bounded the same way, so the
    // output is cut earlier than it could be (the text held around it still comes after it), with its warning.
    const link = `<w:hyperlink>${w.para('klmnopqrst')}</w:hyperlink>`
    expect(await paragraphs(w.p(w.r('abcdefghij') + link), 10)).toEqual(['k', 'abcdefghij'])
    const table = w.tbl(w.tr(w.tc(w.para('klmnopqrst'))), 1)
    expect(await paragraphs(w.p(w.r('abcdefghij') + table), 10)).toEqual(['k', 'abcdefghij'])
    const cut = await read({ body: w.p(w.r('abcdefghij') + link) }, { limits: { maxOutputChars: 10 } })
    expect([cut.status, cut.text, cut.warnings.map((x) => x.code)]).toEqual(['partial', 'k', ['OUTPUT_TRUNCATED']])
    // Nested to any depth (malformed `w:p` in `w:hyperlink` in `w:p`...): at most the limit and one character each.
    const nest = (n: number): string =>
      n === 0 ? w.para('abcdefghij') : w.p(`${w.r('abcdefghij')}<w:hyperlink>${nest(n - 1)}</w:hyperlink>`)
    const deep = await paragraphs(nest(12), 10)
    expect(deep).toEqual([...Array<string>(12).fill('a'), 'abcdefghij'])
    expect(deep.join('').length).toBeLessThanOrEqual(10 + 13)
  })
})

it('yields for each diagram relationship, so a timer-based abort fires while 20k of them name one missing part', async () => {
  const controller = new AbortController()
  const reason = new Error('timeout')
  const rels = Array.from({ length: 20_000 }, (_, k) => ({
    id: `rId${k + 1}`,
    type: DOCX_REL.diagramData,
    target: 'diagrams/missing.xml',
  }))
  let timer = false
  let lookups = 0 // the main part's relationships looked up once the timer is set: one per diagram read after it
  const result = extractWith(
    {
      docx: opcReader((pkg, mainPart, out) => {
        const parse = pkg.parse.bind(pkg)
        vi.spyOn(pkg, 'parse').mockImplementation((part, handler) => {
          // A timer that fires at the next macrotask, set at the first attempt at the missing part.
          if (part === 'word/diagrams/missing.xml' && !timer) {
            timer = true
            setTimeout(() => controller.abort(reason), 0)
          }
          return parse(part, handler)
        })
        const read = pkg.rels.bind(pkg)
        vi.spyOn(pkg, 'rels').mockImplementation((part) => {
          if (timer) lookups++
          return read(part)
        })
        // A scheduler whose slice is always over: every tick yields to a macrotask, then checks the signal.
        const { scheduler } = pkg.ctx
        vi.spyOn(scheduler, 'tick').mockImplementation(async () => {
          scheduler.check()
          await new Promise<void>((resolve) => setTimeout(resolve, 0))
          scheduler.check()
        })
        return readDocx(pkg, mainPart, out)
      }),
    },
    buildDocx({ body: w.para('x'), rels }),
    { signal: controller.signal },
  )
  await expect(result).rejects.toBe(reason)
  // Each relationship attempts the missing part again (see claim): the next one's read yields before it reads anything.
  expect(lookups).toBe(0)
})

const picture =
  '<w:drawing><wp:inline><wp:docPr id="1" name="Tarama"/><a:graphic>' +
  '<a:graphicData uri="http://schemas.openxmlformats.org/drawingml/2006/picture"><pic:pic><pic:blipFill>' +
  '<a:blip r:embed="rIdImg"/></pic:blipFill></pic:pic></a:graphicData></a:graphic></wp:inline></w:drawing>'
const IMAGES = (count: number) => [
  { code: 'UNSUPPORTED_CONTENT', message: 'Images are not extracted', part: 'word/document.xml', kind: 'image', count },
]
it('a document of pictures only is partial and counts them; with text there is no image warning', async () => {
  const vmlPicture = '<w:pict><v:shape><v:imagedata r:id="rIdImg"/></v:shape></w:pict>'
  const scanned = await read({
    body: w.p(`<w:r>${picture}</w:r>`) + w.p(`<w:r>${picture}</w:r>`) + w.p(`<w:r>${vmlPicture}</w:r>`),
  })
  expect([scanned.status, scanned.text, scanned.warnings]).toEqual(['partial', '', IMAGES(3)])
  // Review Focus 5: a picture beside text is not reported.
  const mixed = await read({ body: w.para('Şekil 1') + w.p(`<w:r>${picture}</w:r>`) })
  expect([mixed.status, mixed.warnings]).toEqual(['ok', []])
})
it('a picture in a hidden run is counted only with include.hidden; the preview picture of an OLE object never is', async () => {
  const hidden = { body: w.p(`<w:r><w:rPr><w:vanish/></w:rPr>${picture}</w:r>`) }
  expect([(await read(hidden)).status, (await read(hidden)).warnings]).toEqual(['empty', []])
  expect((await read(hidden, { include: { hidden: true } })).warnings).toEqual(IMAGES(1))
  const ole = await read({
    body: w.p(
      '<w:r><w:object><v:shape><v:imagedata r:id="rIdImg"/></v:shape><o:OLEObject r:id="rIdOle"/></w:object></w:r>',
    ),
  })
  expect(ole.warnings.map((x) => x.kind)).toEqual(['ole'])
})

const sp = (...paras: string[]) =>
  '<a:sp><a:nvSpPr><a:cNvPr id="2" name="K"/><a:cNvSpPr/></a:nvSpPr><a:spPr/><a:txBody><a:bodyPr/>' +
  `${paras.map((t) => `<a:p><a:r><a:t>${t}</a:t></a:r></a:p>`).join('')}</a:txBody></a:sp>`
const canvas =
  '<w:drawing><wp:inline><wp:docPr id="7" name="Tuval"/><a:graphic>' +
  '<a:graphicData uri="http://schemas.openxmlformats.org/drawingml/2006/lockedCanvas">' +
  '<lc:lockedCanvas xmlns:lc="http://schemas.openxmlformats.org/drawingml/2006/lockedCanvas">' +
  `${sp('Başvuru alındı', 'ikinci satır')}${sp('Onay')}</lc:lockedCanvas></a:graphicData></a:graphic></wp:inline></w:drawing>`

it('reads the text of the DrawingML shapes of a locked canvas as text boxes (DOCX-13)', async () => {
  const r = await read({ body: w.p(`${w.r('Akış:')}<w:r>${canvas}</w:r>`) + w.para('Sonra') })
  expect([r.blocks.map((b) => b.text), r.warnings]).toEqual([
    ['Akış:', 'Başvuru alındı', 'ikinci satır', 'Onay', 'Sonra'],
    [],
  ])
})
it('a locked canvas is hidden with its run, joins the text of its cell, and is not read in a field instruction', async () => {
  const hidden = { body: w.p(`${w.r('Akış:')}<w:r><w:rPr><w:vanish/></w:rPr>${canvas}</w:r>`) }
  const off = await read(hidden)
  expect([off.blocks.map((b) => b.text), off.hidden.paragraphs]).toEqual([['Akış:'], 3])
  expect(await texts(hidden, { include: { hidden: true } })).toEqual([
    'Akış:',
    'Başvuru alındı',
    'ikinci satır',
    'Onay',
  ])
  const cell = await read({ body: w.tbl(w.tr(w.tc(w.p(`${w.r('Hücre')}<w:r>${canvas}</w:r>`))), 1) })
  expect(cell.blocks[0]?.kind === 'table' && cell.blocks[0].rows).toEqual([
    ['Hücre\nBaşvuru alındı\nikinci satır\nOnay'],
  ])
  const begin = '<w:r><w:fldChar w:fldCharType="begin"/></w:r><w:r><w:instrText> REF x </w:instrText></w:r>'
  const end =
    '<w:r><w:fldChar w:fldCharType="separate"/></w:r><w:r><w:t>sonuç</w:t></w:r><w:r><w:fldChar w:fldCharType="end"/></w:r>'
  expect(await texts({ body: w.p(`${begin}<w:r>${canvas}</w:r>${end}`) })).toEqual(['sonuç'])
})
// Review Focus 1
it('a table in a text box is one paragraph with " | " between its cells, whatever tableText is', async () => {
  const table = w.tbl(w.tr(w.tc(w.para('a')) + w.tc(w.para('b'))) + w.tr(w.tc(w.para('c')) + w.tc(w.para('d'))), 2)
  const body = w.p(`${w.r('Anchor ')}<w:r>${vml(table)}</w:r>`)
  for (const tableText of ['tab', 'pipe', 'csv'] as const)
    expect(
      (await read({ body }, { tableText })).blocks.map((b) => [b.kind, b.text]),
      tableText,
    ).toEqual([
      ['paragraph', 'Anchor'],
      ['paragraph', 'a | b\nc | d'],
    ])
})
