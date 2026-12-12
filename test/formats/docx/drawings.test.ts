import type { ExtractOptions } from '../../../src/api/types.ts'
import { Numbering } from '../../../src/formats/docx/numbering.ts'
import { StoryReader } from '../../../src/formats/docx/story.ts'
import { StyleSheet } from '../../../src/formats/docx/styles.ts'
import type { WordprocSink } from '../../../src/formats/wordproc/builder.ts'
import { parseXml } from '../../../src/xml/parse.ts'
import { asSuccess, ctx, enc } from '../../helpers/common.ts'
import { DOCX_REL, type DocxSpec, docxFiles, w } from '../../helpers/docx.ts'
import { SMARTART_REL_ID } from '../../helpers/pptx.ts'
import { readDocument } from '../../helpers/read.ts'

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
    expect(cell.blocks[0]?.kind === 'table' && cell.blocks[0].rows).toEqual([['hücre\nBir\nİki']])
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
    const r = await read({ body: w.tbl(w.tr(w.tc(p)), 1) }, { limits: { maxOutputChars: 10 } })
    expect([r.status, r.text, r.warnings]).toEqual(['ok', 'a bcd', []])
  })
  it('bounds the text of a text box paragraph together with the paragraphs it is anchored in (spec §5.2, §9)', async () => {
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
        styles: StyleSheet.EMPTY,
        numbering: Numbering.EMPTY,
        includeHidden: false,
        smartArt: new Map(),
        warn: ignore,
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
    // Before the paragraph around it in the output (directly in it, in a table in it): the room that paragraph had.
    const link = `<w:hyperlink>${w.para('klmnopqrst')}</w:hyperlink>`
    expect(await paragraphs(w.p(w.r('abcdefghij') + link), 10)).toEqual(['klmnopqrst', 'abcdefghij'])
    const table = w.tbl(w.tr(w.tc(w.para('klmnopqrst'))), 1)
    expect(await paragraphs(w.p(w.r('abcdefghij') + table), 10)).toEqual(['klmnopqrst', 'abcdefghij'])
  })
})
