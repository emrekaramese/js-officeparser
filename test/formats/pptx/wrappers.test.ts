// Text inside elements of namespaces the reader does not know (D02): slides, notes and SmartArt parts are read
// through unwrapUnknown.
import { asSuccess } from '../../helpers/common.ts'
import { shape, slideXml, smartArtDeck } from '../../helpers/pptx.ts'
import { readDeck } from '../../helpers/read.ts'

const read = readDeck // ExtractResult; narrowed with asSuccess before .hidden is read
const X = 'xmlns:x="urn:example:x"'
const MC = 'xmlns:mc="http://schemas.openxmlformats.org/markup-compatibility/2006"'
/** A text box whose text body holds `body` after its a:bodyPr. */
const sp = (body: string) =>
  '<p:sp><p:nvSpPr><p:cNvPr id="9" name="T"/><p:cNvSpPr txBox="1"/><p:nvPr/></p:nvSpPr><p:spPr/>' +
  `<p:txBody><a:bodyPr/>${body}</p:txBody></p:sp>`

it('reads shapes, paragraphs and runs inside wrappers of unknown namespaces (D02)', async () => {
  const r = await read({
    slides: [
      {
        shapes:
          `<x:wrap ${X}>${shape.textBox(['kutu'])}</x:wrap>` +
          sp(`<x:w ${X}><a:p><a:r><a:t>paragraf</a:t></a:r></a:p></x:w>`) +
          sp(`<a:p><x:w ${X}><a:r><a:t>run</a:t></a:r></x:w></a:p>`),
      },
    ],
  })
  expect([r.status, r.text, r.warnings]).toEqual(['ok', 'kutu\n\nparagraf\n\nrun', []])
})
it('reads a table frame inside an unknown wrapper like the bare one', async () => {
  const t = shape.table([
    ['A1', 'B1'],
    ['A2', 'B2'],
  ])
  const bare = await read({ slides: [{ shapes: t }] })
  const wrapped = await read({ slides: [{ shapes: `<x:wrap ${X}>${t}</x:wrap>` }] })
  expect([wrapped.status, wrapped.text, wrapped.blocks]).toEqual([bare.status, bare.text, bare.blocks])
})
it('counts a hidden shape inside a wrapper as hidden content', async () => {
  const spec = {
    slides: [
      { shapes: `<x:wrap ${X}>${shape.textBox(['gizli'], { hidden: '1' })}</x:wrap>${shape.textBox(['açık'])}` },
    ],
  }
  const off = asSuccess(await read(spec))
  const on = asSuccess(await read(spec, { include: { hidden: true } }))
  expect([off.text, off.hidden.shapes, on.text]).toEqual(['açık', 1, 'gizli\n\naçık'])
})
it('reads the body of a notes slide inside a wrapper', async () => {
  const r = await read({
    slides: [{ shapes: shape.title('Başlık'), notes: `<x:wrap ${X}>${shape.body(['not metni'])}</x:wrap>` }],
  })
  expect(r.text).toBe('Başlık\n\nnot metni')
})
it('reads SmartArt points inside wrappers of the data part', async () => {
  const DGM = 'http://schemas.openxmlformats.org/drawingml/2006/diagram'
  const A = 'http://schemas.openxmlformats.org/drawingml/2006/main'
  const data =
    `<dgm:dataModel xmlns:dgm="${DGM}" xmlns:a="${A}" ${X}><dgm:ptLst>` +
    '<dgm:pt modelId="0" type="doc"><dgm:t><a:p><a:r><a:t></a:t></a:r></a:p></dgm:t></dgm:pt>' +
    '<x:w><dgm:pt modelId="1"><dgm:t><a:p><a:r><a:t>sarılı nokta</a:t></a:r></a:p></dgm:t></dgm:pt></x:w>' +
    '</dgm:ptLst><dgm:cxnLst><dgm:cxn modelId="c0" srcId="0" destId="1" srcOrd="0" destOrd="0"/></dgm:cxnLst>' +
    '</dgm:dataModel>'
  expect((await read(smartArtDeck({ rawData: data }))).text).toBe('sarılı nokta')
})
it('reads one branch of an mc:AlternateContent inside an unknown wrapper', async () => {
  // The parser chooses the branch before the wrapper is seen; the Choice requires an Office namespace, so it is read.
  const P14 = 'xmlns:p14="http://schemas.microsoft.com/office/powerpoint/2010/main"'
  const alt =
    `<x:w ${X}><mc:AlternateContent ${MC} ${P14}><mc:Choice Requires="p14">${shape.textBox(['seçim'])}</mc:Choice>` +
    `<mc:Fallback>${shape.textBox(['yedek'])}</mc:Fallback></mc:AlternateContent></x:w>`
  expect((await read({ slides: [{ shapes: alt }] })).text).toBe('seçim')
})
it('skips the same wrapper when the slide marks its namespace ignorable', async () => {
  const xml = slideXml(`<x:wrap>${shape.textBox(['atlanır'])}</x:wrap>${shape.textBox(['kalır'])}`).replace(
    '<p:sld ',
    `<p:sld ${X} ${MC} mc:Ignorable="x" `,
  )
  expect((await read({ slides: [{ shapes: '' }], extra: { 'ppt/slides/slide1.xml': xml } })).text).toBe('kalır')
})
it('reads the shapes of a SmartArt drawing part inside wrappers', async () => {
  const deck = smartArtDeck({
    data: [{ type: 'doc' }, { text: 'model' }],
    cxn: [{ src: 0, dest: 1 }],
    drawing: ['çizim'],
  })
  const part = 'ppt/diagrams/drawing1.xml'
  const drawing = String(deck.extra?.[part])
    .replace('<dsp:spTree>', `<dsp:spTree><x:w ${X}>`)
    .replace('</dsp:spTree>', '</x:w></dsp:spTree>')
  expect((await read({ ...deck, extra: { ...deck.extra, [part]: drawing } })).text).toBe('çizim')
})
