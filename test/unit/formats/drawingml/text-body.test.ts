import { StopReading } from '../../../../src/core/result.ts'
import { type DmlParagraph, TextBodyReader } from '../../../../src/formats/drawingml/text-body.ts'
import { parseXml, type XmlHandler } from '../../../../src/xml/parse.ts'
import { ctx, enc } from '../../../helpers/common.ts'

const ROOT_NS =
  'xmlns:a="http://schemas.openxmlformats.org/drawingml/2006/main" ' +
  'xmlns:m="http://schemas.openxmlformats.org/officeDocument/2006/math" ' +
  'xmlns:mc="http://schemas.openxmlformats.org/markup-compatibility/2006"'

/** Parses `<root>` around `xml` and routes the events inside it to a TextBodyReader, as a slide reader would. */
const feed = async (xml: string, onParagraph?: (p: DmlParagraph) => void): Promise<DmlParagraph[]> => {
  const list: DmlParagraph[] = []
  const reader = new TextBodyReader((p) => {
    list.push(p)
    onParagraph?.(p)
  })
  let depth = 0
  const router: XmlHandler = {
    start: (name, attrs) => {
      if (depth++ > 0) reader.start(name, attrs)
    },
    end: (name) => {
      if (--depth > 0) reader.end(name)
    },
    text: (t) => {
      if (depth > 0) reader.text(t)
    },
  }
  async function* one() {
    yield enc(`<root ${ROOT_NS}>${xml}</root>`)
  }
  await parseXml(one(), router, ctx(), 'test.xml')
  return list
}

it('reads runs, fields, breaks, levels and bullets', async () => {
  expect(
    await feed(`<a:p><a:pPr lvl="2"><a:buAutoNum type="arabicPeriod"/></a:pPr><a:r><a:rPr lang="tr"/><a:t>Bir </a:t></a:r><a:fld type="slidenum"><a:t>7</a:t></a:fld><a:br/><a:r><a:t>iki</a:t></a:r></a:p>
    <a:p><a:pPr><a:buNone/></a:pPr><a:r><a:t>düz</a:t></a:r></a:p><a:p><a:pPr lvl="99"/><a:endParaRPr/></a:p>`),
  ).toEqual([
    { text: 'Bir 7\niki', level: 2, bullet: 'autonum' },
    { text: 'düz', level: 0, bullet: 'none' },
    { text: '', level: 8, bullet: undefined },
  ])
})

it('collects equation text from a14:m inside AlternateContent', async () => {
  expect(
    await feed(
      `<a:p><a:r><a:t>Alan: </a:t></a:r><mc:AlternateContent><mc:Choice xmlns:a14="http://schemas.microsoft.com/office/drawing/2010/main" Requires="a14"><a14:m><m:oMathPara><m:oMath><m:r><m:t>π</m:t></m:r><m:sSup><m:e><m:r><m:t>r</m:t></m:r></m:e><m:sup><m:r><m:t>2</m:t></m:r></m:sup></m:sSup></m:oMath></m:oMathPara></a14:m></mc:Choice><mc:Fallback><a:r><a:t>[resim]</a:t></a:r></mc:Fallback></mc:AlternateContent></a:p>`,
    ),
  ).toEqual([{ text: 'Alan: πr^(2)', level: 0, bullet: undefined }])
})

it('joins the equations of one m:oMathPara with a space and appends inline equations as they are', async () => {
  expect(
    await feed(
      '<a:p><m:oMathPara><m:oMathParaPr><m:jc m:val="center"/></m:oMathParaPr>' +
        '<m:oMath><m:r><m:t>x=1</m:t></m:r></m:oMath><m:oMath/><m:oMath><m:r><m:t>y=2</m:t></m:r></m:oMath>' +
        '</m:oMathPara><a:r><a:t>, </a:t></a:r><m:oMath><m:r><m:t>z</m:t></m:r></m:oMath><a:r><a:t>.</a:t></a:r></a:p>',
    ),
  ).toEqual([{ text: 'x=1 y=2, z.', level: 0, bullet: undefined }])
})

it('reads a:buChar and clamps or defaults odd levels', async () => {
  const levels = ['-3', 'abc', ' 4 ', '+5', '2.5', '', '99999999999999999999']
  expect(
    await feed(
      levels
        .map((lvl) => `<a:p><a:pPr lvl="${lvl}"><a:buChar char="•"/></a:pPr><a:r><a:t>x</a:t></a:r></a:p>`)
        .join(''),
    ),
  ).toEqual([0, 0, 4, 5, 0, 0, 8].map((level) => ({ text: 'x', level, bullet: 'char' })))
})

it('takes level and bullet only from the paragraph’s own a:pPr', async () => {
  expect(
    await feed(
      '<a:p><a:fld id="{1}" type="slidenum"><a:rPr/><a:pPr lvl="3"><a:buChar char="-"/></a:pPr><a:t>7</a:t></a:fld></a:p>',
    ),
  ).toEqual([{ text: '7', level: 0, bullet: undefined }])
})

it('ignores text outside paragraphs and inside a:rPr, a:endParaRPr and a:extLst', async () => {
  expect(
    await feed(
      '<a:bodyPr/><a:lstStyle><a:lvl1pPr><a:buChar char="•"/></a:lvl1pPr></a:lstStyle>' +
        '<a:p><a:pPr><a:extLst><a:ext uri="{X}"><a:p><a:r><a:t>ext</a:t></a:r></a:p></a:ext></a:extLst></a:pPr>' +
        '<a:r><a:rPr><a:t>rpr</a:t></a:rPr><a:t>görünür</a:t></a:r><a:endParaRPr><a:t>end</a:t></a:endParaRPr></a:p>' +
        '<a:t>outside</a:t>',
    ),
  ).toEqual([{ text: 'görünür', level: 0, bullet: undefined }])
})

it('reports each paragraph as soon as it ends', async () => {
  const seen: string[] = []
  const stop = feed('<a:p><a:r><a:t>bir</a:t></a:r></a:p><a:p><a:r><a:t>iki</a:t></a:r></a:p>', (p) => {
    seen.push(p.text)
    throw new StopReading()
  })
  await expect(stop).rejects.toBeInstanceOf(StopReading)
  expect(seen).toEqual(['bir'])
})
