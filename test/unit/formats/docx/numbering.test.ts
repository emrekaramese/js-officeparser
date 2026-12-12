import type { DocError } from '../../../../src/api/errors.ts'
import { Numbering, readNumbering } from '../../../../src/formats/docx/numbering.ts'
import { readStyles } from '../../../../src/formats/docx/styles.ts'
import { toSource } from '../../../../src/io/source.ts'
import { openPackage } from '../../../../src/opc/package.ts'
import { readZip } from '../../../../src/zip/archive.ts'
import { ctx } from '../../../helpers/common.ts'
import { buildDocx, w } from '../../../helpers/docx.ts'

const open = async (numbering: string, styles: string) => {
  const c = ctx({ limits: { maxXmlDepth: 32 } })
  const pkg = await openPackage(await readZip(await toSource(buildDocx({ body: '', styles, numbering }), 1e9), c), c)
  return { styles: await readStyles(pkg, 'word/styles.xml'), numbering: await readNumbering(pkg, 'word/numbering.xml') }
}
/** abstractNum `id` (its w:num is id + 1) links to style L<id>, whose numId names the w:num of abstractNum `to`. */
const link = (id: number, to: number) => ({
  numbering: `<w:abstractNum w:abstractNumId="${id}"><w:numStyleLink w:val="L${id}"/></w:abstractNum><w:num w:numId="${id + 1}"><w:abstractNumId w:val="${id}"/></w:num>`,
  styles: w.style('numbering', `L${id}`, `<w:pPr><w:numPr><w:numId w:val="${to + 1}"/></w:numPr></w:pPr>`),
})
const ref = (numId: number) => ({ numId: String(numId), ilvl: 0 })
/** What `f` returns, or the details of the DocError it throws. */
const outcome = (f: () => unknown): unknown => {
  try {
    return { value: f() }
  } catch (err) {
    const { code, message, limit, part } = err as DocError
    return { error: { code, message, limit, part } }
  }
}
const TOO_LONG = {
  error: {
    code: 'LIMIT_EXCEEDED',
    message: 'Numbering style links are longer than maxXmlDepth (32)',
    limit: 'maxXmlDepth',
    part: 'word/numbering.xml',
  },
}
const NONE = { value: undefined }

it('EMPTY has no definitions', async () => {
  const { styles } = await open('', '')
  expect(Numbering.EMPTY.listKind(ref(1), styles)).toBeUndefined()
})
it('a chain over maxXmlDepth throws on every call, whichever chain was resolved first; the shorter ones stay', async () => {
  // A cycle of 32 abstract numberings (0–31), and abstractNum 100 leading into it: 33 in its chain.
  const parts = [...Array.from({ length: 32 }, (_, i) => link(i, (i + 1) % 32)), link(100, 0)]
  const numberingXml = parts.map((p) => p.numbering).join('')
  const stylesXml = parts.map((p) => p.styles).join('')
  for (const prefixFirst of [false, true]) {
    const { numbering, styles } = await open(numberingXml, stylesXml)
    const call = (numId: number) => () => numbering.listKind(ref(numId), styles)
    const calls = prefixFirst ? [101, 1, 101, 17] : [1, 101, 101, 17]
    expect(calls.map((numId) => outcome(call(numId)))).toEqual(
      prefixFirst ? [TOO_LONG, NONE, TOO_LONG, NONE] : [NONE, TOO_LONG, TOO_LONG, NONE],
    )
  }
})
it('the chains it resolved are kept for one style sheet: another one resolves them again', async () => {
  const numbering =
    '<w:abstractNum w:abstractNumId="0"><w:numStyleLink w:val="Stil"/></w:abstractNum>' +
    '<w:abstractNum w:abstractNumId="1"><w:lvl w:ilvl="0"><w:numFmt w:val="bullet"/></w:lvl></w:abstractNum>' +
    '<w:abstractNum w:abstractNumId="2"><w:lvl w:ilvl="0"><w:numFmt w:val="decimal"/></w:lvl></w:abstractNum>' +
    '<w:num w:numId="1"><w:abstractNumId w:val="0"/></w:num><w:num w:numId="2"><w:abstractNumId w:val="1"/></w:num>' +
    '<w:num w:numId="3"><w:abstractNumId w:val="2"/></w:num>'
  const stil = (numId: string) =>
    w.style('numbering', 'Stil', `<w:pPr><w:numPr><w:numId w:val="${numId}"/></w:numPr></w:pPr>`)
  const a = await open(numbering, stil('2'))
  const b = await open(numbering, stil('3'))
  const list = a.numbering
  expect([a.styles, b.styles, a.styles].map((styles) => list.listKind(ref(1), styles))).toEqual([
    { level: 0, ordered: false },
    { level: 0, ordered: true },
    { level: 0, ordered: false },
  ])
})
