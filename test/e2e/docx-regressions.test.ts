// Ek A (spec §11): one regression test per DOCX item of the officeparser audit, through the public entry points.
// Every DOCX item (D1–D10, D12) is here; D11 is an XLSX item (XLSX-16) and belongs to Plan 3.

import { extract as extractDocx, extractText as extractDocxText } from '../../src/docx.ts'
import type { ExtractOptions } from '../../src/index.ts'
import { extract, extractText } from '../../src/index.ts'
import { asSuccess } from '../helpers/common.ts'
import { buildDocx, type DocxSpec, w } from '../helpers/docx.ts'
import { heldWhileReading, MiB } from '../helpers/heap.ts'
import { buildPptx, shape } from '../helpers/pptx.ts'

const read = async (spec: DocxSpec) => asSuccess(await extract(buildDocx(spec)))

it('js-officeparser/docx offers extract and extractText only (spec §6)', async () => {
  expect(Object.keys(await import('../../src/docx.ts')).sort()).toEqual(['extract', 'extractText'])
})
it('a DOCX given as bare bytes is read by the root and the docx entry point alike', async () => {
  const doc = buildDocx({ body: w.para('Merhaba') })
  const root = await extract(doc)
  expect([root.status, root.format, root.text]).toEqual(['ok', 'docx', 'Merhaba'])
  expect(await extractDocx(doc)).toEqual(root)
  expect(await extractDocxText(doc)).toBe(await extractText(doc))
})
it('the docx entry point names the format it cannot read', async () => {
  expect(await extractDocx(buildPptx({ slides: [{ shapes: shape.title('A') }] }))).toMatchObject({
    status: 'error',
    format: 'pptx',
    error: {
      code: 'UNSUPPORTED_FORMAT',
      message: 'This entry point (js-officeparser/docx) reads only DOCX files; the input is PPTX.',
    },
  })
})

const S = (id: string, name: string, extra = '') => w.style('paragraph', id, `<w:name w:val="${name}"/>${extra}`)
const pS = (id: string) => `<w:pStyle w:val="${id}"/>`
const numPr = (id: string) => `<w:numPr><w:ilvl w:val="0"/><w:numId w:val="${id}"/></w:numPr>`
const NUMBERING =
  '<w:abstractNum w:abstractNumId="0"><w:lvl w:ilvl="0"><w:numFmt w:val="decimal"/></w:lvl></w:abstractNum><w:num w:numId="1"><w:abstractNumId w:val="0"/></w:num>' +
  '<w:abstractNum w:abstractNumId="1"><w:numStyleLink w:val="Madde"/></w:abstractNum><w:num w:numId="2"><w:abstractNumId w:val="1"/></w:num>' +
  '<w:abstractNum w:abstractNumId="2"><w:styleLink w:val="Madde"/><w:lvl w:ilvl="0"><w:numFmt w:val="bullet"/></w:lvl></w:abstractNum><w:num w:numId="3"><w:abstractNumId w:val="2"/></w:num>'
const blocks = async (spec: DocxSpec, opts?: ExtractOptions) =>
  asSuccess(await extract(buildDocx(spec), opts)).blocks.map((b) =>
    b.kind === 'heading'
      ? `h${b.level} ${b.text}`
      : b.kind === 'list-item'
        ? `${b.ordered ? 'ol' : 'ul'}${b.level} ${b.text}`
        : b.text,
  )
const fld = (type: string) => `<w:r><w:fldChar w:fldCharType="${type}"/></w:r>`
const instr = (t: string) => `<w:r><w:instrText xml:space="preserve">${t}</w:instrText></w:r>`

it.each<[string, DocxSpec, string[]]>([
  [
    'D1: localized and custom heading styles',
    {
      styles:
        S('Balk1', 'heading 1') +
        S('berschrift2', 'heading 2') +
        S('Titre', 'Title') +
        S('Rapor', 'Rapor Başlığı', '<w:pPr><w:outlineLvl w:val="2"/></w:pPr>'),
      body:
        w.para('Giriş', pS('Balk1')) +
        w.para('Ziel', pS('berschrift2')) +
        w.para('Titre', pS('Titre')) +
        w.para('Özel', pS('Rapor')),
    },
    ['h1 Giriş', 'h2 Ziel', 'h1 Titre', 'h3 Özel'],
  ],
  [
    'D2: numId 0 and a numbered heading',
    {
      styles: S('B1', 'heading 1'),
      numbering: NUMBERING,
      body: w.para('Numarasız', numPr('0')) + w.para('Başlık', pS('B1') + numPr('1')),
    },
    ['Numarasız', 'h1 Başlık'],
  ],
  [
    'D3: numbering from numStyleLink',
    {
      styles: w.style('numbering', 'Madde', `<w:pPr>${numPr('3')}</w:pPr>`),
      numbering: NUMBERING,
      body: w.para('stilden', numPr('2')),
    },
    ['ul0 stilden'],
  ],
  ['D4: hidden text is left out by default', { body: w.p(w.r('görünür') + w.r(' gizli', '<w:vanish/>')) }, ['görünür']],
  [
    'D5: ruby base text and symbols',
    {
      body: w.p(
        '<w:r><w:ruby><w:rt><w:r><w:t>かん</w:t></w:r></w:rt><w:rubyBase><w:r><w:t>漢</w:t></w:r></w:rubyBase></w:ruby></w:r><w:r><w:sym w:font="Symbol" w:char="F0B3"/></w:r>',
      ),
    },
    ['漢≥'],
  ],
  [
    'D6: mail merge fields do not leak cached values',
    {
      body: w.p(
        w.r('Sayın ') +
          fld('begin') +
          instr(' IF ') +
          fld('begin') +
          instr(' MERGEFIELD Gender ') +
          fld('separate') +
          w.r('«Gender»') +
          fld('end') +
          instr(' = "F" "Hanım" "Bey" ') +
          fld('separate') +
          w.r('Hanım') +
          fld('end'),
      ),
    },
    ['Sayın Hanım'],
  ],
  [
    'D7: old properties of tracked formatting changes',
    {
      styles: S('B1', 'heading 1'),
      body: w.p(
        w.r('Metin') +
          '<w:r><w:rPr><w:rPrChange w:id="1" w:author="a"><w:rPr><w:vanish/></w:rPr></w:rPrChange></w:rPr><w:t> devam</w:t></w:r>',
        `<w:pPrChange w:id="2" w:author="a"><w:pPr>${pS('B1')}</w:pPr></w:pPrChange>`,
      ),
    },
    ['Metin devam'],
  ],
  [
    'D9: column and page breaks',
    {
      body: w.p(
        '<w:r><w:t>sütun</w:t><w:br w:type="column"/><w:t>sayfa</w:t><w:br w:type="page"/><w:t>son</w:t></w:r>',
      ),
    },
    ['sütun\nsayfa\nson'],
  ],
  ['D12: tabs', { body: w.p('<w:r><w:t>Ad</w:t><w:tab/><w:t>Soyad</w:t></w:r>') }, ['Ad Soyad']],
])('%s', async (_, spec, expected) => {
  expect(await blocks(spec)).toEqual(expected)
})
it('D8: gridBefore and hMerge keep the grid in place', async () => {
  const body = w.tbl(
    w.tr(w.tc(w.para('x')), '<w:gridBefore w:val="1"/>') +
      w.tr(w.tc(w.para('p'), '<w:hMerge w:val="restart"/>') + w.tc(w.p(), '<w:hMerge w:val="continue"/>')),
    2,
  )
  const [table] = (await read({ body })).blocks
  expect(table?.kind === 'table' && table.rows).toEqual([
    [null, 'x'],
    ['p', null],
  ])
})
it('D10: a large but valid document is streamed: memory follows the output, not the XML', {
  timeout: 60_000,
}, async () => {
  // About 3M elements; a DOM of them would hold hundreds of MiB.
  const runs = '<w:r><w:rPr><w:b/></w:rPr><w:t>x</w:t></w:r>'.repeat(600_000)
  const empty = '<w:p><w:pPr><w:pStyle w:val="Normal"/></w:pPr></w:p>'.repeat(200_000)
  const { held, checks, r } = await heldWhileReading(buildDocx({ body: w.p(runs) + empty }))
  expect(checks).toBeGreaterThan(64 * 20)
  expect(held).toBeLessThan(16 * MiB)
  expect(r.status === 'ok' && r.text === 'x'.repeat(600_000)).toBe(true)
})
it('a14 is not a known namespace: a document that names it in mc:Ignorable skips its a14:m equations, as 2.1.2 did', async () => {
  const A14 = 'http://schemas.microsoft.com/office/drawing/2010/main'
  const math = '<m:oMath><m:r><m:t>πr</m:t></m:r></m:oMath>'
  const body = `${w.p(`<w:r><w:t>Alan:</w:t></w:r><a14:m>${math}</a14:m>`)}${w.p(`<a14:m><m:oMathPara>${math}</m:oMathPara></a14:m>`)}`
  const text = async (ignorable: string) => (await read({ body, documentAttrs: `xmlns:a14="${A14}"${ignorable}` })).text
  expect([await text(' mc:Ignorable="a14"'), await text('')]).toEqual(['Alan:', 'Alan:πr\n\nπr'])
})
