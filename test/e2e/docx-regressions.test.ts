// Ek A (spec §11): one regression test per DOCX item of the officeparser audit, through the public entry points.
// D11 is an XLSX item (XLSX-16) and belongs to Plan 3.

import { extract as extractDocx, extractText as extractDocxText } from '../../src/docx.ts'
import { extract, extractText } from '../../src/index.ts'
import { buildDocx, w } from '../helpers/docx.ts'
import { buildPptx, shape } from '../helpers/pptx.ts'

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
