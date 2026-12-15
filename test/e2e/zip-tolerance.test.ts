// What a ZIP archive may carry without failing the document (CEK-11), through the root entry point.
import { detectFormat, extract } from '../../src/index.ts'
import { asSuccess, concat, enc } from '../helpers/common.ts'
import { buildDocx, w } from '../helpers/docx.ts'

const DOC = buildDocx({ body: w.para('metin') })

it('reads a document with bytes after the archive: a line end, a block of padding', async () => {
  for (const tail of [enc('\n'), enc('\r\n'), new Uint8Array(512)]) {
    const bytes = concat(DOC, tail)
    expect(await detectFormat(bytes)).toBe('docx')
    const r = asSuccess(await extract(bytes))
    expect([r.status, r.text, r.warnings]).toEqual(['ok', 'metin', []])
  }
})
