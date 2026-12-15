// What a ZIP archive may carry without failing the document (CEK-11), through the root entry point.
import { detectFormat, extract } from '../../src/index.ts'
import { asFailure, asSuccess, concat, enc } from '../helpers/common.ts'
import { buildDocx, docxFiles, w } from '../helpers/docx.ts'
import { rawZip } from '../helpers/raw-zip.ts'

const DOC = buildDocx({ body: w.para('metin') })

it('reads a document with bytes after the archive: a line end, a block of padding', async () => {
  for (const tail of [enc('\n'), enc('\r\n'), new Uint8Array(512)]) {
    const bytes = concat(DOC, tail)
    expect(await detectFormat(bytes)).toBe('docx')
    const r = asSuccess(await extract(bytes))
    expect([r.status, r.text, r.warnings]).toEqual(['ok', 'metin', []])
  }
})

/** A DOCX of one paragraph, deflated, with the entries of `extra` after its own. */
const withEntries = (extra: Record<string, string>) =>
  rawZip(
    [...Object.entries(docxFiles({ body: w.para('metin') })), ...Object.entries(extra)].map(([name, data]) => ({
      name,
      data: typeof data === 'string' ? enc(data) : data,
      method: 8,
    })),
  )

it('reads a document whose archive has two entries of one name that no part reads (CEK-11)', async () => {
  const r = asSuccess(await extract(withEntries({ 'word/media/a.png': 'x', 'word/media/A.png': 'y' })))
  expect([r.status, r.text, r.warnings]).toEqual(['ok', 'metin', []])
})
it('fails as corrupt when a part that is read has two entries', async () => {
  const twice = withEntries({ 'WORD/Document.xml': '<x/>' })
  expect(asFailure(await extract(twice))).toMatchObject({
    format: 'zip',
    error: { code: 'CORRUPT', message: 'The entry name "word/document.xml" occurs more than once (ignoring case)' },
  })
  expect(await detectFormat(twice)).toBe('zip')
})
