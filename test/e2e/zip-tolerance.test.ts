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
it('a part whose data does not match its CRC-32 is corrupt: the main part fails the document, a header is skipped (CEK-17)', async () => {
  const body = `${w.para('gövde')}<w:sectPr><w:headerReference w:type="default" r:id="rIdH"/></w:sectPr>`
  const withBadCrc = (bad: string) =>
    rawZip(
      Object.entries(docxFiles({ body, headers: { rIdH: w.para('üst') } })).map(([name, data]) => ({
        name,
        data: typeof data === 'string' ? enc(data) : data,
        method: 8,
        ...(name === bad ? { crc: 1 } : {}),
      })),
    )
  expect(asFailure(await extract(withBadCrc('word/document.xml'))).error).toMatchObject({
    code: 'CORRUPT',
    message: 'The data of part "word/document.xml" does not match its CRC-32',
    part: 'word/document.xml',
  })
  const header = asSuccess(await extract(withBadCrc('word/header-rIdH.xml')))
  expect([header.status, header.text, header.warnings.map((x) => [x.code, x.part])]).toEqual([
    'partial',
    'gövde',
    [['PART_SKIPPED', 'word/header-rIdH.xml']],
  ])
})
