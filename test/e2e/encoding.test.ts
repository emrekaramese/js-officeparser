// The encodings of XML parts (CEK-8) through the root entry point.
import { extract } from '../../src/index.ts'
import { cfb, fib } from '../helpers/cfb.ts'
import { asSuccess, enc } from '../helpers/common.ts'
import { buildDocx, docxFiles, w } from '../helpers/docx.ts'
import { zip } from '../helpers/zip.ts'

const NS_W = 'xmlns:w="http://schemas.openxmlformats.org/wordprocessingml/2006/main"'
const TURKISH: Readonly<Record<string, number>> = { Ş: 0xde, ş: 0xfe, İ: 0xdd, ı: 0xfd, Ğ: 0xd0, ğ: 0xf0 }
const cp1254 = (s: string) => Uint8Array.from(s, (ch) => TURKISH[ch] ?? ch.charCodeAt(0))
const doc = (encoding: string, text: string) =>
  `<?xml version="1.0" encoding="${encoding}"?><w:document ${NS_W}><w:body><w:p><w:r><w:t>${text}</w:t></w:r></w:p></w:body></w:document>`
/** A DOCX whose main part is `bytes`. */
const withMain = (bytes: Uint8Array) => {
  const files = docxFiles({ body: '' })
  files['word/document.xml'] = bytes
  return zip(files)
}

it('reads a part in the windows-1254 encoding its declaration names', async () => {
  const r = asSuccess(await extract(withMain(cp1254(doc('windows-1254', 'Şişli çağrı öğün ığdır İĞÜŞÖÇ')))))
  expect([r.status, r.text, r.warnings]).toEqual(['ok', 'Şişli çağrı öğün ığdır İĞÜŞÖÇ', []])
})
it('bytes that are not valid UTF-8 give UNSUPPORTED_ENCODING with their count, and partial', async () => {
  const bytes = enc(doc('UTF-8', 'ab__cd'))
  const at = bytes.indexOf(0x5f)
  bytes[at] = 0xff
  bytes[at + 1] = 0xfe
  const r = asSuccess(await extract(withMain(bytes)))
  expect([r.status, r.text, r.warnings]).toEqual([
    'partial',
    'ab��cd',
    [
      {
        code: 'UNSUPPORTED_ENCODING',
        message: 'The part holds bytes that are not valid in its encoding; each was replaced with U+FFFD',
        part: 'word/document.xml',
        count: 2,
      },
    ],
  ])
})
it('a declared encoding the runtime does not have gives UNSUPPORTED_ENCODING, and the part is read as UTF-8', async () => {
  const r = asSuccess(await extract(withMain(enc(doc('x-mac-turkish', 'duz metin')))))
  expect([r.status, r.text, r.warnings]).toEqual([
    'partial',
    'duz metin',
    [
      {
        code: 'UNSUPPORTED_ENCODING',
        message:
          'The part declares the encoding "x-mac-turkish", which this runtime cannot decode; it was read as UTF-8',
        part: 'word/document.xml',
        count: 0,
      },
    ],
  ])
})
it('a literal U+FFFD in a part is text like any other: no warning', async () => {
  // Review Focus 1.
  const r = asSuccess(await extract(buildDocx({ body: w.para('a�b') })))
  expect([r.status, r.text, r.warnings]).toEqual(['ok', 'a�b', []])
})
it('literal U+FFFD across the 64 KiB slices of a part give no warning either', async () => {
  // Review Focus 1. A stored part is read in slices of 64 KiB, and 65,536 is 1 modulo 3: three slice ends in the run
  // fall after the first byte of a U+FFFD, after its second, and between two.
  const text = '�'.repeat(70_000)
  for (const level of [0, 6] as const) {
    const r = asSuccess(await extract(zip(docxFiles({ body: w.para(text) }), { level })))
    expect([r.status, r.text === text, r.warnings]).toEqual(['ok', true, []])
  }
})
it('names the part whose bytes it could not decode: a header, not the body', async () => {
  const header = enc(`<w:hdr ${NS_W}><w:p><w:r><w:t>üst_bilgi</w:t></w:r></w:p></w:hdr>`)
  header[header.indexOf(0x5f)] = 0xff
  const files = docxFiles({
    body: `${w.para('gövde')}<w:sectPr><w:headerReference w:type="default" r:id="rIdH"/></w:sectPr>`,
    headers: { rIdH: '' },
  })
  files['word/header-rIdH.xml'] = header
  const r = asSuccess(await extract(zip(files)))
  expect([r.text, r.warnings.map((x) => [x.code, x.part, x.count])]).toEqual([
    'gövde\n\nüst�bilgi',
    [['UNSUPPORTED_ENCODING', 'word/header-rIdH.xml', 1]],
  ])
})
it('names a part read to detect the file, and a part of the file a converter returns', async () => {
  // [Content_Types].xml is read before any reader runs.
  const files = docxFiles({ body: w.para('metin') })
  const types = enc((files['[Content_Types].xml'] as string).replace('<Types', '<!--_--><Types'))
  types[types.indexOf(0x5f)] = 0xff
  files['[Content_Types].xml'] = types
  const detected = asSuccess(await extract(zip(files)))
  expect([detected.status, detected.text, detected.warnings.map((x) => [x.code, x.part, x.count])]).toEqual([
    'partial',
    'metin',
    [['UNSUPPORTED_ENCODING', '[Content_Types].xml', 1]],
  ])
  // A converted file is read with a context of its own.
  const bytes = enc(doc('UTF-8', 'dönüş_metni'))
  bytes[bytes.indexOf(0x5f)] = 0xff
  const converted = asSuccess(
    await extract(cfb({ WordDocument: fib(false) }), { convert: async () => withMain(bytes) }),
  )
  expect([converted.conversion, converted.text, converted.warnings.map((x) => [x.code, x.part, x.count])]).toEqual([
    { from: 'doc', to: 'docx' },
    'dönüş�metni',
    [['UNSUPPORTED_ENCODING', 'word/document.xml', 1]],
  ])
})
