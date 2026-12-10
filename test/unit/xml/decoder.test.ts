import { createXmlDecoder } from '../../../src/xml/decoder.ts'

const enc = (s: string, bom: number[] = []) => new Uint8Array([...bom, ...new TextEncoder().encode(s)])
const utf16 = (s: string, le: boolean, bom: boolean) => {
  const out: number[] = bom ? (le ? [0xff, 0xfe] : [0xfe, 0xff]) : []
  for (let i = 0; i < s.length; i++) {
    const c = s.charCodeAt(i)
    out.push(...(le ? [c & 255, c >> 8] : [c >> 8, c & 255]))
  }
  return new Uint8Array(out)
}
const decodeBytewise = (b: Uint8Array) => {
  const d = createXmlDecoder()
  let s = ''
  b.forEach((_, i) => {
    s += d.decode(b.subarray(i, i + 1), i === b.length - 1)
  })
  return s
}
const decodeWhole = (b: Uint8Array) => createXmlDecoder().decode(b, true)

it.each([
  ['utf-8 bom', enc('<a>👍🏽</a>', [0xef, 0xbb, 0xbf])],
  ['utf-8', enc('<a>日本</a>')],
  ['utf-16le bom', utf16('<a>👍🏽</a>', true, true)],
  ['utf-16be bom', utf16('<a>👍🏽</a>', false, true)],
  ['utf-16le no bom', utf16('<?xml version="1.0"?><a>مرحبا</a>', true, false)],
])('%s survives byte-by-byte decoding', (_, b) => expect(decodeBytewise(b)).toMatch(/<a>(👍🏽|日本|مرحبا)<\/a>$/))

const doc = '<?xml version="1.0"?><a>héllo 👍🏽 日本 مرحبا</a>'
it.each([
  ['utf-8 bom', enc(doc, [0xef, 0xbb, 0xbf])],
  ['utf-8', enc(doc)],
  ['utf-16le bom', utf16(doc, true, true)],
  ['utf-16be bom', utf16(doc, false, true)],
  ['utf-16le no bom', utf16(doc, true, false)],
  ['utf-16be no bom', utf16(doc, false, false)],
])('decodes %s exactly and drops the BOM, whole or byte by byte', (_, b) => {
  expect(decodeWhole(b)).toBe(doc)
  expect(decodeBytewise(b)).toBe(doc)
})

it('holds back fewer than four bytes until it can choose the encoding', () => {
  const d = createXmlDecoder()
  expect(d.decode(new Uint8Array([0x3c, 0x00]), false)).toBe('')
  expect(d.decode(new Uint8Array([0x3f, 0x00, 0x78, 0x00]), false)).toBe('<?x')
  expect(d.decode(new Uint8Array([]), true)).toBe('')
})
it('decodes a document shorter than four bytes at the end', () => {
  expect(decodeWhole(enc('<a>'))).toBe('<a>')
  expect(decodeBytewise(enc('<a>'))).toBe('<a>')
  expect(decodeWhole(new Uint8Array([]))).toBe('')
})
it('replaces invalid bytes and a truncated sequence with U+FFFD', () => {
  expect(decodeWhole(new Uint8Array([0x3c, 0x61, 0x3e, 0xff, 0xc3, 0x28, 0xe6, 0x97]))).toBe('<a>\uFFFD\uFFFD(\uFFFD')
  expect(decodeBytewise(new Uint8Array([0x3c, 0x61, 0x3e, 0xff, 0xc3, 0x28, 0xe6, 0x97]))).toBe(
    '<a>\uFFFD\uFFFD(\uFFFD',
  )
  expect(decodeWhole(new Uint8Array([0xff, 0xfe, 0x3c, 0x00, 0x3d, 0xd8, 0x61]))).toBe('<\uFFFD')
})
it('leaves the caller bytes untouched', () => {
  const b = utf16(doc, true, true)
  const copy = b.slice()
  decodeBytewise(b)
  decodeWhole(b)
  expect(b).toEqual(copy)
})
