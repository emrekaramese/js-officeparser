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

const decl = (encoding: string, quote = '"') => `<?xml version="1.0" encoding=${quote}${encoding}${quote}?>`
/** `s` in windows-1254: the six Turkish letters it places outside Latin-1, every other character by its code. */
const TURKISH: Readonly<Record<string, number>> = { Ş: 0xde, ş: 0xfe, İ: 0xdd, ı: 0xfd, Ğ: 0xd0, ğ: 0xf0 }
const cp1254 = (s: string) => Uint8Array.from(s, (ch) => TURKISH[ch] ?? ch.charCodeAt(0))
/** Decodes `b` in chunks of `size` bytes and gives the text and the decoder's problem. */
const inChunks = (b: Uint8Array, size: number) => {
  const d = createXmlDecoder()
  let text = ''
  for (let i = 0; i < b.length; i += size) text += d.decode(b.subarray(i, i + size), i + size >= b.length)
  return { text, problem: d.problem }
}

it('decodes a part in the single-byte encoding its XML declaration names (CEK-8)', () => {
  const text = `${decl('windows-1254')}<a>Şişli çağrı öğün ığdır İĞÜŞÖÇ</a>`
  expect(decodeWhole(cp1254(text))).toBe(text)
  expect(decodeBytewise(cp1254(text))).toBe(text)
  const latin5 = `${decl('ISO-8859-9', "'")}<a>ığdır</a>`
  expect(inChunks(cp1254(latin5), 7)).toEqual({ text: latin5, problem: undefined })
})
it('reports a declared encoding the runtime does not have, and reads the part as UTF-8', () => {
  const text = `${decl('x-mac-turkish')}<a>ab é</a>`
  expect(inChunks(enc(text), 1000)).toEqual({ text, problem: { encoding: 'x-mac-turkish', replaced: 0 } })
})
it('counts the U+FFFD it writes for invalid bytes, never the ones the part holds', () => {
  const bad = new Uint8Array([0x3c, 0x61, 0x3e, 0xff, 0xc3, 0x28, 0xe6, 0x97])
  for (const size of [1, 3, 8])
    expect(inChunks(bad, size)).toEqual({ text: '<a>��(�', problem: { encoding: undefined, replaced: 3 } })
  // Review Focus 1: a U+FFFD written in the part is text, wherever a chunk boundary falls.
  const literal = enc('<a>� x �</a>')
  for (const size of [1, 2, 3, 5, literal.length])
    expect(inChunks(literal, size)).toEqual({ text: '<a>� x �</a>', problem: undefined })
  // One of each: EF BF BD is the part's own, FF is not valid.
  const mixed = new Uint8Array([0x3c, 0x61, 0x3e, 0xef, 0xbf, 0xbd, 0xff, 0x3c, 0x2f, 0x61, 0x3e])
  for (const size of [1, 4, 11]) expect(inChunks(mixed, size).problem).toEqual({ encoding: undefined, replaced: 1 })
  // An undefined byte of a declared encoding counts too (0xD2 has no character in windows-1253; 0xAA has none either,
  // but the ICU of Node 22.12 decodes it as U+00AA).
  const greek = new Uint8Array([...enc(`${decl('windows-1253')}<a>`), 0xd2, ...enc('</a>')])
  expect(inChunks(greek, 1000).problem).toEqual({ encoding: undefined, replaced: 1 })
})
it('ignores a declaration that names UTF-8 or contradicts the bytes; a byte order mark wins', () => {
  for (const label of ['UTF-8', 'utf8', 'UTF-16', 'unicode']) {
    const text = `${decl(label)}<a>é</a>`
    expect(inChunks(enc(text), 1000)).toEqual({ text, problem: undefined })
  }
  const text = `${decl('windows-1254')}<a>é</a>`
  expect(inChunks(enc(text, [0xef, 0xbb, 0xbf]), 1000)).toEqual({ text, problem: undefined })
  // Not a declaration: a processing instruction whose name only starts with xml.
  const pi = '<?xml-stylesheet encoding="windows-1254"?><a>é</a>'
  expect(inChunks(enc(pi), 1000)).toEqual({ text: pi, problem: undefined })
})
it('gives windows-1252 its 0x80–0x9F characters whatever the runtime decoder does with them', () => {
  const c1 = [
    0x20ac, 0x81, 0x201a, 0x192, 0x201e, 0x2026, 0x2020, 0x2021, 0x2c6, 0x2030, 0x160, 0x2039, 0x152, 0x8d, 0x17d, 0x8f,
    0x90, 0x2018, 0x2019, 0x201c, 0x201d, 0x2022, 0x2013, 0x2014, 0x2dc, 0x2122, 0x161, 0x203a, 0x153, 0x9d, 0x17e,
    0x178,
  ]
  const bytes = new Uint8Array([
    ...enc(`${decl('windows-1252')}<a>`),
    ...Array.from({ length: 32 }, (_, i) => 0x80 + i),
    ...enc('</a>'),
  ])
  for (const size of [1, 1000])
    expect(inChunks(bytes, size)).toEqual({
      text: `${decl('windows-1252')}<a>${String.fromCodePoint(...c1)}</a>`,
      problem: undefined,
    })
})
it('holds back at most 256 bytes while it looks for the end of the declaration', () => {
  const d = createXmlDecoder()
  const head = `<?xml ${'x'.repeat(100)}`
  expect(d.decode(enc(head), false)).toBe('')
  expect(d.decode(enc('y'.repeat(200)), false)).toBe(`${head}${'y'.repeat(200)}`)
  expect(d.problem).toBeUndefined()
})
it('replaces the C1 controls a runtime gives for windows-1252 0x80–0x9F with their characters', () => {
  // Node 22.13–22.22 and 24.0–24.13 decode these bytes as Latin-1; this stub does the same for windows-1252.
  const Real = TextDecoder
  class Latin1Runtime {
    readonly #real: InstanceType<typeof TextDecoder>
    readonly encoding: string
    constructor(label?: string, options?: { fatal?: boolean }) {
      this.#real = new Real(label, options)
      this.encoding = this.#real.encoding
    }
    decode(input?: Uint8Array, options?: { stream?: boolean }): string {
      if (this.encoding !== 'windows-1252' || input === undefined) return this.#real.decode(input, options)
      return String.fromCharCode(...input)
    }
  }
  vi.stubGlobal('TextDecoder', Latin1Runtime)
  try {
    const bytes = new Uint8Array([...enc(`${decl('windows-1252')}<a>`), 0x80, 0x81, 0x99, 0x9f, 0xe9, ...enc('</a>')])
    expect(new TextDecoder('windows-1252').decode(Uint8Array.of(0x80))).toBe('\u0080')
    for (const size of [1, 1000])
      expect(inChunks(bytes, size)).toEqual({ text: `${decl('windows-1252')}<a>€\u0081™Ÿé</a>`, problem: undefined })
  } finally {
    vi.unstubAllGlobals()
  }
})
