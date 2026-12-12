// The character of a `w:sym` (ECMA-376 Part 1 §17.3.3.30): a code in a symbol font, turned into Unicode (spec §8.3).

/** A hexadecimal code, with the white space xsd:hexBinary collapses (XML Schema 2 §3.2.15) around it. */
const HEX = /^[ \t\r\n]*([0-9A-Fa-f]+)[ \t\r\n]*$/

/**
 * Adobe Symbol encoding to Unicode, codes 0x20–0xFF in order, one UTF-16 unit each; '\0' where the code has no
 * Unicode value: not in the mapping, or mapped to the Private Use Area (the 29 "(CUS)" glyphs). Of the codes mapped to
 * two values, 0x20, 0x44, 0x57 and 0x6D take U+0020, U+0394, U+03A9 and U+03BC (the Greek letters, not U+2206, U+2126
 * or U+00B5), and 0xA4 takes the smaller, U+2044 FRACTION SLASH (not U+2215).
 *
 * U+2329 and U+232A (the angle brackets at 0xE1 and 0xF1) are written as escapes: Unicode normalization (NFC) would
 * turn them into U+3008 and U+3009.
 *
 * Generated from the Unicode Consortium's mapping file, used under the Unicode terms of use:
 * https://www.unicode.org/Public/MAPPINGS/VENDORS/ADOBE/symbol.txt (symbol.txt, table version 1.0, 2011 July 12;
 * SHA-256 deb78ca840a429311939b9d165890873f71fb23ef223ceeb144a6c6d641a7e52).
 */
const SYMBOL: string =
  ' !∀#∃%&∋()∗+,−./' + // 0x20
  '0123456789:;<=>?' + // 0x30
  '≅ΑΒΧΔΕΦΓΗΙϑΚΛΜΝΟ' + // 0x40
  'ΠΘΡΣΤΥςΩΞΨΖ[∴]⊥_' + // 0x50
  '\0αβχδεφγηιϕκλμνο' + // 0x60
  'πθρστυϖωξψζ{|}∼\0' + // 0x70
  '\0'.repeat(32) + // 0x80–0x9F
  '€ϒ′≤⁄∞ƒ♣♦♥♠↔←↑→↓' + // 0xA0
  '°±″≥×∝∂•÷≠≡≈…\0\0↵' + // 0xB0
  'ℵℑℜ℘⊗⊕∅∩∪⊃⊇⊄⊂⊆∈∉' + // 0xC0
  '∠∇\0\0\0∏√⋅¬∧∨⇔⇐⇑⇒⇓' + // 0xD0
  '◊\u2329\0\0\0∑\0\0\0\0\0\0\0\0\0\0' + // 0xE0
  '\0\u232A∫⌠\0⌡\0\0\0\0\0\0\0\0\0\0' // 0xF0

/** The only Wingdings codes read: the ballot boxes and check marks Word writes for checkboxes. */
const WINGDINGS: ReadonlyMap<number, string> = new Map([
  [0xa8, '☐'],
  [0xfb, '✗'],
  [0xfc, '✓'],
  [0xfd, '☒'],
  [0xfe, '☑'],
])

/**
 * The Unicode text of the `w:sym` whose `w:font` is `font` and whose `w:char` is `char` (spec §8.3):
 *
 * - `char` is a hexadecimal code; a code in F000–F0FF (where symbol fonts put their glyphs) is its low byte. Nothing
 *   when it is absent or empty, not hexadecimal, below 0x20 (after that step too), a surrogate (U+D800–U+DFFF) or
 *   above U+10FFFF.
 * - The font name is compared ignoring case. `Symbol`: the Adobe Symbol encoding (see SYMBOL); a code outside it gives
 *   nothing. `Wingdings`: only its checkbox characters (see WINGDINGS). Any other font whose name starts with
 *   `wingdings` or `webdings`: nothing. Any other font, or none: the code itself.
 */
export function symbolChar(font: string | undefined, char: string | undefined): string {
  const hex = char === undefined ? undefined : HEX.exec(char)?.[1]
  if (hex === undefined) return ''
  let code = Number.parseInt(hex, 16)
  if (code >= 0xf000 && code <= 0xf0ff) code -= 0xf000
  if (code < 0x20 || (code >= 0xd800 && code <= 0xdfff) || code > 0x10ffff) return ''
  const name = font?.toLowerCase()
  if (name === 'symbol') {
    const c = SYMBOL[code - 0x20]
    return c === undefined || c === '\0' ? '' : c
  }
  if (name === 'wingdings') return WINGDINGS.get(code) ?? ''
  if (name?.startsWith('wingdings') || name?.startsWith('webdings')) return ''
  return String.fromCodePoint(code)
}
