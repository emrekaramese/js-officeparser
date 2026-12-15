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

/** U+FFFD: a symbol the reader has no character for. */
const UNKNOWN = '�'

/**
 * Wingdings codes to Unicode: the characters Word's AutoCorrect and bullets use most. A code whose own character is
 * outside the Basic Multilingual Plane's common blocks takes the nearest common one (0x21 is a pencil, 0xDF a
 * leftwards arrow). Codes not listed give U+FFFD.
 */
const WINGDINGS: ReadonlyMap<number, string> = new Map([
  [0x21, '✏'], // ✏ pencil
  [0x22, '✂'], // ✂
  [0x23, '✁'], // ✁
  [0x28, '☎'], // ☎
  [0x29, '✆'], // ✆
  [0x2a, '✉'], // ✉
  [0x45, '☜'], // ☜
  [0x46, '☞'], // ☞
  [0x47, '☝'], // ☝
  [0x48, '☟'], // ☟
  [0x4a, '☺'], // ☺ AutoCorrect :)
  [0x4b, '\u{1F610}'], // 😐 AutoCorrect :|
  [0x4c, '☹'], // ☹ AutoCorrect :(
  [0x6c, '●'], // ●
  [0x6e, '■'], // ■
  [0x6f, '☐'], // ☐
  [0x71, '❑'], // ❑
  [0x72, '❒'], // ❒
  [0x75, '◆'], // ◆
  [0x76, '❖'], // ❖
  [0x80, '⓪'], // ⓪
  [0x81, '➀'], // ➀ … 0x8A ➉
  [0x82, '➁'],
  [0x83, '➂'],
  [0x84, '➃'],
  [0x85, '➄'],
  [0x86, '➅'],
  [0x87, '➆'],
  [0x88, '➇'],
  [0x89, '➈'],
  [0x8a, '➉'],
  [0x8b, '⓿'], // ⓿
  [0x8c, '➊'], // ➊ … 0x95 ➓
  [0x8d, '➋'],
  [0x8e, '➌'],
  [0x8f, '➍'],
  [0x90, '➎'],
  [0x91, '➏'],
  [0x92, '➐'],
  [0x93, '➑'],
  [0x94, '➒'],
  [0x95, '➓'],
  [0x9f, '•'], // •
  [0xa7, '▪'], // ▪
  [0xa8, '☐'], // ☐
  [0xd8, '➢'], // ➢
  [0xdf, '←'], // ← AutoCorrect <--
  [0xe0, '→'], // → AutoCorrect -->
  [0xe1, '↑'], // ↑
  [0xe2, '↓'], // ↓
  [0xe3, '↖'], // ↖
  [0xe4, '↗'], // ↗
  [0xe5, '↙'], // ↙
  [0xe6, '↘'], // ↘
  [0xe7, '⬅'], // ⬅ AutoCorrect <==
  [0xe8, '➡'], // ➡ AutoCorrect ==>
  [0xe9, '⬆'], // ⬆
  [0xea, '⬇'], // ⬇
  [0xef, '⇦'], // ⇦
  [0xf0, '⇨'], // ⇨
  [0xf1, '⇧'], // ⇧
  [0xf2, '⇩'], // ⇩
  [0xf3, '⬄'], // ⬄ AutoCorrect <=>
  [0xfb, '✗'], // ✗
  [0xfc, '✓'], // ✓
  [0xfd, '☒'], // ☒
  [0xfe, '☑'], // ☑
])

/** Wingdings 2 codes to Unicode: its check marks, ballot boxes and plain bullets. Codes not listed give U+FFFD. */
const WINGDINGS_2: ReadonlyMap<number, string> = new Map([
  [0x4f, '✗'], // ✗
  [0x50, '✓'], // ✓
  [0x51, '☒'], // ☒
  [0x52, '☑'], // ☑
  [0x53, '☒'], // ☒
  [0x54, '☒'], // ☒
  [0x98, '●'], // ●
  [0x99, '○'], // ○
  [0xa2, '■'], // ■
  [0xa3, '☐'], // ☐
])

/**
 * Whether the font named `name`, in lower case, is a symbol font: Symbol, or a name that starts with `wingdings` or
 * `webdings`.
 */
function isSymbolName(name: string | undefined): boolean {
  return name !== undefined && (name === 'symbol' || name.startsWith('wingdings') || name.startsWith('webdings'))
}

/** Whether `font` is a symbol font (see symbolText). */
export function isSymbolFont(font: string | undefined): boolean {
  return symbolFont(font) !== undefined
}

/**
 * The name of `font` in lower case when it is a symbol font (see symbolText), for symbolsIn; undefined otherwise. A
 * reader that writes many texts in one font calls it once: the name is as long as the file makes it.
 */
export function symbolFont(font: string | undefined): string | undefined {
  const name = font?.toLowerCase()
  return isSymbolName(name) ? name : undefined
}

/**
 * The Unicode text of the `w:sym` whose `w:font` is `font` and whose `w:char` is `char` (spec §8.3), by these rules in
 * order (the font name is compared ignoring case):
 *
 * 1. `char` is a hexadecimal code; nothing when it is absent or empty, or not hexadecimal.
 * 2. A code in F000–F0FF (where symbol fonts put their glyphs) is its low byte. Nothing when the code is then below
 *    0x20, a surrogate (U+D800–U+DFFF) or above U+10FFFF.
 * 3. A space (0x20) in F000–F0FF or in a symbol font (Symbol, a name that starts with `wingdings` or `webdings`) is a
 *    space.
 * 4. `Symbol`, `Wingdings` and `Wingdings 2`: the character of the code in its table (SYMBOL, the Adobe Symbol
 *    encoding; WINGDINGS; WINGDINGS_2); U+FFFD when the table has none, a code above 0xFF included.
 * 5. Any other font whose name starts with `wingdings` or `webdings` (no table): U+FFFD.
 * 6. Any other font, or none: U+FFFD for a code in F000–F0FF, else the code itself.
 *
 * U+FFFD leaves a mark where a symbol was that the reader has no character for (DOCX-8).
 */
export function symbolChar(font: string | undefined, char: string | undefined): string {
  const hex = char === undefined ? undefined : HEX.exec(char)?.[1]
  if (hex === undefined) return ''
  let code = Number.parseInt(hex, 16)
  const pua = code >= 0xf000 && code <= 0xf0ff
  if (pua) code -= 0xf000
  if (code < 0x20 || (code >= 0xd800 && code <= 0xdfff) || code > 0x10ffff) return ''
  return symbolOf(font?.toLowerCase(), code, pua)
}

/**
 * The character of the code `code` (U+0020–U+10FFFF, no surrogate) in the font named `name`, in lower case (rules 3–6
 * of symbolChar); `pua`: the code was written in F000–F0FF.
 */
function symbolOf(name: string | undefined, code: number, pua: boolean): string {
  if (code === 0x20 && (pua || isSymbolName(name))) return ' '
  if (name === 'symbol') {
    const c = code <= 0xff ? SYMBOL[code - 0x20] : undefined
    return c === undefined || c === '\0' ? UNKNOWN : c
  }
  if (name === 'wingdings') return WINGDINGS.get(code) ?? UNKNOWN
  if (name === 'wingdings 2') return WINGDINGS_2.get(code) ?? UNKNOWN
  if (isSymbolName(name)) return UNKNOWN
  return pua ? UNKNOWN : String.fromCodePoint(code)
}

/**
 * `text` as a run whose font is `font` shows it: in a symbol font (Symbol, or a name that starts with `wingdings` or
 * `webdings`, ignoring case), each character U+0021–U+00FF and U+F020–U+F0FF is the symbol of that code (symbolChar);
 * every other character, and all of `text` in any other font, stays as it is.
 *
 * In any other font `text` itself is given, not a copy; in a symbol font it is read once, with fixed work per UTF-16
 * code unit (see symbolsIn).
 */
export function symbolText(font: string | undefined, text: string): string {
  const name = symbolFont(font)
  return name === undefined ? text : symbolsIn(name, name, text)
}

/**
 * `text` in a run whose symbol font is `ascii` for the characters U+0000–U+007F and `hAnsi` for those above, each a
 * lower-case name from symbolFont, or undefined where that range has no symbol font. The font of a character comes from
 * its range (ECMA-376 Part 1 §17.3.2.26; Word's table, [MS-OI29500] 2.1.88: Basic Latin takes `w:ascii`, Latin-1
 * Supplement, U+0080–U+009F and the Private Use Area take `w:hAnsi`). A character U+0021–U+00FF or U+F020–U+F0FF
 * whose range has a symbol font is the symbol of its code, as in symbolText; every other character stays as it is.
 *
 * Read once, with fixed work per UTF-16 code unit, whatever the length of the names.
 */
export function symbolsIn(ascii: string | undefined, hAnsi: string | undefined, text: string): string {
  let out = ''
  for (let i = 0; i < text.length; i++) {
    const c = text.charCodeAt(i)
    if (c >= 0x21 && c <= 0x7f) out += ascii === undefined ? text[i] : symbolOf(ascii, c, false)
    else if (c >= 0x80 && c <= 0xff) out += hAnsi === undefined ? text[i] : symbolOf(hAnsi, c, false)
    else if (c >= 0xf020 && c <= 0xf0ff) out += hAnsi === undefined ? text[i] : symbolOf(hAnsi, c - 0xf000, true)
    else out += text[i]
  }
  return out
}
