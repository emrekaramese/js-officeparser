import { isSymbolFont, symbolChar, symbolsIn, symbolText } from '../../../../src/formats/docx/sym.ts'

it.each([
  ['Symbol', 'F061', 'α'],
  ['symbol', '0061', 'α'],
  ['Symbol', 'F062', 'β'],
  ['Symbol', 'F044', 'Δ'],
  ['Symbol', 'F070', 'π'],
  ['Symbol', 'F0B3', '≥'],
  ['Symbol', 'F0D6', '√'],
  ['Symbol', 'F0A5', '∞'],
  ['Symbol', 'F0E5', '∑'],
  ['Symbol', 'F0B4', '×'],
  ['Symbol', 'F0B8', '÷'],
  ['Symbol', 'F0AE', '→'],
  ['Symbol', 'F0B0', '°'],
  ['Symbol', 'F057', '\u03A9'],
  ['Symbol', 'F06D', '\u03BC'], // Greek, not the Ohm and micro signs
  ['Symbol', 'F020', ' '],
  ['Wingdings', 'F0A8', '☐'],
  ['Wingdings', 'F0FD', '☒'],
  ['Wingdings', 'F0FE', '☑'],
  ['Wingdings', 'F0FB', '✗'],
  ['Wingdings', 'F0FC', '✓'],
  ['Arial', '20AC', '€'],
  [undefined, '0041', 'A'],
  ['Arial', '1F600', '😀'],
  ['Wingdings', 'F04A', '☺'],
  ['Wingdings', 'F04B', '😐'],
  ['Wingdings', 'F0E0', '→'],
  ['Wingdings', 'F0DF', '←'],
  ['Wingdings', 'F0E8', '➡'],
  ['Wingdings', 'F0F3', '⬄'],
  ['Wingdings', 'F021', '✏'],
  ['Wingdings', 'F09F', '•'],
  ['Wingdings', '0081', '➀'],
  ['Wingdings 2', 'F052', '☑'],
  ['Wingdings 2', 'F054', '☒'],
  ['wingdings 2', 'F0A3', '☐'],
  ['Wingdings 2', 'F050', '✓'],
  ['Wingdings', 'F020', ' '],
  ['Webdings', 'F020', ' '],
  ['Arial', 'F020', ' '],
] as const)('%s %s → %s', (font, char, out) => expect(symbolChar(font, char)).toBe(out))
it.each([
  ['Arial', 'xyz'],
  ['Arial', undefined],
  ['Arial', ''],
  ['Arial', 'D800'],
  ['Arial', '0000'],
  ['Arial', '001F'],
  ['Arial', '110000'],
] as const)('%s %s → nothing', (font, char) => expect(symbolChar(font, char)).toBe(''))
it.each([
  ['Webdings', 'F061'],
  ['Wingdings 3', 'F07D'],
  ['Wingdings', 'F0B7'],
  ['Wingdings', '01FC'],
  ['Wingdings 2', 'F041'],
  ['Symbol', 'F0F0'],
  ['Symbol', '03B1'],
  ['Arial', 'F041'],
  [' Symbol', 'F061'],
  [undefined, 'F0B7'],
] as const)('%s %s → U+FFFD: a symbol without a character leaves a mark (DOCX-8)', (font, char) =>
  expect(symbolChar(font, char)).toBe('�'),
)

it('maps the 160 Adobe Symbol codes whose Unicode value is outside the Private Use Area, one character each', () => {
  const chars = Array.from({ length: 0xe0 }, (_, i) => symbolChar('Symbol', (0xf020 + i).toString(16)))
  const mapped = chars.filter((c) => c !== '�')
  expect(mapped).toHaveLength(160)
  expect(mapped.every((c) => c.length === 1 && !(c >= '\uE000' && c <= '\uF8FF'))).toBe(true)
})
it('keeps the angle brackets U+2329 and U+232A, which Unicode normalization would turn into U+3008 and U+3009', () => {
  expect([symbolChar('Symbol', 'F0E1'), symbolChar('Symbol', 'F0F1')]).toEqual(['\u2329', '\u232A'])
})

describe('choices the rules leave open', () => {
  it('a code that F000–F0FF lowers below 0x20 gives nothing', () => {
    expect([symbolChar('Arial', 'F000'), symbolChar('Arial', 'F01F'), symbolChar('Symbol', 'F009')]).toEqual([
      '',
      '',
      '',
    ])
  })
  it('takes the code with the white space xsd:hexBinary collapses around it, and nothing else', () => {
    expect([symbolChar('Symbol', ' F061\t'), symbolChar('Arial', '\r\n0041 ')]).toEqual(['α', 'A'])
    expect([symbolChar('Arial', '00 41'), symbolChar('Arial', '\u00A00041'), symbolChar('Arial', '+41')]).toEqual([
      '',
      '',
      '',
    ])
  })
  it('compares the font name ignoring case only: surrounding white space makes it another font', () => {
    expect([symbolChar('SYMBOL', 'F061'), symbolChar(' Symbol', 'F061'), symbolChar('WINGDINGS', 'F0FC')]).toEqual([
      'α',
      '�',
      '✓',
    ])
  })
  it('a Symbol code outside Adobe Symbol, or one that goes to the Private Use Area, gives U+FFFD', () => {
    // 0x7F–0x9F and 0xF0 are not in the mapping file; 0x60 (radical extender) and 0xE6 (paren top) go to the PUA.
    const codes = ['F07F', 'F080', 'F09F', 'F0F0', 'F060', 'F0E6', 'F0FE', '03B1', '2022', '0100']
    expect(codes.map((c) => symbolChar('Symbol', c))).toEqual(codes.map(() => '�'))
  })
  it('a Symbol code the mapping file gives two values takes the smallest, except those the rules name', () => {
    // 0xA4: U+2044 FRACTION SLASH and U+2215 DIVISION SLASH.
    expect(symbolChar('Symbol', 'F0A4')).toBe('\u2044')
  })
  it('the Wingdings checkboxes also come from their low-byte codes; a code without a character gives U+FFFD', () => {
    expect([symbolChar('Wingdings', '00FC'), symbolChar('Wingdings', '00A8'), symbolChar('Wingdings', '01FC')]).toEqual(
      ['✓', '☐', '�'],
    )
    expect([symbolChar('wingdings 3', '0041'), symbolChar('WEBDINGS', '0041'), symbolChar('Wingding', '0041')]).toEqual(
      ['�', '�', 'A'],
    )
  })
  it('another font gives the code itself: C1 controls, noncharacters and the highest code point included', () => {
    expect([symbolChar('Arial', '007F'), symbolChar('Arial', 'FFFF'), symbolChar('Arial', '10FFFF')]).toEqual([
      '\u007F',
      '\uFFFF',
      '\u{10FFFF}',
    ])
    expect([
      symbolChar('Arial', 'DFFF'),
      symbolChar('Arial', `${'0'.repeat(500)}41`),
      symbolChar('Arial', 'F'.repeat(40)),
    ]).toEqual(['', 'A', ''])
  })
})

it('symbolText maps U+0021–U+00FF and U+F020–U+F0FF through a symbol font and leaves everything else', () => {
  expect(symbolText('Symbol', 'abg')).toBe('αβγ')
  expect(symbolText('symbol', 'a\tb Ω')).toBe('α\tβ Ω')
  expect(symbolText('Wingdings', 'J\uF04A\uF021')).toBe('☺☺✏')
  expect(symbolText('Webdings', 'a b')).toBe('� �')
  expect([symbolText('Arial', 'abc'), symbolText(undefined, 'abc'), symbolText('Symbol', '')]).toEqual([
    'abc',
    'abc',
    '',
  ])
  expect([
    isSymbolFont('SYMBOL'),
    isSymbolFont('Wingdings 3'),
    isSymbolFont('webdings'),
    isSymbolFont('Arial'),
    isSymbolFont(undefined),
  ]).toEqual([true, true, true, false, false])
})

it('symbolsIn takes the font of each character by its range: ascii up to U+007F, hAnsi above (ECMA-376 §17.3.2.26)', () => {
  // ascii Symbol, hAnsi a text font: the letters are Greek, é and ¥ stay.
  expect(symbolsIn('symbol', undefined, 'aé¥ b')).toBe('αé¥ β')
  // The other way round: the letters stay; ¥ (0xA5) and U+F061 are Symbol's ∞ and α.
  expect(symbolsIn(undefined, 'symbol', 'a¥\uF061')).toBe('a∞α')
  // The last codes of one range and the first of the other: U+007F takes ascii's font, U+0080 hAnsi's.
  expect(symbolsIn('symbol', 'wingdings', '~\u007F\u0080')).toBe('∼�⓪')
  expect(symbolsIn(undefined, 'wingdings', '\u007F\u0080')).toBe('\u007F⓪')
  // One font for both ranges is symbolText.
  expect(symbolsIn('symbol', 'symbol', 'aé¥\uF061')).toBe('α�∞α')
  expect(symbolText('Symbol', 'aé¥\uF061')).toBe('α�∞α')
  expect(symbolsIn(undefined, undefined, 'aé\uF061')).toBe('aé\uF061')
})
