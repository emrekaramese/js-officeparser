import fc from 'fast-check'
import { FieldStack } from '../../../../src/formats/docx/fields.ts'

it('shows text only when every open field is in its result', () => {
  const f = new FieldStack(8, 'word/document.xml')
  expect(f.visible).toBe(true)
  f.begin()
  f.instruction(' IF ')
  expect(f.visible).toBe(false)
  f.begin()
  f.instruction(' MERGEFIELD Gender ')
  f.separate()
  expect(f.visible).toBe(false)
  expect(f.end()).toBe('')
  f.separate()
  expect(f.visible).toBe(true)
  expect(f.end()).toBe('')
  expect(f.end()).toBe('')
  expect(f.visible).toBe(true)
})
it('form fields hide their result and give their value at end', () => {
  const f = new FieldStack(8, 'p')
  f.begin()
  f.checkBox(true)
  f.instruction(' FORMCHECKBOX ')
  f.separate()
  expect(f.visible).toBe(false)
  expect(f.end()).toBe('☒')
  f.begin()
  f.instruction(' formcheckbox ')
  expect(f.end()).toBe('☐')
  f.begin()
  f.dropDown('Yeşil')
  f.instruction(' FORMDROPDOWN ')
  expect(f.end()).toBe('Yeşil')
  f.begin()
  f.dropDown('Yeşil')
  f.instruction(' FORMTEXT ')
  f.separate()
  expect(f.visible).toBe(true)
  expect(f.end()).toBe('')
})
it('fields nested deeper than maxXmlDepth are LIMIT_EXCEEDED', () => {
  const f = new FieldStack(2, 'word/document.xml')
  f.begin()
  f.begin()
  expect(() => f.begin()).toThrow(
    expect.objectContaining({ code: 'LIMIT_EXCEEDED', limit: 'maxXmlDepth', part: 'word/document.xml' }),
  )
})

describe('choices the rules leave open', () => {
  it('the limit error names maxXmlDepth', () => {
    const f = new FieldStack(1, 'word/footnotes.xml')
    f.begin()
    expect(() => f.begin()).toThrow('Fields are nested deeper than maxXmlDepth (1)')
  })
  it('the type is the first word of the first 64 characters, white space of any kind around it, in any case', () => {
    const typeOf = (...pieces: string[]) => {
      const f = new FieldStack(8, 'p')
      f.begin()
      f.checkBox(true)
      for (const piece of pieces) f.instruction(piece)
      return f.end()
    }
    expect(typeOf(' FORM', 'CHECK', 'BOX \\* MERGEFORMAT')).toBe('☒')
    expect(typeOf('\t\n FormCheckBox ')).toBe('☒')
    expect(typeOf('FORMCHECKBOX')).toBe('☒')
    expect(typeOf(' FORMCHECKBOXES ')).toBe('')
    expect(typeOf(' FORMCHECKBOX\\* MERGEFORMAT')).toBe('')
    expect(typeOf(' "FORMCHECKBOX" ')).toBe('')
    expect(typeOf(`${' '.repeat(52)}FORMCHECKBOX`)).toBe('☒')
    expect(typeOf(`${' '.repeat(53)}FORMCHECKBOX`)).toBe('')
    expect(typeOf(' '.repeat(60), 'FORMCHECKBOX')).toBe('')
  })
  it('the type decides visibility as the instruction grows, also in the result', () => {
    const f = new FieldStack(8, 'p')
    f.begin()
    f.separate()
    expect(f.visible).toBe(true)
    f.instruction('FORMDROP')
    expect(f.visible).toBe(true)
    f.instruction('DOWN')
    expect(f.visible).toBe(false)
    f.instruction(' x')
    expect(f.visible).toBe(false)
    f.end()
    expect(f.visible).toBe(true)
  })
  it('separate, instruction, checkBox and dropDown without an open field do nothing; separate twice is separate', () => {
    const f = new FieldStack(8, 'p')
    f.separate()
    f.instruction(' FORMCHECKBOX ')
    f.checkBox(true)
    f.dropDown('x')
    expect(f.visible).toBe(true)
    expect(f.end()).toBe('')
    f.begin()
    f.separate()
    f.separate()
    expect(f.visible).toBe(true)
    expect(f.end()).toBe('')
  })
  it('checkBox and dropDown set the value of the innermost open field; the last call counts', () => {
    const f = new FieldStack(8, 'p')
    f.begin()
    f.instruction(' FORMCHECKBOX ')
    f.checkBox(true)
    f.begin()
    f.instruction(' FORMDROPDOWN ')
    f.dropDown('a')
    f.dropDown('b')
    f.checkBox(false)
    expect(f.end()).toBe('b')
    expect(f.end()).toBe('☒')
    f.begin()
    f.instruction(' FORMCHECKBOX ')
    f.checkBox(true)
    f.checkBox(false)
    expect(f.end()).toBe('☐')
  })
  it('reset closes every open field, and the depth counts again from 0', () => {
    const f = new FieldStack(2, 'p')
    f.begin()
    f.begin()
    f.reset()
    expect(f.visible).toBe(true)
    expect(f.end()).toBe('')
    f.begin()
    f.begin()
    expect(f.visible).toBe(false)
  })
})

it('counts the text an open field hides for the outermost field that hides, and forgets it when that field ends', () => {
  const f = new FieldStack(8, 'p')
  expect(f.lost).toBe(0)
  f.hide(9) // nothing hides: not counted
  f.begin() // A, in its instruction
  f.hide(5)
  f.begin() // B, nested in A's instruction
  f.hide(2) // counted for A
  expect(f.end()).toBe('')
  expect(f.lost).toBe(7)
  expect(f.end()).toBe('')
  expect(f.lost).toBe(0)
})
it('an open field in its result has lost nothing; a field nested in it that never ends has', () => {
  const f = new FieldStack(8, 'p')
  f.begin()
  f.hide(3)
  f.separate()
  expect(f.lost).toBe(0)
  f.begin()
  f.hide(4)
  expect(f.lost).toBe(4)
  f.reset()
  expect(f.lost).toBe(0)
})
it('a SYMBOL or MACROBUTTON field without a result gives the text it shows; the instruction is kept to 255 characters', () => {
  const end = (...instruction: string[]) => {
    const f = new FieldStack(8, 'p')
    f.begin()
    for (const part of instruction) f.instruction(part)
    return f.end()
  }
  expect(end(' SYMBOL 183 ', '\\f "Symbol" \\s 11')).toBe('•')
  expect(end(' symbol 0xB0 \\f Symbol')).toBe('°')
  expect(end(' SYMBOL 252 \\f "Wingdings"')).toBe('✓')
  expect(end(' SYMBOL 8364 \\u ')).toBe('€')
  expect(end(' SYMBOL 97 \\f "Webdings" ')).toBe('�')
  expect([end(' SYMBOL x '), end(' SYMBOL '), end(' SYMBOLS 65 ')]).toEqual(['', '', ''])
  expect(end(' MACROBUTTON  AcceptAllChangesShown   Tıkla  ve yaz ')).toBe('Tıkla  ve yaz')
  expect([end(' MACROBUTTON NoMacro'), end(' MACROBUTTON ')]).toEqual(['', ''])
  expect(end(` MACROBUTTON M ${'a'.repeat(300)}`)).toBe('a'.repeat(240))
  // A field that has a result shows its result, not this text.
  const f = new FieldStack(8, 'p')
  f.begin()
  f.instruction(' SYMBOL 183 \\f "Symbol" ')
  f.separate()
  expect(f.end()).toBe('')
})
it('counts the characters of a MACROBUTTON display text that the instruction limit cuts, and none of other fields', () => {
  const end = (...instruction: string[]) => {
    const f = new FieldStack(8, 'p')
    f.begin()
    for (const part of instruction) f.instruction(part)
    return [f.end(), f.cut]
  }
  // ' MACROBUTTON M ' is 15 characters: 240 of the 300 are kept and 60 cut.
  expect(end(` MACROBUTTON M ${'a'.repeat(300)}`)).toEqual(['a'.repeat(240), 60])
  expect(end(' MACROBUTTON M ', 'a'.repeat(200), 'b'.repeat(100))).toEqual([`${'a'.repeat(200)}${'b'.repeat(40)}`, 60])
  // White space at the end is trimmed, kept or not; between two characters it is text, the kept part's included.
  expect(end(` MACROBUTTON M ${'a'.repeat(240)}`, ' \t ')).toEqual(['a'.repeat(240), 0])
  expect(end(` MACROBUTTON M ${'a'.repeat(238)}  `, ' b ')).toEqual(['a'.repeat(238), 4])
  // The display text, or the macro name, reaching past the limit.
  expect(end(` MACROBUTTON M${' '.repeat(250)}`, 'xyz ')).toEqual(['', 3])
  expect(end(` MACROBUTTON ${'n'.repeat(250)}`, 'n x')).toEqual(['', 1])
  expect(end(` MACROBUTTON ${' '.repeat(245)}`, ' name text')).toEqual(['', 4])
  // A surrogate pair the limit would split is left out whole: its two halves are cut, never one.
  expect(end(` MACROBUTTON M ${'a'.repeat(239)}😀b`)).toEqual(['a'.repeat(239), 3])
  expect(end(` MACROBUTTON M ${'a'.repeat(239)}`, '😀b')).toEqual(['a'.repeat(239), 3])
  // So is a pair whose halves come in two pieces, the first ending at the limit.
  expect(end(` MACROBUTTON M ${'a'.repeat(239)}\ud83d`, '\ude00b')).toEqual(['a'.repeat(239), 3])
  expect(end(` MACROBUTTON M ${'a'.repeat(238)}😀b`)).toEqual([`${'a'.repeat(238)}😀`, 1])
  // What fits is not cut; other fields show no instruction, whatever its length.
  expect(end(` MACROBUTTON M ${'a'.repeat(240)}`)).toEqual(['a'.repeat(240), 0])
  expect(end(` HYPERLINK "https://example.com/${'p'.repeat(400)}" `)).toEqual(['', 0])
  expect(end(` TOC \\o "1-3" ${'\\h '.repeat(150)}`)).toEqual(['', 0])
  // With a result, the result is shown: nothing is cut. A field that ends after it starts from nothing again.
  const f = new FieldStack(8, 'p')
  f.begin()
  f.instruction(` MACROBUTTON M ${'a'.repeat(300)}`)
  f.separate()
  expect([f.end(), f.cut]).toEqual(['', 0])
  f.begin()
  f.instruction(` MACROBUTTON M ${'a'.repeat(300)}`)
  f.begin()
  expect([f.end(), f.cut]).toEqual(['', 0])
  expect([f.end(), f.cut]).toEqual(['a'.repeat(240), 60])
  expect([f.end(), f.cut]).toEqual(['', 0])
})
it('a MACROBUTTON field shows what the whole instruction would, up to its first 255 characters, however it is split', () => {
  // The rule as a regular expression, lazy as it was written first; `cut` is what the whole instruction shows past it.
  const shown = (instruction: string) => /^\s*MACROBUTTON\s+\S+\s+(\S[\s\S]*?)\s*$/i.exec(instruction)?.[1] ?? ''
  const piece = fc.constantFrom(
    ...[' ', '\t', '\n', '\r\n', '\v', '\f', '\u00a0', '\u1680', '\u2003', '\u2028', '\u202f', '\u3000', '\ufeff'],
    ...['\u0085', '\u180e', '\u200b', 'a', 'bc', '"', '\\', 'MACROBUTTON', 'x'.repeat(40), ' '.repeat(40), '😀'],
    // The halves of a surrogate pair on their own, so that one of them can be the 255th character.
    ...['\ud83d', '\ude00'],
  )
  fc.assert(
    fc.property(
      // Kept parts that end in the white space after the type, in the macro name or in the white space after it.
      fc.constantFrom(
        ' MACROBUTTON ',
        'MACROBUTTON\t',
        ' macrobutton  ',
        ...[' ', 'n', 'n '].map((s) => ` MACROBUTTON ${s.repeat(240)}`),
      ),
      fc.array(piece, { maxLength: 150, size: 'max' }),
      // Where the instruction is split into pieces: anywhere, and often around the limit.
      fc.array(fc.oneof(fc.nat({ max: 600 }), fc.integer({ min: 250, max: 260 })), { maxLength: 6 }),
      (type, pieces, at) => {
        const instruction = type + pieces.join('')
        const ends = [...new Set(at.map((i) => Math.min(i, instruction.length)))].sort((a, b) => a - b)
        const f = new FieldStack(8, 'p')
        f.begin()
        let from = 0
        for (const end of [...ends, instruction.length]) {
          f.instruction(instruction.slice(from, end))
          from = end
        }
        const text = f.end()
        // The first 255 characters, or 254 when the 255th is the first half of a surrogate pair.
        const high = instruction.charCodeAt(254)
        const kept = high >= 0xd800 && high <= 0xdbff ? 254 : 255
        expect(text).toBe(shown(instruction.slice(0, kept)))
        expect(f.cut).toBe(shown(instruction).length - text.length)
      },
    ),
    { numRuns: 5000 },
  )
})
