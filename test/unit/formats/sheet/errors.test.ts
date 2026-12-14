import { describe, expect, it } from 'vitest'
import { errorText } from '../../../../src/formats/sheet/errors.ts'

describe('errorText', () => {
  it.each([
    [0x00, '#NULL!'],
    [0x07, '#DIV/0!'],
    [0x0f, '#VALUE!'],
    [0x17, '#REF!'],
    [0x1d, '#NAME?'],
    [0x24, '#NUM!'],
    [0x2a, '#N/A'],
    [0x2b, '#GETTING_DATA'],
    [0x01, '#N/A'],
    [0xff, '#N/A'],
  ])('errorText(%i) is %s', (code, text) => {
    expect(errorText(code)).toBe(text)
  })
})
