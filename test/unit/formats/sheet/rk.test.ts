import { describe, expect, it } from 'vitest'
import { decodeRk } from '../../../../src/formats/sheet/rk.ts'

describe('decodeRk', () => {
  it.each([
    [0x3ff00000, 1], // float, high 30 bits of 1.0
    [0x3fe00000, 0.5],
    [0x3ff00001, 0.01], // fX100 on 1.0
    [0xbff80000, -1.5], // float with the sign bit set
    [0xbff80000 | 0, -1.5], // the same bits as a signed int
    [0xbff80001, -0.015], // negative float with fX100
    [22, 5], // fInt: 5 << 2 | 2
    [(-5 << 2) | 2, -5], // signed 30-bit integer
    [((-5 << 2) | 2) >>> 0, -5], // the same bits read as u32
    [(12345 << 2) | 3, 123.45], // fInt and fX100
    [0x7ffffffe, 536870911], // largest positive integer
    [0x7ff00000, Number.POSITIVE_INFINITY], // float bit patterns that are not finite come back as they are
    [0xfff00000, Number.NEGATIVE_INFINITY],
    [0x7ff80001, Number.NaN], // NaN, fX100
  ])('decodeRk(%i) is %d', (rk, n) => {
    expect(decodeRk(rk)).toBe(n)
  })
})
