import { crc32Update } from '../../../src/zip/crc32.ts'

const crc = (...parts: Uint8Array[]) => (parts.reduce((c, p) => crc32Update(c, p), 0xffffffff) ^ 0xffffffff) >>> 0

it('computes the CRC-32 that ZIP uses, whatever the chunks', () => {
  const data = new TextEncoder().encode('123456789')
  expect(crc(data)).toBe(0xcbf43926)
  expect(crc(data.subarray(0, 4), data.subarray(4))).toBe(0xcbf43926)
  expect([crc(), crc(new Uint8Array(0))]).toEqual([0, 0])
  expect(crc(new Uint8Array(1000).fill(0xff))).toBe(crc(new Uint8Array(999).fill(0xff), Uint8Array.of(0xff)))
})
