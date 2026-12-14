// RK numbers (MS-XLS RkNumber, MS-XLSB RkNumber), shared by the XLSB and XLS readers.

// Only the high word is ever written, so the low word stays 0.
const scratch = new DataView(new ArrayBuffer(8))

/**
 * Decodes an RK number: fX100 (bit 0) divides the value by 100; fInt (bit 1) makes the upper 30 bits a signed
 * integer, otherwise they are the high 30 bits of a float64 whose low 34 bits are zero. A signed and an unsigned
 * read of the same 32 bits give the same result. Non-finite results (float bit patterns) are returned as they are.
 */
export function decodeRk(rk: number): number {
  let value: number
  if (rk & 2) {
    value = (rk | 0) >> 2
  } else {
    scratch.setUint32(0, (rk & 0xfffffffc) >>> 0)
    value = scratch.getFloat64(0)
  }
  return rk & 1 ? value / 100 : value
}
