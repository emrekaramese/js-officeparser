// The CRC-32 of ZIP entries (APPNOTE.TXT §4.4.7), checked as a part is read (CEK-17).

let table: Uint32Array | undefined

/**
 * The running CRC-32 (the one ZIP uses: polynomial 0xEDB88320, reflected) after `bytes`. Start with 0xFFFFFFFF; the
 * final value is `(crc ^ 0xFFFFFFFF) >>> 0`. The table is built on the first call, never when the module loads.
 */
export function crc32Update(crc: number, bytes: Uint8Array): number {
  table ??= makeTable()
  const t = table
  let c = crc
  for (let i = 0; i < bytes.length; i++) c = (t[(c ^ (bytes[i] as number)) & 0xff] as number) ^ (c >>> 8)
  return c
}

function makeTable(): Uint32Array {
  const t = new Uint32Array(256)
  for (let n = 0; n < 256; n++) {
    let c = n
    for (let k = 0; k < 8; k++) c = c & 1 ? 0xedb88320 ^ (c >>> 1) : c >>> 1
    t[n] = c
  }
  return t
}
