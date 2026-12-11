import type { ByteSource } from '../io/source'

/** What the first bytes of a file say it is (spec §8.5). */
export type MagicKind = 'zip' | 'cfb' | 'pdf' | 'rtf' | 'unknown'

/** The signatures, checked in order against the start of the file. */
const SIGNATURES: readonly (readonly [MagicKind, readonly number[]])[] = [
  // A local file header at byte 0 (ZIP@0): data before the archive is not accepted.
  ['zip', [0x50, 0x4b, 0x03, 0x04]],
  ['cfb', [0xd0, 0xcf, 0x11, 0xe0, 0xa1, 0xb1, 0x1a, 0xe1]],
  // %PDF-
  ['pdf', [0x25, 0x50, 0x44, 0x46, 0x2d]],
  // {\rtf
  ['rtf', [0x7b, 0x5c, 0x72, 0x74, 0x66]],
]

/** The number of bytes sniffMagic needs: the longest signature. */
const MAGIC_LENGTH = 8

/** Tells the container from the first bytes of a file; anything else, an empty file included, is 'unknown'. */
export function sniffMagic(head: Uint8Array): MagicKind {
  for (const [kind, signature] of SIGNATURES) if (signature.every((byte, i) => head[i] === byte)) return kind
  return 'unknown'
}

/** Reads the first bytes of `source` (fewer when it is shorter) and sniffs them; rejects like `source.read`. */
export async function readMagic(source: ByteSource): Promise<MagicKind> {
  return sniffMagic(await source.read(0, Math.min(MAGIC_LENGTH, source.size)))
}
