import { Zip, ZipDeflate, ZipPassThrough } from 'fflate'

/** Modification time of every entry, so the same files always give the same bytes. */
const FIXED_DATE = new Date(2000, 0, 1)

/**
 * Builds a ZIP archive with fflate's streaming API, in `Object.keys(files)` order. Strings are written as UTF-8.
 * Level 0 stores the data, level 6 (the default) deflates it. zipSync is not used: depending on its version it drops
 * an entry named `__proto__` or crashes on it. The stream writes data descriptors (flag bit 3) and finishes
 * synchronously.
 */
export function zip(files: Record<string, string | Uint8Array>, opts: { level?: 0 | 6 | undefined } = {}): Uint8Array {
  const level = opts.level ?? 6
  const chunks: Uint8Array[] = []
  let failure: Error | undefined
  const z = new Zip((err, chunk) => {
    if (err) failure = err
    else chunks.push(chunk)
  })
  for (const name of Object.keys(files)) {
    const value = files[name] as string | Uint8Array
    const bytes = typeof value === 'string' ? new TextEncoder().encode(value) : value
    const e = level === 0 ? new ZipPassThrough(name) : new ZipDeflate(name, { level })
    e.mtime = FIXED_DATE
    z.add(e)
    e.push(bytes, true)
  }
  z.end()
  if (failure !== undefined) throw failure
  const out = new Uint8Array(chunks.reduce((n, c) => n + c.length, 0))
  let at = 0
  for (const c of chunks) {
    out.set(c, at)
    at += c.length
  }
  return out
}
