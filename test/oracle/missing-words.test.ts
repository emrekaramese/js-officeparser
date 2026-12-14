// The oracle's word comparison (roadmap §9.6). Ungated: it runs in every `pnpm test` and starts no process.
import { readFileSync } from 'node:fs'
import { missingWords } from '../helpers/oracle.ts'

it('returns the reference words the native text lacks, as a multiset, case- and form-insensitive', () => {
  expect(missingWords('Hello world', 'hello World')).toEqual([])
  expect(missingWords('a b', 'a b b c')).toEqual(['b', 'c'])
  expect(missingWords('öğün 42', 'Öğün 42 x2')).toEqual(['x2'])
  expect(missingWords('café', 'café')).toEqual([])
  expect(missingWords('', '— … !')).toEqual([])
})

it('gives every allowlist entry its words and a concrete reason', () => {
  for (const name of ['allowlist.json', 'direct-allowlist.json']) {
    const allowlist: unknown = JSON.parse(readFileSync(new URL(name, import.meta.url), 'utf8'))
    expect(allowlist, name).toBeTypeOf('object')
    for (const [file, entry] of Object.entries(allowlist as Record<string, unknown>)) {
      expect(Object.keys(entry as object).sort(), file).toEqual(['reason', 'words'])
      const { words, reason } = entry as { words: unknown; reason: unknown }
      expect(Array.isArray(words) && words.length > 0 && words.every((w) => typeof w === 'string'), file).toBe(true)
      expect(typeof reason === 'string' && reason.trim().length > 0, file).toBe(true)
    }
  }
})
