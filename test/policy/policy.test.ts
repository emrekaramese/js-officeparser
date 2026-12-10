import { readdirSync, readFileSync, statSync } from 'node:fs'
import { join } from 'node:path'

const pkg = JSON.parse(readFileSync('package.json', 'utf8'))
const walk = (d: string): string[] =>
  readdirSync(d).flatMap((f) => (statSync(join(d, f)).isDirectory() ? walk(join(d, f)) : [join(d, f)]))

it('has no runtime dependencies and no install scripts (Ek A O2)', () => {
  expect(pkg.dependencies ?? {}).toEqual({})
  for (const k of ['preinstall', 'install', 'postinstall']) expect(pkg.scripts?.[k]).toBeUndefined()
})

it('core never imports node:* or touches Node globals', () => {
  const core = walk('src').filter((f) => f.endsWith('.ts') && !f.startsWith(join('src', 'cli')))
  for (const f of core) {
    // Strip comments: only code is checked
    const s = readFileSync(f, 'utf8')
      .replace(/\/\*[\s\S]*?\*\//g, '')
      .replace(/(^|[^:])\/\/.*$/gm, '$1')
    expect(s, f).not.toMatch(/from ['"]node:|require\(|\bprocess\.|\bBuffer\s*[.(]|globalThis\.\w+\s*=(?!=)/)
    expect(s, f).not.toMatch(/\bfetch\(|XMLHttpRequest|WebSocket|\bimport\(|\beval\(|new Function\(|new Worker\(/) // Ek A O3: no network access, no dynamic code
  }
})

it('exports EXTRACTOR_VERSION = 1', async () => {
  expect((await import('../../src/index.ts')).EXTRACTOR_VERSION).toBe(1)
})
