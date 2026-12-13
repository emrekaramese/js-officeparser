import { readdirSync, readFileSync, statSync } from 'node:fs'
import { join, posix, relative, sep } from 'node:path'

const pkg = JSON.parse(readFileSync('package.json', 'utf8'))
const walk = (d: string): string[] =>
  readdirSync(d).flatMap((f) => (statSync(join(d, f)).isDirectory() ? walk(join(d, f)) : [join(d, f)]))

it('has no runtime dependencies and no install scripts (Ek A O2)', () => {
  expect(pkg.dependencies ?? {}).toEqual({})
  for (const k of ['preinstall', 'install', 'postinstall']) expect(pkg.scripts?.[k]).toBeUndefined()
})

it('has a one-line description and the keywords of spec §13', () => {
  // Without a description npm takes the README's first paragraph as the package description.
  expect(typeof pkg.description).toBe('string')
  expect(pkg.description).toMatch(/^[A-Z][^\n]{30,200}[.]$/)
  expect(pkg.description).not.toMatch(/alpha|[>*`#[\]]/i)
  expect(pkg.description).toBe(
    'Extracts plain text and structured blocks from Office documents (DOCX, XLSX and PPTX now, legacy formats next) with zero dependencies, in Node.js, Bun, Deno, browsers and edge runtimes.',
  )
  expect(pkg.keywords).toEqual([
    'docx',
    'xlsx',
    'pptx',
    'ooxml',
    'office',
    'word',
    'excel',
    'powerpoint',
    'text-extraction',
    'parser',
    'zero-dependency',
    'browser',
    'edge',
    'cloudflare-workers',
    'deno',
    'bun',
  ])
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

/** `source` without its comments: only code is checked. */
const stripComments = (source: string): string =>
  source.replace(/\/\*[\s\S]*?\*\//g, '').replace(/(^|[^:])\/\/.*$/gm, '$1')

/**
 * Why each import of `file` (a CLI module, path relative to the repository) would put core code into dist/cli.js; empty
 * when there is none. The CLI build bundles every module it imports except the root entry, which it imports from
 * dist/index.js (tsdown.config.ts), so a CLI module may import only other CLI modules, the root entry and Node
 * built-ins. `import type` and `export type` are erased, so they may also name src/api/types.
 */
function cliImportViolations(file: string, source: string): string[] {
  const code = stripComments(source)
  const problems: string[] = []
  const statement = /(?:^|[;}\n])\s*(import|export)\s+(type\s+)?(?:[^'";]*?\sfrom\s*)?(['"])([^'"]+)\3/g
  for (const [, , type, , specifier = ''] of code.matchAll(statement)) {
    if (specifier.startsWith('node:')) continue
    const target = specifier.startsWith('.') ? posix.normalize(posix.join(posix.dirname(file), specifier)) : undefined
    const allowed =
      target !== undefined &&
      (target === 'src/index' || target.startsWith('src/cli/') || (type !== undefined && target === 'src/api/types'))
    if (!allowed) problems.push(`${type === undefined ? '' : 'type '}import of ${specifier}`)
  }
  for (const [call] of code.matchAll(/\b(?:import|require)\s*\(/g)) problems.push(`dynamic ${call.trim()}`)
  return problems
}

it('the CLI imports only CLI modules, the root entry and Node built-ins, so it never bundles core code again', () => {
  const cli = ['src/cli.ts', ...walk(join('src', 'cli'))].map((f) => relative('.', f).split(sep).join('/'))
  expect(cli).toContain('src/cli/run.ts')
  for (const file of cli) expect(cliImportViolations(file, readFileSync(file, 'utf8')), file).toEqual([])

  // The check itself: what it lets through, and what it catches.
  const verdicts = (source: string) => cliImportViolations('src/cli/run.ts', source)
  expect(
    verdicts(
      "import { readFile } from 'node:fs/promises'\nimport { extract } from '../index'\n" +
        "import type { Warning } from '../api/types'\nimport { oneLine } from './text'\n" +
        "// import { DocError } from '../api/errors'\nconst s = 'not an import from ../core/run'\n",
    ),
  ).toEqual([])
  expect(verdicts("import { DocError } from '../api/errors'")).toEqual(['import of ../api/errors'])
  expect(verdicts("import { type Warning } from '../api/types'")).toEqual(['import of ../api/types'])
  expect(verdicts("import type { Ctx } from '../core/context'")).toEqual(['type import of ../core/context'])
  expect(verdicts("export { normalizeText } from '../text/normalize'")).toEqual(['import of ../text/normalize'])
  expect(verdicts("import {\n  extract,\n  detectFormat,\n} from '../pptx'")).toEqual(['import of ../pptx'])
  expect(verdicts("import 'fflate'")).toEqual(['import of fflate'])
  expect(verdicts("const run = await import('../core/run')")).toEqual(['dynamic import('])
  expect(cliImportViolations('src/cli.ts', "import { runCli } from './cli/run'")).toEqual([])
  expect(cliImportViolations('src/cli.ts', "import { extract } from './pptx'")).toEqual(['import of ./pptx'])
})

it('exports EXTRACTOR_VERSION = 2', async () => {
  expect((await import('../../src/index.ts')).EXTRACTOR_VERSION).toBe(2)
})
