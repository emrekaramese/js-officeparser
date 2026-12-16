import { readdirSync, readFileSync, statSync } from 'node:fs'
import { join, posix, relative, sep } from 'node:path'
import { extract } from '../../src/index.ts'

const pkg = JSON.parse(readFileSync('package.json', 'utf8'))
const walk = (d: string): string[] =>
  readdirSync(d).flatMap((f) => (statSync(join(d, f)).isDirectory() ? walk(join(d, f)) : [join(d, f)]))

it('has no runtime dependencies and no install scripts (Ek A O2)', () => {
  expect(pkg.dependencies ?? {}).toEqual({})
  for (const k of ['preinstall', 'install', 'postinstall']) expect(pkg.scripts?.[k]).toBeUndefined()
})

it('has a one-line description in the present tense and keywords for what it reads', async () => {
  // Without a description npm takes the README's first paragraph as the package description.
  expect(typeof pkg.description).toBe('string')
  expect(pkg.description).toMatch(/^[A-Z][^\n]{30,200}[.]$/)
  expect(pkg.description).not.toMatch(/alpha|[>*`#[\]]/i)
  expect(pkg.description).not.toMatch(/\bplanned\b|\bbeing added\b|\bnext\b|\bsoon\b|\bnow\b|\d+\.\d+\.\d+/i)
  for (const name of ['DOCX', 'XLSX', 'PPTX']) expect(pkg.description).toContain(name)
  const keywords: string[] = pkg.keywords
  expect(new Set(keywords).size).toBe(keywords.length)
  for (const keyword of keywords) expect(keyword).toMatch(/^[a-z0-9]+(-[a-z0-9]+)*$/)
  expect(keywords).toEqual(expect.arrayContaining(['docx', 'xlsx', 'pptx', 'text-extraction']))
  for (const keyword of ['libreoffice', 'pdf', 'ocr']) expect(keywords).not.toContain(keyword)
  // A keyword that names a file type is one the root entry point reads without a converter.
  const samples: Record<string, string> = {
    doc: 'legacy-word.doc',
    xls: 'legacy-calc.xls',
    ppt: 'legacy-impress.ppt',
    odt: 'legacy-word.odt',
    ods: 'legacy-calc.ods',
    odp: 'legacy-impress.odp',
    rtf: 'legacy-word.rtf',
  }
  for (const [keyword, file] of Object.entries(samples)) {
    if (!keywords.includes(keyword)) continue
    expect((await extract(readFileSync(`test/fixtures/real/${file}`))).status, keyword).not.toBe('error')
  }
})

it('names no format it does not read, and no use it does not serve, among its keywords', () => {
  const keywords: string[] = pkg.keywords
  const notRead = ['csv', 'tsv', 'html', 'epub', 'tex', 'latex', 'txt', 'md', 'odg', 'pdf']
  for (const keyword of [...notRead, 'ocr', 'markdown', 'rag', 'llm', 'libreoffice'])
    expect(keywords, keyword).not.toContain(keyword)
})

it('names browsers and edge runtimes only where CI runs the package in them (roadmap v2 §7.5)', () => {
  const ci = readFileSync('.github/workflows/ci.yml', 'utf8')
  const environments = readFileSync('docs/environments.md', 'utf8')
  const browser =
    /\bbrowsers?\b/i.test(pkg.description) ||
    pkg.keywords.includes('browser') ||
    /^\| Chromium +\| Tested in CI/m.test(environments)
  const workerd =
    /\bedge\b|\bworkers\b/i.test(pkg.description) ||
    pkg.keywords.includes('edge') ||
    pkg.keywords.includes('cloudflare-workers') ||
    /^\| Cloudflare Workers[^|]*\| Tested in CI/m.test(environments)
  if (browser) expect(ci).toContain('- run: pnpm smoke:browser\n')
  if (workerd) expect(ci).toContain('- run: pnpm smoke:workerd\n')
})

it('exports js-officeparser/libreoffice for Node.js, with its types and its size budget', () => {
  expect(pkg.exports['./libreoffice'].node).toEqual({
    import: { types: './dist/libreoffice.d.ts', default: './dist/libreoffice.js' },
    require: { types: './dist/libreoffice.d.cts', default: './dist/libreoffice.cjs' },
  })
  expect(Object.keys(pkg.exports['./libreoffice'])).toEqual(['node', 'default'])
  // Types only: a resolver without the node condition (TypeScript's bundler resolution) finds the types, and no file to run.
  expect(pkg.exports['./libreoffice'].default).toEqual({ types: './dist/libreoffice.d.ts' })
  expect(Object.keys(pkg.exports).at(-1)).toBe('./package.json')
  expect(pkg.typesVersions['*'].libreoffice).toEqual(['./dist/libreoffice.d.cts'])
  const budget = pkg['size-limit'].find((e: { path: string }) => e.path === 'dist/libreoffice.js')
  expect(budget).toMatchObject({ gzip: true })
  expect(Number.parseFloat(budget.limit)).toBeLessThanOrEqual(8)
  expect(pkg.scripts.typecheck).toContain('tsc -p tsconfig.libreoffice.json --noEmit')
  expect(pkg.scripts['check:pkg']).toBe('publint --strict && attw --pack .')
})

it('core never imports node:* or touches Node globals', () => {
  const core = walk('src').filter(
    (f) => f.endsWith('.ts') && !f.startsWith(join('src', 'cli')) && !f.startsWith(join('src', 'libreoffice')),
  )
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
 * when there is none. The CLI build bundles every module it imports except the root entry and the libreoffice entry,
 * which it imports from dist/index.js and dist/libreoffice.js (tsdown.config.ts), so a CLI module may import only
 * other CLI modules, those two entries and Node built-ins. `import type` and `export type` are erased, so they may also
 * name src/api/types.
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
      (target === 'src/index' ||
        target === 'src/libreoffice' ||
        target.startsWith('src/cli/') ||
        (type !== undefined && target === 'src/api/types'))
    if (!allowed) problems.push(`${type === undefined ? '' : 'type '}import of ${specifier}`)
  }
  for (const [call] of code.matchAll(/\b(?:import|require)\s*\(/g)) problems.push(`dynamic ${call.trim()}`)
  return problems
}

it('the CLI imports only CLI modules, the root and libreoffice entries and Node built-ins, so it never bundles core code again', () => {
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
  expect(verdicts("import { libreOffice } from '../libreoffice'")).toEqual([])
  expect(verdicts("import { convertFile } from '../libreoffice/convert'")).toEqual(['import of ../libreoffice/convert'])
  expect(cliImportViolations('src/cli.ts', "import { runCli } from './cli/run'")).toEqual([])
  expect(cliImportViolations('src/cli.ts', "import { extract } from './pptx'")).toEqual(['import of ./pptx'])
})

const LIBREOFFICE_NODE = new Set([
  'node:child_process',
  'node:fs',
  'node:fs/promises',
  'node:os',
  'node:path',
  'node:url',
])
// (?<![.\w$]) lets a method call such as /x/.exec(s) through; only the child_process functions are caught.
const LIBREOFFICE_FORBIDDEN =
  /(?<![.\w$])(?:exec|execSync|execFile|execFileSync|fork)\s*\(|\bshell\s*:\s*true|\bfetch\s*\(|\beval\s*\(|new Function\s*\(|new Worker\s*\(|XMLHttpRequest|WebSocket/g

/** From node:child_process only `spawn` (and types) may be imported: a namespace, a default or any other name could reach exec or fork. */
function childProcessClauseViolations(statementText: string): string[] {
  // The statement regex starts at a `;`, a `}` or a newline: drop that delimiter before reading the clause.
  const text = statementText.replace(/^[;}\s]+/, '')
  if (/^import\s*['"]/.test(text)) return []
  const parsed = /^(?:import|export)\s+(type\s+)?([^'"]*?)\s*from\s*['"]/.exec(text)
  if (parsed === null) return ['child_process import not understood']
  if (parsed[1] !== undefined) return []
  const clause = (parsed[2] ?? '').trim()
  // Whitelist: the clause must be exactly `{ ... }`, each item `spawn`, `spawn as id` or `type Name` (`as id`).
  if (clause.startsWith('*')) return ['child_process namespace import']
  if (/^[\w$]/.test(clause)) return ['child_process default import']
  const list = /^\{([^{}]*)\}$/.exec(clause)?.[1]
  if (list === undefined) return ['child_process import not understood']
  const problems: string[] = []
  for (const item of list.split(',')) {
    const entry = item.trim()
    if (entry === '' || /^type\s+[\w$]+(?:\s+as\s+[\w$]+)?$/.test(entry)) continue
    if (/^spawn(?:\s+as\s+[\w$]+)?$/.test(entry)) continue
    problems.push(`child_process import of ${entry.split(/\s+as\s+/)[0]?.trim() ?? ''}`)
  }
  return problems
}

/** Why `file` (a src/libreoffice* module) breaks roadmap §6: imports, dynamic code, a shell or the network. */
function libreofficeImportViolations(file: string, source: string): string[] {
  const code = stripComments(source)
  const problems: string[] = []
  const statement = /(?:^|[;}\n])\s*(import|export)\s+(type\s+)?(?:[^'";]*?\sfrom\s*)?(['"])([^'"]+)\3/g
  for (const [statementText = '', , type, , specifier = ''] of code.matchAll(statement)) {
    if (specifier.startsWith('node:')) {
      if (!LIBREOFFICE_NODE.has(specifier)) problems.push(`import of ${specifier}`)
      else if (specifier === 'node:child_process') problems.push(...childProcessClauseViolations(statementText))
      continue
    }
    const target = specifier.startsWith('.') ? posix.normalize(posix.join(posix.dirname(file), specifier)) : undefined
    const allowed =
      target !== undefined &&
      (target.startsWith('src/libreoffice/') || (type !== undefined && target.startsWith('src/')))
    if (!allowed) problems.push(`import of ${specifier}`)
  }
  for (const [call] of code.matchAll(/\b(?:import|require)\s*\(/g)) problems.push(`dynamic ${call.trim()}`)
  for (const [match] of code.matchAll(LIBREOFFICE_FORBIDDEN))
    problems.push(match.replace(/\s+/g, ' ').replace(/\s*\($/, '('))
  return problems
}

it('the LibreOffice converter imports a few Node built-ins, its own modules and core types only, and never reaches the network', () => {
  const files = ['src/libreoffice.ts', ...walk(join('src', 'libreoffice'))].map((f) =>
    relative('.', f).split(sep).join('/'),
  )
  for (const file of files) expect(libreofficeImportViolations(file, readFileSync(file, 'utf8')), file).toEqual([])
  for (const file of files) {
    const code = stripComments(readFileSync(file, 'utf8'))
    if (/\bspawn\s*\(/.test(code)) {
      expect(file).toBe('src/libreoffice/process.ts')
      expect(code).toContain('shell: false')
    }
  }
  const v = (s: string) => libreofficeImportViolations('src/libreoffice/convert.ts', s)
  expect(
    v(
      "import { spawn } from 'node:child_process'\nimport type { Converter } from '../api/types'\n" +
        "import { runSoffice } from './process'\nimport type { Ctx } from '../core/context'\n",
    ),
  ).toEqual([])
  expect(v("import * as cp from 'node:child_process'")).toEqual(['child_process namespace import'])
  expect(v("import { exec as run } from 'node:child_process'")).toEqual(['child_process import of exec'])
  expect(v("import cp from 'node:child_process'")).toEqual(['child_process default import'])
  expect(v("import { spawn, type ChildProcess } from 'node:child_process'")).toEqual([])
  expect(v("import type { ChildProcess } from 'node:child_process'")).toEqual([])
  expect(v("import {spawn} from 'node:child_process';\nimport * as cp from 'node:child_process'")).toEqual([
    'child_process namespace import',
  ])
  expect(v("const a=1;import * as cp from 'node:child_process'")).toEqual(['child_process namespace import'])
  expect(v("import { spawn } from 'node:child_process';\nimport { exec } from 'node:child_process';")).toEqual([
    'child_process import of exec',
  ])
  expect(v("const a = 1;import type { ChildProcess } from 'node:child_process'")).toEqual([])
  expect(v("export * from 'node:child_process'")).toEqual(['child_process namespace import'])
  expect(v("export type * from 'node:child_process'")).toEqual([])
  expect(v("import { request } from 'node:https'")).toEqual(['import of node:https'])
  expect(v("import { DEFAULT_LIMITS } from '../api/limits'")).toEqual(['import of ../api/limits'])
  expect(v("import { type Limits } from '../api/types'")).toEqual(['import of ../api/types'])
  expect(v("import 'fflate'")).toEqual(['import of fflate'])
  expect(v("const m = await import('node:fs')")).toEqual(['dynamic import('])
  expect(v("execFile('soffice')")).toEqual(['execFile('])
  expect(v('const m = /^a/.exec(s)')).toEqual([])
  expect(v('spawn(p, a, { shell: true })')).toEqual(['shell: true'])
  expect(v("await fetch('http://x')")).toEqual(['fetch('])
  expect(
    libreofficeImportViolations('src/libreoffice.ts', "export { libreOffice } from './libreoffice/converter'"),
  ).toEqual([])
})

it('exports EXTRACTOR_VERSION = 4', async () => {
  expect((await import('../../src/index.ts')).EXTRACTOR_VERSION).toBe(4)
})

it('ships one minified ES module for browsers, the docs and the security policy, within fixed size ceilings', () => {
  expect(pkg.files).toEqual(expect.arrayContaining(['dist', 'docs', 'CHANGELOG.md', 'SECURITY.md']))
  const limits = Object.fromEntries(
    (pkg['size-limit'] as Array<{ path: string; limit: string; gzip: boolean }>).map((e) => [e.path, e]),
  )
  expect([limits['dist/index.js']?.limit, limits['dist/js-officeparser.min.js']?.limit]).toEqual(['130 kB', '130 kB'])
  for (const path of ['dist/docx.js', 'dist/pptx.js', 'dist/xlsx.js', 'dist/cli.js', 'dist/libreoffice.js']) {
    expect(limits[path]?.limit, path).toMatch(/^\d+ kB$/)
    expect(Number.parseInt(limits[path]?.limit ?? '', 10), path).toBeLessThan(130)
  }
  // The ceilings Plan 16 task 12 wrote (measured, rounded up to a whole kB, plus 1 kB). They rise only with the
  // developer's approval, which changes this list in the same commit.
  expect(Object.fromEntries(Object.entries(limits).map(([path, e]) => [path, e.limit]))).toEqual({
    'dist/index.js': '130 kB',
    'dist/js-officeparser.min.js': '130 kB',
    'dist/docx.js': '50 kB',
    'dist/pptx.js': '37 kB',
    'dist/xlsx.js': '45 kB',
    'dist/cli.js': '6 kB',
    'dist/libreoffice.js': '6 kB',
  })
  for (const entry of Object.values(limits)) expect(entry.gzip).toBe(true)
  const config = readFileSync('tsdown.config.ts', 'utf8')
  expect(config).toContain("'js-officeparser.min': 'src/index.ts'")
  expect(config).toContain('minify: true')
})

it('SECURITY.md says which versions get fixes, how to report, what to expect and what is in scope', () => {
  const security = readFileSync('SECURITY.md', 'utf8')
  for (const heading of ['Supported versions', 'Reporting a vulnerability', 'What to expect', 'Scope'])
    expect(security).toContain(`\n## ${heading}\n`)
  expect(security).toContain('/security/advisories/new')
  // In scope: the library, the command-line tool reading a file and the code of js-officeparser/libreoffice; out of
  // scope: LibreOffice itself (Plan 16 decision 24).
  const [inScope = '', outOfScope] = security.slice(security.indexOf('\n## Scope\n')).split('\nOut of scope:\n')
  for (const part of ['`extract`', 'command-line tool', 'the code of `js-officeparser/libreoffice`'])
    expect(inScope, part).toContain(part)
  expect(outOfScope).toMatch(/^\n- LibreOffice itself\./)
})
