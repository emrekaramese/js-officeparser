// @ts-check
// pnpm smoke:workerd: runs the built ES module (dist/) in workerd, the Cloudflare Workers runtime. A scratch folder
// holds a worker, the ES modules of dist/ (cli.js and libreoffice.js left out: they import node:*), every real-file
// fixture that has a snapshot and its snapshot, and a Cap'n Proto config that embeds them all. `workerd test` calls
// the worker's test handler, which reads each fixture from a Uint8Array, a Blob and a ReadableStream, and once more
// with EDGE_LIMITS, and throws when a result differs from its snapshot.
//
//   node scripts/workerd-smoke.mjs [--root <dir>]
//
// This tests the runtime's APIs (DecompressionStream('deflate-raw'), Blob, streams, AbortSignal.timeout), not the
// platform's memory and CPU limits: open-source workerd does not apply them.
//
// Exit codes: 0 every result matches, 1 a result differs or workerd fails, 2 a wrong call or no build.
import { spawnSync } from 'node:child_process'
import { copyFileSync, existsSync, mkdirSync, mkdtempSync, readdirSync, rmSync, writeFileSync } from 'node:fs'
import { createRequire } from 'node:module'
import { tmpdir } from 'node:os'
import { join, resolve } from 'node:path'
import { fileURLToPath, pathToFileURL } from 'node:url'

const USAGE = 'usage: node scripts/workerd-smoke.mjs [--root <dir>]'
const SNAPSHOTS = 'test/e2e/__snapshots__'
const FIXTURES = 'test/fixtures/real'
/** dist/ files that import node:* and so cannot load in workerd. */
const NODE_ONLY = new Set(['cli.js', 'libreoffice.js'])
const TIMEOUT_MS = 120_000
/** How much of workerd's output a failure shows. */
const TAIL_CHARS = 2000

/** The worker: its test handler reads every fixture and throws when a result differs from its snapshot. */
const WORKER_SOURCE = `import { EDGE_LIMITS, extract } from './dist/index.js'
const shape = (r) => JSON.stringify({ status: r.status, text: r.text, blocks: r.blocks, warnings: r.warnings, hidden: r.hidden }, null, 2)
export default {
  async test(_controller, env) {
    const failures = []
    for (const [i, name] of env.NAMES.entries()) {
      const bytes = new Uint8Array(env['F' + i])
      const want = env['S' + i]
      const inputs = { Uint8Array: () => bytes, Blob: () => new Blob([bytes]), ReadableStream: () => new Blob([bytes]).stream() }
      for (const [kind, make] of Object.entries(inputs)) if (shape(await extract(make())) !== want) failures.push(name + ' (' + kind + ')')
      const edge = await extract(bytes, { limits: EDGE_LIMITS, signal: AbortSignal.timeout(30000) })
      if (shape(edge) !== want) failures.push(name + ' (EDGE_LIMITS)')
    }
    if (failures.length > 0) throw new Error('workerd smoke: FAILED:\\n' + failures.join('\\n'))
    console.log('workerd smoke: ' + env.NAMES.length + ' files, all results match their snapshots')
  },
}
`

/** @param {string} a @param {string} b @returns {number} */
const byCodeUnit = (a, b) => (a < b ? -1 : a > b ? 1 : 0)

/**
 * The Cap'n Proto config: one service whose worker is worker.mjs and the modules of dist/, with the fixture names
 * (NAMES), each fixture (F<i>) and each snapshot (S<i>) as bindings.
 *
 * @param {{ names: readonly string[], modules: readonly string[], compatibilityDate: string }} o `modules` are file
 *   names inside dist/
 * @returns {string}
 */
export function configOf(o) {
  const q = JSON.stringify
  return [
    'using Workerd = import "/workerd/workerd.capnp";',
    '',
    'const config :Workerd.Config = (',
    '  services = [ (name = "smoke", worker = .smoke) ],',
    ');',
    '',
    'const smoke :Workerd.Worker = (',
    '  modules = [',
    `    (name = ${q('worker.mjs')}, esModule = embed ${q('worker.mjs')}),`,
    ...o.modules.map((m) => `    (name = ${q(`dist/${m}`)}, esModule = embed ${q(`dist/${m}`)}),`),
    '  ],',
    '  bindings = [',
    `    (name = "NAMES", json = ${q(q(o.names))}),`,
    ...o.names.flatMap((name, i) => [
      `    (name = "F${i}", data = embed ${q(`fixtures/${name}`)}),`,
      `    (name = "S${i}", text = embed ${q(`snapshots/${name}.json`)}),`,
    ]),
    '  ],',
    `  compatibilityDate = ${q(o.compatibilityDate)},`,
    ');',
    '',
  ].join('\n')
}

/**
 * @param {string[]} args
 * @returns {{ root?: string } | undefined}
 */
function parse(args) {
  if (args.length === 0) return {}
  if (args.length === 2 && args[0] === '--root' && args[1] !== undefined) return { root: args[1] }
  return undefined
}

/**
 * @param {string[]} args
 * @param {(line: string) => void} [log]
 * @returns {Promise<number>} the exit code
 */
export async function main(args, log = (line) => console.log(line)) {
  const o = parse(args)
  if (o === undefined) {
    log(USAGE)
    return 2
  }
  const root = o.root === undefined ? fileURLToPath(new URL('..', import.meta.url)) : resolve(o.root)
  const dist = join(root, 'dist')
  if (!existsSync(join(dist, 'index.js'))) {
    log('dist/index.js is missing; run pnpm build first')
    return 2
  }
  /** @type {{ default: string, compatibilityDate: string }} */
  const workerd = createRequire(import.meta.url)('workerd')

  const modules = readdirSync(dist)
    .filter((f) => f.endsWith('.js') && !NODE_ONLY.has(f))
    .sort(byCodeUnit)
  const names = readdirSync(join(root, SNAPSHOTS))
    .filter((f) => f.endsWith('.json') && f !== 'MANIFEST.json')
    .map((f) => f.slice(0, -'.json'.length))
    .sort(byCodeUnit)

  const dir = mkdtempSync(join(tmpdir(), 'js-officeparser-workerd-'))
  try {
    for (const sub of ['dist', 'fixtures', 'snapshots']) mkdirSync(join(dir, sub))
    writeFileSync(join(dir, 'worker.mjs'), WORKER_SOURCE)
    for (const m of modules) copyFileSync(join(dist, m), join(dir, 'dist', m))
    for (const name of names) {
      copyFileSync(join(root, FIXTURES, name), join(dir, 'fixtures', name))
      copyFileSync(join(root, SNAPSHOTS, `${name}.json`), join(dir, 'snapshots', `${name}.json`))
    }
    writeFileSync(join(dir, 'config.capnp'), configOf({ names, modules, compatibilityDate: workerd.compatibilityDate }))

    // The filter is <const>:<service>:<entrypoint> for a .capnp config; a lone `config` would name a service.
    const run = spawnSync(workerd.default, ['test', 'config.capnp', 'config:*:*'], {
      cwd: dir,
      encoding: 'utf8',
      timeout: TIMEOUT_MS,
    })
    const output = `${run.stdout ?? ''}${run.stderr ?? ''}${run.error === undefined ? '' : `\n${run.error.message}`}`
    const passed = `workerd smoke: ${names.length} files, all results match their snapshots`
    if (run.status === 0 && output.split(/\r?\n/).some((line) => line.includes(passed))) {
      log(passed)
      return 0
    }
    log(['workerd smoke: FAILED', output.slice(-TAIL_CHARS)].join('\n'))
    return 1
  } finally {
    rmSync(dir, { recursive: true, force: true, maxRetries: 5, retryDelay: 100 })
  }
}

if (process.argv[1] !== undefined && import.meta.url === pathToFileURL(process.argv[1]).href)
  process.exitCode = await main(process.argv.slice(2))
