// @ts-check
// pnpm smoke:workerd: runs the built ES module (dist/) in workerd, the Cloudflare Workers runtime. A scratch folder
// holds a worker, the ES modules of dist/ (cli.js and libreoffice.js left out: they import node:*), every real-file
// fixture that has a snapshot and its snapshot, and a Cap'n Proto config that embeds them all. `workerd test` calls
// the worker's test handler, which reads each fixture from a Uint8Array, a Blob and a ReadableStream, and once more
// with EDGE_LIMITS, and throws when a result differs from its snapshot.
//
//   node scripts/workerd-smoke.mjs [--root <dir>] [--long <dir>]
//
// With --long, <dir> holds <format>.bin for each of LONG_FORMATS: a document that takes at least 400 ms to read in
// Node (test/unit/scripts/workerd-long.test.ts writes them; pnpm smoke:workerd does both). The worker reads each with
// a 10 ms AbortSignal.timeout, once with the runtime's clock and once with performance.now() held still, and throws
// unless both reads reject with a TimeoutError. Open-source workerd advances performance.now() during CPU work, so
// only the second read takes the path of Cloudflare Workers, whose clock stands still: there only the turns the
// library gives the event loop every FROZEN_CLOCK_TICKS steps let the timer fire before the end.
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

const USAGE = 'usage: node scripts/workerd-smoke.mjs [--root <dir>] [--long <dir>]'
const SNAPSHOTS = 'test/e2e/__snapshots__'
const FIXTURES = 'test/fixtures/real'
/** The formats of the long documents --long reads, in the order of SAMPLE_FORMATS (test/helpers/samples.ts). */
const LONG_FORMATS = ['docx', 'xlsx', 'pptx', 'xlsb']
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
    // A long document of each format with a 10 ms timeout, read twice: with the runtime's clock, and with
    // performance.now() held still. Open-source workerd advances its clock during CPU work; Cloudflare Workers does
    // not, and there the timer fires only on the turns the library gives the event loop every FROZEN_CLOCK_TICKS steps.
    const long = env.LONG ?? []
    const read = (i) =>
      extract(new Uint8Array(env['L' + i]), { signal: AbortSignal.timeout(10) }).then(
        (r) => 'status ' + r.status,
        (e) => (e?.name === 'TimeoutError' ? 'TimeoutError' : 'rejected with ' + String(e?.name ?? e)),
      )
    for (const [i, name] of long.entries()) {
      const outcome = await read(i)
      if (outcome !== 'TimeoutError') failures.push(name + ' (timeout: ' + outcome + ')')
      const own = Object.getOwnPropertyDescriptor(performance, 'now')
      const at = performance.now()
      Object.defineProperty(performance, 'now', { value: () => at, configurable: true, writable: true })
      try {
        if (performance.now() !== at) failures.push(name + ' (performance.now() could not be held still)')
        const held = await read(i)
        if (held !== 'TimeoutError') failures.push(name + ', clock held still (timeout: ' + held + ')')
      } finally {
        // Put back as it was: an own property of performance, or none (the prototype's).
        if (own === undefined) delete performance.now
        else Object.defineProperty(performance, 'now', own)
      }
    }
    if (failures.length > 0) throw new Error('workerd smoke: FAILED:\\n' + failures.join('\\n'))
    console.log('workerd smoke: ' + env.NAMES.length + ' files, all results match their snapshots')
    if (long.length > 0) console.log('workerd smoke: ' + long.length + ' long documents time out after 10 ms')
  },
}
`

/** @param {string} a @param {string} b @returns {number} */
const byCodeUnit = (a, b) => (a < b ? -1 : a > b ? 1 : 0)

/**
 * The Cap'n Proto config: one service whose worker is worker.mjs and the modules of dist/, with the fixture names
 * (NAMES), each fixture (F<i>) and each snapshot (S<i>) as bindings; with `long`, after them the formats of the long
 * documents (LONG) and each long document (L<i>, long/<format>.bin).
 *
 * @param {{ names: readonly string[], modules: readonly string[], compatibilityDate: string,
 *   long?: readonly string[] }} o `modules` are file names inside dist/
 * @returns {string}
 */
export function configOf(o) {
  const q = JSON.stringify
  const long = o.long ?? []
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
    ...(long.length === 0
      ? []
      : [
          `    (name = "LONG", json = ${q(q(long))}),`,
          ...long.map((f, i) => `    (name = "L${i}", data = embed ${q(`long/${f}.bin`)}),`),
        ]),
    '  ],',
    `  compatibilityDate = ${q(o.compatibilityDate)},`,
    ');',
    '',
  ].join('\n')
}

/**
 * `--root <dir>` and `--long <dir>`, each at most once, in any order; undefined for anything else.
 *
 * @param {string[]} args
 * @returns {{ root?: string, long?: string } | undefined}
 */
function parse(args) {
  /** @type {{ root?: string, long?: string }} */
  const o = {}
  for (let i = 0; i < args.length; i += 2) {
    const [option, value] = [args[i], args[i + 1]]
    if (value === undefined) return undefined
    if (option === '--root' && o.root === undefined) o.root = value
    else if (option === '--long' && o.long === undefined) o.long = value
    else return undefined
  }
  return o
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
  const longDir = o.long === undefined ? undefined : resolve(o.long)
  if (longDir !== undefined)
    for (const f of LONG_FORMATS)
      if (!existsSync(join(longDir, `${f}.bin`))) {
        log(`${join(o.long ?? '', `${f}.bin`)} is missing; run pnpm smoke:workerd`)
        return 2
      }
  const long = longDir === undefined ? [] : LONG_FORMATS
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
    for (const sub of ['dist', 'fixtures', 'snapshots', 'long']) mkdirSync(join(dir, sub))
    writeFileSync(join(dir, 'worker.mjs'), WORKER_SOURCE)
    for (const m of modules) copyFileSync(join(dist, m), join(dir, 'dist', m))
    for (const name of names) {
      copyFileSync(join(root, FIXTURES, name), join(dir, 'fixtures', name))
      copyFileSync(join(root, SNAPSHOTS, `${name}.json`), join(dir, 'snapshots', `${name}.json`))
    }
    if (longDir !== undefined)
      for (const f of long) copyFileSync(join(longDir, `${f}.bin`), join(dir, 'long', `${f}.bin`))
    writeFileSync(
      join(dir, 'config.capnp'),
      configOf({ names, modules, compatibilityDate: workerd.compatibilityDate, long }),
    )

    // The filter is <const>:<service>:<entrypoint> for a .capnp config; a lone `config` would name a service.
    const run = spawnSync(workerd.default, ['test', 'config.capnp', 'config:*:*'], {
      cwd: dir,
      encoding: 'utf8',
      timeout: TIMEOUT_MS,
    })
    const output = `${run.stdout ?? ''}${run.stderr ?? ''}${run.error === undefined ? '' : `\n${run.error.message}`}`
    const passed = [`workerd smoke: ${names.length} files, all results match their snapshots`]
    if (long.length > 0) passed.push(`workerd smoke: ${long.length} long documents time out after 10 ms`)
    const lines = output.split(/\r?\n/)
    if (run.status === 0 && passed.every((want) => lines.some((line) => line.includes(want)))) {
      for (const line of passed) log(line)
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
