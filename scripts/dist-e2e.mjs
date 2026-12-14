// @ts-check
// pnpm test:dist: reads every real-file fixture that has a snapshot through the built package (dist/), as an ES module
// and as CommonJS, and compares each result with its snapshot in test/e2e/__snapshots__. Every fixture is read through
// the root entry; a result that is not an error is read again through the entry of its family (docx, xlsx or pptx),
// except an XLSB, which only the root entry reads.
//
//   node scripts/dist-e2e.mjs [--esm-only] [--root <dir>]
//
// Exit codes: 0 every result matches, 1 a result differs, 2 a wrong call or no build.
import { existsSync, readdirSync, readFileSync } from 'node:fs'
import { createRequire } from 'node:module'
import { join, resolve } from 'node:path'
import { fileURLToPath, pathToFileURL } from 'node:url'

const USAGE = 'usage: node scripts/dist-e2e.mjs [--esm-only] [--root <dir>]'
const SNAPSHOTS = 'test/e2e/__snapshots__'
const FIXTURES = 'test/fixtures/real'

/** @typedef {(bytes: Uint8Array) => Promise<any>} Extract */

/**
 * A result as test/e2e/real-files.test.ts writes it into its snapshot.
 *
 * @param {any} r
 * @returns {string}
 */
export function shape(r) {
  return JSON.stringify(
    { status: r.status, text: r.text, blocks: r.blocks, warnings: r.warnings, hidden: r.hidden },
    null,
    2,
  )
}

/** @param {string} a @param {string} b @returns {number} */
const byCodeUnit = (a, b) => (a < b ? -1 : a > b ? 1 : 0)

/**
 * @param {string[]} args
 * @returns {{ esmOnly: boolean, root?: string } | undefined}
 */
function parse(args) {
  /** @type {{ esmOnly: boolean, root?: string }} */
  const o = { esmOnly: false }
  for (let i = 0; i < args.length; i++) {
    const arg = args[i]
    const value = args[i + 1]
    if (arg === '--esm-only' && !o.esmOnly) o.esmOnly = true
    else if (arg === '--root' && o.root === undefined && value !== undefined) {
      o.root = value
      i++
    } else return undefined
  }
  return o
}

/**
 * The extract function of an entry of dist/, loaded as an ES module or as CommonJS.
 *
 * @param {string} dist
 * @param {'esm' | 'cjs'} kind
 * @param {string} entry
 * @returns {Promise<Extract>}
 */
async function load(dist, kind, entry) {
  if (kind === 'esm') return (await import(pathToFileURL(join(dist, `${entry}.js`)).href)).extract
  return createRequire(import.meta.url)(join(dist, `${entry}.cjs`)).extract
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
  const names = readdirSync(join(root, SNAPSHOTS))
    .filter((f) => f.endsWith('.json') && f !== 'MANIFEST.json')
    .map((f) => f.slice(0, -'.json'.length))
    .sort(byCodeUnit)

  /** @type {Map<string, number>} "<format> <entry>" → files read through it, in the order first seen */
  const counts = new Map()
  /** @type {string[]} */
  const failures = []
  /** @type {Map<string, Extract>} */
  const loaded = new Map()
  /**
   * Reads the file through one entry and records a failure when the result differs from the snapshot or the call
   * rejects.
   *
   * @param {'esm' | 'cjs'} kind
   * @param {string} entry
   * @param {string} name
   * @param {Uint8Array} bytes
   * @param {string} want
   * @returns {Promise<any>} the result, undefined when extract rejected
   */
  const check = async (kind, entry, name, bytes, want) => {
    const key = `${kind} ${entry}`
    counts.set(key, (counts.get(key) ?? 0) + 1)
    let extract = loaded.get(key)
    if (extract === undefined) {
      extract = await load(dist, kind, entry)
      loaded.set(key, extract)
    }
    let result
    try {
      result = await extract(new Uint8Array(bytes))
    } catch {
      failures.push(`${name}: ${key}`)
      return undefined
    }
    if (shape(result) !== want) failures.push(`${name}: ${key}`)
    return result
  }

  /** @type {Array<'esm' | 'cjs'>} */
  const kinds = o.esmOnly ? ['esm'] : ['esm', 'cjs']
  for (const kind of kinds)
    for (const name of names) {
      const bytes = new Uint8Array(readFileSync(join(root, FIXTURES, name)))
      const want = readFileSync(join(root, SNAPSHOTS, `${name}.json`), 'utf8')
      const r = await check(kind, 'index', name, bytes, want)
      if (r === undefined || r.status === 'error' || r.inputFormat === 'xlsb') continue
      await check(kind, String(r.format), name, bytes, want)
    }

  log(`dist e2e: ${names.length} files; ${[...counts].map(([key, n]) => `${key} ${n}`).join(', ')}`)
  if (failures.length === 0) {
    log('all results match their snapshots')
    return 0
  }
  log('FAILED:')
  for (const line of failures) log(line)
  return 1
}

if (process.argv[1] !== undefined && import.meta.url === pathToFileURL(process.argv[1]).href)
  process.exitCode = await main(process.argv.slice(2))
