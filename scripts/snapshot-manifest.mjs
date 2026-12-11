// @ts-check
// The snapshot gate (roadmap §9.4, G1): test/e2e/__snapshots__/MANIFEST.json records the SHA-256 of every file
// snapshot and of the real fixture it was made from, so a changed output is always a deliberate, reviewed change.
//   node scripts/snapshot-manifest.mjs [--check|--write]
import { createHash } from 'node:crypto'
import { existsSync, readdirSync, readFileSync, writeFileSync } from 'node:fs'
import { join } from 'node:path'
import { fileURLToPath, pathToFileURL } from 'node:url'

/** @typedef {{ fixture: string, snapshot: string }} Entry */
/** @typedef {{ releasedExtractorVersion: number, snapshots: Record<string, Entry> }} Manifest */

export const MANIFEST_PATH = 'test/e2e/__snapshots__/MANIFEST.json'
const SNAPSHOTS = 'test/e2e/__snapshots__'
const FIXTURES = 'test/fixtures/real'

/** @param {string} path @returns {string} */
const sha256 = (path) => createHash('sha256').update(readFileSync(path)).digest('hex')

/** @param {string} a @param {string} b @returns {number} */
const byName = (a, b) => (a < b ? -1 : a > b ? 1 : 0)

/**
 * Every snapshot (a `*.json` next to the manifest, the manifest excluded) with the hash of its bytes and of its
 * fixture (`''` when the fixture is missing), keyed by file name in sorted order.
 *
 * @param {string} root
 * @returns {Record<string, Entry>}
 */
export function actualEntries(root) {
  /** @type {Record<string, Entry>} */
  const entries = {}
  const names = readdirSync(join(root, SNAPSHOTS))
    .filter((f) => f.endsWith('.json') && f !== 'MANIFEST.json')
    .sort(byName)
  for (const name of names) {
    const fixture = join(root, FIXTURES, name.slice(0, -'.json'.length))
    entries[name] = {
      fixture: existsSync(fixture) ? sha256(fixture) : '',
      snapshot: sha256(join(root, SNAPSHOTS, name)),
    }
  }
  return entries
}

/**
 * The problems between the manifest and the files, sorted.
 *
 * @param {Manifest} manifest
 * @param {Record<string, Entry>} actual
 * @returns {string[]}
 */
export function checkManifest(manifest, actual) {
  /** @type {string[]} */
  const problems = []
  const recorded = new Map(Object.entries(manifest.snapshots))
  for (const [name, entry] of Object.entries(actual)) {
    const was = recorded.get(name)
    if (was === undefined) problems.push(`missing from the manifest: ${name}`)
    else if (was.fixture !== entry.fixture || was.snapshot !== entry.snapshot) problems.push(`changed: ${name}`)
    if (entry.fixture === '') problems.push(`no fixture for: ${name}`)
  }
  for (const name of recorded.keys()) if (!Object.hasOwn(actual, name)) problems.push(`no longer a snapshot: ${name}`)
  return problems.sort(byName)
}

/**
 * The manifest that records `actual`. A snapshot that changed while its fixture did not needs an EXTRACTOR_VERSION
 * above the released one; those entries are `rejected`. New and removed entries and regenerated fixtures (D25) pass.
 *
 * @param {Manifest} manifest
 * @param {Record<string, Entry>} actual
 * @param {number} extractorVersion
 * @returns {{ manifest: Manifest, rejected: string[] }}
 */
export function writeManifest(manifest, actual, extractorVersion) {
  /** @type {string[]} */
  const rejected = []
  if (!(extractorVersion > manifest.releasedExtractorVersion)) {
    const recorded = new Map(Object.entries(manifest.snapshots))
    for (const [name, entry] of Object.entries(actual)) {
      const was = recorded.get(name)
      if (was !== undefined && was.fixture === entry.fixture && was.snapshot !== entry.snapshot)
        rejected.push(`snapshot changed without a new EXTRACTOR_VERSION: ${name}`)
    }
  }
  return { manifest: { releasedExtractorVersion: manifest.releasedExtractorVersion, snapshots: actual }, rejected }
}

/**
 * The EXTRACTOR_VERSION `src/api/version.ts` exports.
 *
 * @param {string} root
 * @returns {number}
 */
export function readExtractorVersion(root) {
  const source = readFileSync(join(root, 'src/api/version.ts'), 'utf8')
  const match = /export const EXTRACTOR_VERSION: number = (\d+)/.exec(source)
  if (match?.[1] === undefined) throw new Error('EXTRACTOR_VERSION not found in src/api/version.ts')
  return Number(match[1])
}

/** @param {string} root @returns {Manifest} */
function readManifest(root) {
  const path = join(root, MANIFEST_PATH)
  if (!existsSync(path)) return { releasedExtractorVersion: readExtractorVersion(root), snapshots: {} }
  return JSON.parse(readFileSync(path, 'utf8'))
}

/** @param {string[]} args @returns {number} the exit code */
function main(args) {
  const root = fileURLToPath(new URL('..', import.meta.url))
  const mode = args.length === 0 ? '--check' : args[0]
  if (args.length > 1 || (mode !== '--check' && mode !== '--write')) {
    process.stderr.write('usage: node scripts/snapshot-manifest.mjs [--check|--write]\n')
    return 2
  }
  const manifest = readManifest(root)
  const actual = actualEntries(root)
  if (mode === '--check') {
    const problems = checkManifest(manifest, actual)
    for (const p of problems) process.stderr.write(`${p}\n`)
    return problems.length === 0 ? 0 : 1
  }
  const next = writeManifest(manifest, actual, readExtractorVersion(root))
  if (next.rejected.length > 0) {
    for (const p of next.rejected) process.stderr.write(`${p}\n`)
    return 1
  }
  writeFileSync(join(root, MANIFEST_PATH), `${JSON.stringify(next.manifest, null, 2)}\n`)
  return 0
}

if (process.argv[1] !== undefined && import.meta.url === pathToFileURL(process.argv[1]).href)
  process.exitCode = main(process.argv.slice(2))
