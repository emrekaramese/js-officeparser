// @ts-check
// pnpm corpus:fetch: puts the pinned real-file corpus in test/corpus/files/poi and checks it file by file against
// test/corpus/poi.manifest.json. The corpus is the test-data folder of Apache POI at one commit, taken from GitHub's
// source archive of that commit; neither the files nor the archive enter git or the npm package.
//
//   node scripts/corpus-fetch.mjs                     verifies the folder; fetches it again when it is missing or differs
//   node scripts/corpus-fetch.mjs --archive <file>    uses an archive already on disk instead of downloading it
//   node scripts/corpus-fetch.mjs --write-manifest --commit <sha>
//                                                     pins a new commit: unpacks its archive and writes the manifest
//   --root <dir>                                      another repository root (the tests use it)
//
// Exit codes: 0 verified, 1 the fetch or the check failed, 2 a wrong call or no manifest.
import { spawnSync } from 'node:child_process'
import { createHash } from 'node:crypto'
import { existsSync, mkdirSync, readFileSync, renameSync, rmSync, statSync, writeFileSync } from 'node:fs'
import { open } from 'node:fs/promises'
import { dirname, join } from 'node:path'
import { pathToFileURL } from 'node:url'
import { byCodeUnit, MANIFEST, POI_DIR, ROOT, sha256, walk } from './corpus-lib.mjs'

/** @typedef {[path: string, bytes: number, sha256: string]} ManifestFile */
/**
 * @typedef {{
 *   schema: 1, name: string, source: string, license: string, commit: string, root: string, archive: string,
 *   treeDigest: string, totalBytes: number, files: ManifestFile[]
 * }} Manifest
 */

/** Where the corpus comes from; the commit is the one pinned in the manifest. */
const POI_SOURCE = Object.freeze({
  name: 'poi',
  source: 'https://github.com/apache/poi',
  license: 'Apache-2.0',
  root: 'test-data',
})

const USAGE =
  'usage: node scripts/corpus-fetch.mjs [--archive <file.tar.gz>] [--write-manifest --commit <sha>] [--root <dir>]'
const MIB = 1024 * 1024
/** A progress line is written each time this many more bytes have been downloaded. */
const PROGRESS_BYTES = 32 * MIB
/** How many problems are listed before the count. */
const SHOWN_PROBLEMS = 10

/**
 * The object id git gives a file with these bytes: SHA-1 of `blob <length>\0` followed by the bytes.
 *
 * @param {Uint8Array} bytes
 * @returns {string}
 */
export function gitBlobSha1(bytes) {
  return createHash('sha1').update(`blob ${bytes.length}\0`).update(bytes).digest('hex')
}

/**
 * One digest for a tree of files, whatever the order of `entries`: the SHA-256 of the UTF-8 lines
 * `<path>\t<bytes>\t<git sha1>\n`, sorted by path in code unit order.
 *
 * @param {ReadonlyArray<readonly [path: string, bytes: number, gitSha1: string]>} entries
 * @returns {string}
 */
export function treeDigest(entries) {
  const lines = [...entries]
    .sort((a, b) => byCodeUnit(a[0], b[0]))
    .map(([path, bytes, sha1]) => `${path}\t${bytes}\t${sha1}\n`)
  return createHash('sha256').update(lines.join(''), 'utf8').digest('hex')
}

/**
 * The manifest of the files under `dir`. Throws when the folder holds anything but directories and regular files.
 *
 * @param {string} dir
 * @param {Pick<Manifest, 'name' | 'source' | 'license' | 'commit' | 'root' | 'archive'>} meta
 * @returns {Manifest}
 */
export function buildManifest(dir, meta) {
  const { files, other } = walk(dir)
  if (other[0] !== undefined) throw new Error(`not a regular file: ${other[0]}`)
  /** @type {ManifestFile[]} */
  const entries = []
  /** @type {Array<[path: string, bytes: number, gitSha1: string]>} */
  const blobs = []
  let totalBytes = 0
  for (const path of files) {
    const bytes = readFileSync(join(dir, path))
    entries.push([path, bytes.length, sha256(bytes)])
    blobs.push([path, bytes.length, gitBlobSha1(bytes)])
    totalBytes += bytes.length
  }
  return {
    schema: 1,
    name: meta.name,
    source: meta.source,
    license: meta.license,
    commit: meta.commit,
    root: meta.root,
    archive: meta.archive,
    treeDigest: treeDigest(blobs),
    totalBytes,
    files: entries,
  }
}

/**
 * The manifest as it is stored: the fields before `files` as JSON indented by two spaces, then one line per file.
 *
 * @param {Manifest} m
 * @returns {string}
 */
export function formatManifest(m) {
  const { files, ...head } = m
  const lines = files.map((f) => `    ${JSON.stringify(f)}`)
  return `${JSON.stringify(head, null, 2).slice(0, -2)},\n  "files": [\n${lines.join(',\n')}\n  ]\n}\n`
}

/**
 * Every way the files under `dir` differ from the manifest, in code unit order. The SHA-256 of a file is read only
 * when its size matches.
 *
 * @param {string} dir
 * @param {Manifest} manifest
 * @returns {string[]}
 */
export function verifyTree(dir, manifest) {
  const { files, other } = walk(dir)
  const found = new Set(files)
  const odd = new Set(other)
  /** @type {string[]} */
  const problems = other.map((path) => `not a regular file: ${path}`)
  const listed = new Set()
  for (const [path, bytes, hash] of manifest.files) {
    listed.add(path)
    if (!found.has(path)) {
      if (!odd.has(path)) problems.push(`missing: ${path}`)
      continue
    }
    const size = statSync(join(dir, path)).size
    if (size !== bytes) problems.push(`size: ${path} (${size}, manifest ${bytes})`)
    else if (sha256(readFileSync(join(dir, path))) !== hash) problems.push(`sha256: ${path}`)
  }
  for (const path of files) if (!listed.has(path)) problems.push(`not in the manifest: ${path}`)
  return problems.sort(byCodeUnit)
}

/**
 * Unpacks the root folder of a GitHub source archive (`<repository>-<commit>/<root>/…`) into `dest` with the system
 * `tar`, leaving out the folders above the files of `root`.
 *
 * @param {string} archive
 * @param {string} dest
 * @param {Pick<Manifest, 'source' | 'commit' | 'root'>} m
 * @returns {void}
 */
export function extractArchive(archive, dest, m) {
  const top = `${m.source.slice(m.source.lastIndexOf('/') + 1)}-${m.commit}`
  const strip = 1 + m.root.split('/').filter((part) => part !== '').length
  mkdirSync(dest, { recursive: true })
  const result = spawnSync('tar', ['-xzf', archive, '-C', dest, `--strip-components=${strip}`, `${top}/${m.root}`], {
    stdio: ['ignore', 'ignore', 'pipe'],
    encoding: 'utf8',
  })
  if (result.error !== undefined) throw new Error(`cannot run tar: ${result.error.message}`)
  if (result.status !== 0) {
    const last = result.stderr.trim().split('\n').at(-1) ?? ''
    throw new Error(`tar failed (exit ${result.status ?? result.signal}): ${last}`)
  }
}

/**
 * Downloads `url` to `path`, writing a line each time another 32 MiB has arrived.
 *
 * @param {string} url
 * @param {string} path
 * @param {(line: string) => void} log
 * @returns {Promise<void>}
 */
async function download(url, path, log) {
  const response = await fetch(url)
  if (response.status !== 200 || response.body === null) {
    await response.body?.cancel()
    throw new Error(`GET ${url} answered ${response.status}`)
  }
  const file = await open(path, 'w')
  try {
    let bytes = 0
    let next = PROGRESS_BYTES
    for await (const chunk of response.body) {
      await file.write(chunk)
      bytes += chunk.byteLength
      while (bytes >= next) {
        log(`downloaded ${next / MIB} MiB`)
        next += PROGRESS_BYTES
      }
    }
  } finally {
    await file.close()
  }
}

/**
 * Writes the first problems and returns their count.
 *
 * @param {string[]} problems
 * @param {(line: string) => void} log
 * @returns {number}
 */
function show(problems, log) {
  for (const p of problems.slice(0, SHOWN_PROBLEMS)) log(p)
  return problems.length
}

/**
 * @param {string[]} args
 * @returns {{ archive?: string, writeManifest: boolean, commit?: string, root?: string } | undefined}
 */
function parse(args) {
  /** @type {{ archive?: string, writeManifest: boolean, commit?: string, root?: string }} */
  const o = { writeManifest: false }
  for (let i = 0; i < args.length; i++) {
    const arg = args[i]
    if (arg === '--write-manifest') {
      o.writeManifest = true
      continue
    }
    const value = args[i + 1]
    if (value === undefined) return undefined
    if (arg === '--archive') o.archive = value
    else if (arg === '--commit') o.commit = value
    else if (arg === '--root') o.root = value
    else return undefined
    i++
  }
  if (o.commit !== undefined && !o.writeManifest) return undefined
  return o
}

/**
 * @param {string[]} args
 * @param {(line: string) => void} [log]
 * @returns {Promise<number>} the exit code
 */
export async function main(args, log = (line) => process.stdout.write(`${line}\n`)) {
  const o = parse(args)
  if (o === undefined) {
    log(USAGE)
    return 2
  }
  if (o.writeManifest && !/^[0-9a-f]{40}$/.test(o.commit ?? '')) {
    log('--write-manifest needs --commit <40 hex digits>')
    return 2
  }
  const root = o.root ?? ROOT
  const manifestPath = join(root, MANIFEST)
  const dir = join(root, POI_DIR)
  const incoming = `${dir}.incoming`

  /** @type {Manifest | undefined} */
  let manifest
  if (!o.writeManifest) {
    if (!existsSync(manifestPath)) {
      log(`${MANIFEST} is missing`)
      return 2
    }
    manifest = JSON.parse(readFileSync(manifestPath, 'utf8'))
  }

  /** @type {string | undefined} the archive this run downloaded, deleted at the end */
  let downloaded
  try {
    if (manifest !== undefined && existsSync(dir)) {
      const problems = verifyTree(dir, manifest)
      if (problems.length === 0) {
        log(verified(manifest))
        return 0
      }
      log(`${show(problems, log)} problem(s) in ${POI_DIR}; fetching it again`)
      rmSync(dir, { recursive: true, force: true })
    }

    const commit = manifest?.commit ?? o.commit ?? ''
    const meta = {
      name: manifest?.name ?? POI_SOURCE.name,
      source: manifest?.source ?? POI_SOURCE.source,
      license: manifest?.license ?? POI_SOURCE.license,
      commit,
      root: manifest?.root ?? POI_SOURCE.root,
      archive: manifest?.archive ?? `https://codeload.github.com/apache/poi/tar.gz/${commit}`,
    }

    let archive = o.archive
    if (archive === undefined) {
      const files = dirname(dir)
      mkdirSync(files, { recursive: true })
      downloaded = join(files, `.${meta.name}-${meta.commit}.tar.gz`)
      log(`downloading ${meta.archive}`)
      await download(meta.archive, `${downloaded}.part`, log)
      renameSync(`${downloaded}.part`, downloaded)
      archive = downloaded
    }

    rmSync(incoming, { recursive: true, force: true })
    extractArchive(archive, incoming, meta)

    if (manifest === undefined) {
      manifest = buildManifest(incoming, meta)
      mkdirSync(dirname(manifestPath), { recursive: true })
      writeFileSync(manifestPath, formatManifest(manifest))
      log(`manifest: ${manifest.files.length} files, ${manifest.totalBytes} bytes, tree digest ${manifest.treeDigest}`)
    } else {
      const problems = verifyTree(incoming, manifest)
      if (problems.length > 0) {
        log(`${show(problems, log)} problem(s): the archive does not hold the files of the manifest`)
        rmSync(incoming, { recursive: true, force: true })
        return 1
      }
    }

    rmSync(dir, { recursive: true, force: true })
    renameSync(incoming, dir)
    log(verified(manifest))
    return 0
  } catch (error) {
    rmSync(incoming, { recursive: true, force: true })
    log(`corpus-fetch: ${error instanceof Error ? error.message : String(error)}`)
    return 1
  } finally {
    if (downloaded !== undefined) {
      rmSync(downloaded, { force: true })
      rmSync(`${downloaded}.part`, { force: true })
    }
  }
}

/**
 * @param {Manifest} m
 * @returns {string}
 */
function verified(m) {
  return `corpus ${m.name}: ${m.files.length} files, ${m.totalBytes} bytes, verified`
}

if (process.argv[1] !== undefined && import.meta.url === pathToFileURL(process.argv[1]).href)
  process.exitCode = await main(process.argv.slice(2))
