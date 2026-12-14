// @ts-check
// pnpm corpus:run: reads every file of a corpus folder with the built package, each in a Node process of its own
// under a heap and a time limit (scripts/corpus-worker.mjs), and writes a report, test/corpus/report.json by default.
// Whether the outcomes pass is for scripts/corpus-gate.mjs to say.
//
//   node scripts/corpus-run.mjs [--dir <folder> | --private] [--limits default|edge] [--include default|all]
//                               [--heap-mb <n>] [--timeout-ms <n>] [--jobs <n>] [--out <file>] [--lib <module>]
//
// --private reads the folder JS_OFFICEPARSER_PRIVATE_CORPUS names and writes test/corpus/report.private.json, which
// holds no file or folder name, error message or stderr text: each file is named by a hash of its content.
//
// Exit codes: 0 the run is complete, 2 a wrong call or a missing prerequisite.
import { spawn } from 'node:child_process'
import { existsSync, mkdirSync, readFileSync, statSync, writeFileSync } from 'node:fs'
import { availableParallelism } from 'node:os'
import { dirname, join, resolve } from 'node:path'
import { fileURLToPath, pathToFileURL } from 'node:url'
import {
  byCodeUnit,
  extensionOf,
  FATAL,
  MANIFEST,
  POI_DIR,
  PRIVATE_ENV,
  PRIVATE_REPORT,
  percentile,
  REPORT,
  ROOT,
  SLOW_MS,
  sha256,
  walk,
} from './corpus-lib.mjs'

/**
 * @typedef {{
 *   library: string, limits: 'default' | 'edge', include: 'default' | 'all', heapMb: number, timeoutMs: number
 * }} RunOptions
 */
/**
 * @typedef {{
 *   file: string, bytes: number, outcome: string, format?: string, inputFormat?: string, ms?: number,
 *   peakRssKb?: number, chars?: number, blocks?: number, warnings?: Record<string, number>, message?: string,
 *   exitCode?: number | null, signal?: string | null, stderrTail?: string
 * }} FileResult
 */
/**
 * @typedef {{
 *   files: number, fatal: number, outcomes: Record<string, number>,
 *   byExtension: Record<string, Record<string, number>>, warnings: Record<string, number>,
 *   ms: { total: number, p50: number, p95: number, max: number, maxFile: string },
 *   peakRssKb: { p50: number, p95: number, max: number, maxFile: string },
 *   slow: Array<{ file: string, ms: number }>
 * }} Summary
 */
/**
 * @typedef {{
 *   schema: 1, corpus: 'poi' | 'dir' | 'private', commit?: string,
 *   package: { version: string, extractorVersion: number }, node: string, platform: string,
 *   options: { limits: string, include: string, heapMb: number, timeoutMs: number, jobs: number },
 *   startedAt: string, wallMs: number, summary: Summary, files: FileResult[]
 * }} Report
 */

const USAGE =
  'usage: node scripts/corpus-run.mjs [--dir <folder> | --private] [--limits default|edge] [--include default|all] [--heap-mb <n>] [--timeout-ms <n>] [--jobs <n>] [--out <file>] [--lib <module>]'
const WORKER = fileURLToPath(new URL('./corpus-worker.mjs', import.meta.url))
const LIBRARY = 'dist/index.js'
/** How many characters of the worker's stderr a crash keeps. */
const STDERR_CHARS = 500
/** How many characters of the worker's stdout are kept; its result is one short line at the end. */
const STDOUT_CHARS = 1024 * 1024
/** A progress line is written each time this many more files are done. */
const PROGRESS_FILES = 200

/** @param {number} ms @returns {number} */
const tenths = (ms) => Math.round(ms * 10) / 10

/**
 * The worker's result: the last line of its stdout when that is a JSON object with a string `outcome`.
 *
 * @param {string} stdout
 * @returns {Omit<FileResult, 'file' | 'bytes'> | undefined}
 */
function resultLine(stdout) {
  const last = stdout.trimEnd().split('\n').at(-1) ?? ''
  try {
    const value = JSON.parse(last)
    if (value !== null && typeof value === 'object' && !Array.isArray(value) && typeof value.outcome === 'string')
      return value
  } catch {
    // not a result line: the worker is counted as crashed
  }
  return undefined
}

/**
 * Reads one file in a worker process of its own: `hang` when the time limit kills it (even after it printed a
 * result), the worker's line when it exits with 0, `crash` otherwise.
 *
 * @param {string} path
 * @param {RunOptions} o
 * @returns {Promise<Omit<FileResult, 'file' | 'bytes'>>}
 */
export function runOne(path, o) {
  return new Promise((settle) => {
    const start = performance.now()
    const child = spawn(
      process.execPath,
      [`--max-old-space-size=${o.heapMb}`, WORKER, o.library, path, o.limits, o.include],
      { stdio: ['ignore', 'pipe', 'pipe'] },
    )
    let stdout = ''
    let stderr = ''
    let timedOut = false
    let settled = false
    /** @param {Omit<FileResult, 'file' | 'bytes'>} result */
    const finish = (result) => {
      if (settled) return
      settled = true
      clearTimeout(timer)
      settle(result)
    }
    const timer = setTimeout(() => {
      timedOut = true
      child.kill('SIGKILL')
    }, o.timeoutMs)
    child.stdout.setEncoding('utf8')
    child.stderr.setEncoding('utf8')
    child.stdout.on('data', (/** @type {string} */ chunk) => {
      stdout += chunk
      if (stdout.length > STDOUT_CHARS) stdout = stdout.slice(-STDOUT_CHARS)
    })
    child.stderr.on('data', (/** @type {string} */ chunk) => {
      stderr = (stderr + chunk).slice(-STDERR_CHARS)
    })
    child.on('error', (error) => {
      // Only a process that never started ends here; any other error is followed by 'close'.
      if (child.pid === undefined)
        finish({ outcome: 'crash', exitCode: null, signal: null, stderrTail: error.message.slice(-STDERR_CHARS) })
    })
    child.on('close', (code, signal) => {
      if (timedOut) return finish({ outcome: 'hang', ms: tenths(performance.now() - start) })
      const line = code === 0 ? resultLine(stdout) : undefined
      if (line !== undefined) return finish(line)
      finish({ outcome: 'crash', exitCode: code, signal, stderrTail: stderr })
    })
  })
}

/**
 * The name a private report gives a file: `private:`, the first 12 hex digits of the SHA-256 of its content and, when
 * the name has one, its extension.
 *
 * @param {Uint8Array} bytes
 * @param {string} path
 * @returns {string}
 */
export function hiddenName(bytes, path) {
  const extension = extensionOf(path)
  return `private:${sha256(bytes).slice(0, 12)}${extension === '' ? '' : `.${extension}`}`
}

/**
 * Reads every regular file under `dir`, `jobs` workers at a time. The results are in path order whatever finishes
 * first; `progress` is called after each file. The worker always gets an absolute path, never one that starts with a
 * dash. With `hide`, each file is named by `hiddenName`, `message` and `stderrTail` are left out, and the results
 * are in the order of those names, since the order of the paths tells something too.
 *
 * @param {string} dir
 * @param {RunOptions & { jobs: number, hide?: boolean }} o
 * @param {(done: number, total: number) => void} [progress]
 * @returns {Promise<FileResult[]>}
 */
export async function runAll(dir, o, progress) {
  const base = resolve(dir)
  const { files } = walk(base)
  /** @type {FileResult[]} */
  const results = new Array(files.length)
  const run = { library: o.library, limits: o.limits, include: o.include, heapMb: o.heapMb, timeoutMs: o.timeoutMs }
  let next = 0
  let done = 0
  const lane = async () => {
    for (let i = next++; i < files.length; i = next++) {
      const file = /** @type {string} */ (files[i])
      const path = join(base, file)
      const bytes = statSync(path).size
      const result = await runOne(path, run)
      if (o.hide === true) {
        const { message: _message, stderrTail: _stderrTail, ...kept } = result
        results[i] = { file: hiddenName(readFileSync(path), file), bytes, ...kept }
      } else results[i] = { file, bytes, ...result }
      done++
      progress?.(done, files.length)
    }
  }
  await Promise.all(Array.from({ length: Math.max(1, Math.min(o.jobs, files.length)) }, lane))
  return o.hide === true ? results.sort((a, b) => byCodeUnit(a.file, b.file)) : results
}

/**
 * A map's entries as an object with its keys in code unit order.
 *
 * @template T
 * @param {Map<string, T>} map
 * @returns {Record<string, T>}
 */
function sortedObject(map) {
  return Object.fromEntries([...map].sort(([a], [b]) => byCodeUnit(a, b)))
}

/**
 * @param {Map<string, number>} map
 * @param {string} key
 * @param {number} n
 */
function add(map, key, n) {
  map.set(key, (map.get(key) ?? 0) + n)
}

/**
 * The 50th and 95th percentile and the largest value of one field, over the entries that hold it; `maxFile` is the
 * first entry with the largest value.
 *
 * @param {readonly FileResult[]} files
 * @param {'ms' | 'peakRssKb'} key
 * @returns {{ values: number[], p50: number, p95: number, max: number, maxFile: string }}
 */
function spread(files, key) {
  /** @type {number[]} */
  const values = []
  let max = 0
  let maxFile = ''
  for (const f of files) {
    const value = f[key]
    if (value === undefined) continue
    if (values.length === 0 || value > max) {
      max = value
      maxFile = f.file
    }
    values.push(value)
  }
  const sorted = [...values].sort((a, b) => a - b)
  return { values, p50: percentile(sorted, 0.5), p95: percentile(sorted, 0.95), max, maxFile }
}

/**
 * @param {readonly FileResult[]} files
 * @returns {Summary}
 */
export function summarize(files) {
  /** @type {Map<string, number>} */
  const outcomes = new Map()
  /** @type {Map<string, Map<string, number>>} */
  const byExtension = new Map()
  /** @type {Map<string, number>} */
  const warnings = new Map()
  let fatal = 0
  for (const f of files) {
    add(outcomes, f.outcome, 1)
    const extension = extensionOf(f.file) || '(none)'
    let counts = byExtension.get(extension)
    if (counts === undefined) {
      counts = new Map()
      byExtension.set(extension, counts)
    }
    add(counts, f.outcome, 1)
    if (FATAL.has(f.outcome)) fatal++
    for (const [code, n] of Object.entries(f.warnings ?? {})) add(warnings, code, n)
  }
  const ms = spread(files, 'ms')
  const rss = spread(files, 'peakRssKb')
  return {
    files: files.length,
    fatal,
    outcomes: sortedObject(outcomes),
    byExtension: Object.fromEntries(
      [...byExtension]
        .sort(([a], [b]) => byCodeUnit(a, b))
        .map(([extension, counts]) => [extension, sortedObject(counts)]),
    ),
    warnings: sortedObject(warnings),
    ms: {
      total: Math.round(ms.values.reduce((sum, value) => sum + value, 0)),
      p50: ms.p50,
      p95: ms.p95,
      max: ms.max,
      maxFile: ms.maxFile,
    },
    peakRssKb: { p50: rss.p50, p95: rss.p95, max: rss.max, maxFile: rss.maxFile },
    slow: files
      .flatMap((f) => (f.ms !== undefined && f.ms >= SLOW_MS ? [{ file: f.file, ms: f.ms }] : []))
      .sort((a, b) => byCodeUnit(a.file, b.file)),
  }
}

/**
 * @typedef {{
 *   dir?: string, private: boolean, limits: 'default' | 'edge', include: 'default' | 'all', heapMb: number,
 *   timeoutMs: number, jobs: number, out?: string, lib?: string
 * }} Args
 */

/**
 * @param {string} value
 * @returns {number | undefined}
 */
function positive(value) {
  return /^[1-9]\d*$/.test(value) && Number.isSafeInteger(Number(value)) ? Number(value) : undefined
}

/**
 * @param {string[]} args
 * @returns {Args | undefined}
 */
function parse(args) {
  /** @type {Args} */
  const o = {
    private: false,
    limits: 'default',
    include: 'default',
    heapMb: 512,
    timeoutMs: 60_000,
    jobs: Math.min(4, availableParallelism()),
  }
  for (let i = 0; i < args.length; i++) {
    const arg = args[i]
    if (arg === '--private') {
      o.private = true
      continue
    }
    const value = args[++i]
    if (value === undefined) return undefined
    if (arg === '--dir') o.dir = value
    else if (arg === '--out') o.out = value
    else if (arg === '--lib') o.lib = value
    else if (arg === '--limits') {
      if (value !== 'default' && value !== 'edge') return undefined
      o.limits = value
    } else if (arg === '--include') {
      if (value !== 'default' && value !== 'all') return undefined
      o.include = value
    } else if (arg === '--heap-mb' || arg === '--timeout-ms' || arg === '--jobs') {
      const n = positive(value)
      if (n === undefined) return undefined
      if (arg === '--heap-mb') o.heapMb = n
      else if (arg === '--timeout-ms') o.timeoutMs = n
      else o.jobs = n
    } else return undefined
  }
  return o
}

/** @param {string} path @returns {boolean} */
const isDirectory = (path) => existsSync(path) && statSync(path).isDirectory()

/** @param {string} path @returns {boolean} */
const isFile = (path) => existsSync(path) && statSync(path).isFile()

/**
 * @param {string[]} args
 * @param {Readonly<Record<string, string | undefined>>} [env]
 * @param {(line: string) => void} [log]
 * @returns {Promise<number>} the exit code
 */
export async function main(args, env = process.env, log = (line) => process.stdout.write(`${line}\n`)) {
  const o = parse(args)
  if (o === undefined) {
    log(USAGE)
    return 2
  }

  /** @type {'poi' | 'dir' | 'private'} */
  let corpus
  /** @type {string} */
  let dir
  if (o.private) {
    corpus = 'private'
    const named = env[PRIVATE_ENV]
    if (named === undefined || named === '') {
      log(`${PRIVATE_ENV} is not set: it names the folder of the private corpus`)
      return 2
    }
    if (o.dir !== undefined) {
      log('--private reads its folder from the environment; --dir cannot be given with it')
      return 2
    }
    dir = resolve(named)
    if (!isDirectory(dir)) {
      log('the corpus folder does not exist')
      return 2
    }
  } else if (o.dir === undefined) {
    corpus = 'poi'
    dir = join(ROOT, POI_DIR)
    if (!isDirectory(dir)) {
      log(`${POI_DIR} is missing; run pnpm corpus:fetch first`)
      return 2
    }
  } else {
    corpus = 'dir'
    dir = resolve(o.dir)
    if (!isDirectory(dir)) {
      log('the corpus folder does not exist')
      return 2
    }
  }

  const library = o.lib === undefined ? join(ROOT, LIBRARY) : resolve(o.lib)
  if (!isFile(library)) {
    log(`${LIBRARY} is missing; run pnpm build first`)
    return 2
  }
  const out = o.out === undefined ? join(ROOT, corpus === 'private' ? PRIVATE_REPORT : REPORT) : resolve(o.out)

  const lib = await import(pathToFileURL(library).href)
  const pkg = JSON.parse(readFileSync(join(ROOT, 'package.json'), 'utf8'))
  /** @type {string | undefined} */
  let commit
  if (corpus === 'poi' && existsSync(join(ROOT, MANIFEST)))
    commit = JSON.parse(readFileSync(join(ROOT, MANIFEST), 'utf8')).commit

  const options = { limits: o.limits, include: o.include, heapMb: o.heapMb, timeoutMs: o.timeoutMs, jobs: o.jobs }
  const startedAt = new Date().toISOString()
  const start = performance.now()
  const files = await runAll(dir, { library, ...options, hide: corpus === 'private' }, (done, total) => {
    if (done % PROGRESS_FILES === 0 && done !== total) log(`${done}/${total}`)
  })
  log(`${files.length}/${files.length}`)
  const wallMs = Math.round(performance.now() - start)
  const summary = summarize(files)

  /** @type {Report} */
  const report = {
    schema: 1,
    corpus,
    ...(commit === undefined ? {} : { commit }),
    package: { version: pkg.version, extractorVersion: lib.EXTRACTOR_VERSION },
    node: process.version,
    platform: `${process.platform}-${process.arch}`,
    options,
    startedAt,
    wallMs,
    summary,
    files,
  }
  mkdirSync(dirname(out), { recursive: true })
  writeFileSync(out, `${JSON.stringify(report, null, 1)}\n`)

  const counts = Object.entries(summary.outcomes).map(([outcome, n]) => `${outcome} ${n}`)
  log(`${summary.files} files: ${counts.join(', ')}`)
  log(
    `time: total ${summary.ms.total} ms, p95 ${summary.ms.p95} ms, max ${summary.ms.max} ms; ` +
      `peak RSS: p95 ${summary.peakRssKb.p95} kB, max ${summary.peakRssKb.max} kB`,
  )
  log(`fatal: ${summary.fatal}`)
  return 0
}

if (process.argv[1] !== undefined && import.meta.url === pathToFileURL(process.argv[1]).href)
  process.exitCode = await main(process.argv.slice(2))
