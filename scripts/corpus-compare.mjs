// @ts-check
// pnpm corpus:compare: reads every file of a corpus folder with this package and with other readers (LibreOffice's
// bridge and its direct export by default; scripts/corpus-readers.mjs), each in a process of its own, and writes
// which words of theirs the package lacks, test/corpus/compare.json by default. It reports; it is no gate.
//
//   node scripts/corpus-compare.mjs [--dir <folder>] [--ext <a,b,…>] [--unexplained] [--readers <r1,r2,…>]
//                                   [--jobs <n>] [--out <file>] [--readers-script <file>]
//
// --unexplained compares the files of test/corpus/report.json whose outcome needs an expectation, is not fatal and has
// none in test/corpus/expectations.json (--ext does not apply). Without --dir, a file the report gives a fatal outcome
// is not read with this package again. It loads src/libreoffice/profile.ts through scripts/lo-export.mjs and so runs
// on Node 24 only.
//
// Exit codes: 0 the comparison is written, 2 a wrong call or a missing prerequisite.
import { spawn } from 'node:child_process'
import { existsSync, mkdirSync, readFileSync, statSync, writeFileSync } from 'node:fs'
import { availableParallelism } from 'node:os'
import { dirname, join, resolve } from 'node:path'
import { fileURLToPath, pathToFileURL } from 'node:url'
import { needsExpectation } from './corpus-gate.mjs'
import {
  byCodeUnit,
  COMPARE,
  EXPECTATIONS,
  extensionOf,
  FATAL,
  NATIVE_EXTENSIONS,
  POI_DIR,
  REPORT,
  ROOT,
  walk,
} from './corpus-lib.mjs'
import { READERS } from './corpus-readers.mjs'
import { familyOf, trackedDeletions } from './lo-export.mjs'
import { agreed, directGap, lettered, missingWords, stripListLabels, words } from './words.mjs'

/** @typedef {{ status: string, text: string }} Reading */
/**
 * @typedef {{
 *   status: string, words: number, missing: number, extra: number, missingSample: string[], extraSample: string[]
 * }} ReaderEntry
 */
/**
 * @typedef {{
 *   ours: { status: string, words: number }, readers: Record<string, ReaderEntry>, agreedMissing: number,
 *   agreedSample: string[]
 * }} FileEntry
 */
/**
 * @typedef {{
 *   files: number, agreedMissing: number,
 *   readers: Record<string, { files: number, ok: number, words: number, missing: number, extra: number, recall: number }>,
 *   top: Array<{ file: string, agreedMissing: number, missing: number }>
 * }} CompareSummary
 */

const USAGE =
  'usage: node scripts/corpus-compare.mjs [--dir <folder>] [--ext <a,b,…>] [--unexplained] [--readers <r1,r2,…>] [--jobs <n>] [--out <file>] [--readers-script <file>]'
const READERS_SCRIPT = fileURLToPath(new URL('./corpus-readers.mjs', import.meta.url))
const DEFAULT_READERS = ['lo-bridge', 'lo-direct']
/** The time limits of this package's reading and of another reader's, per file. */
const OURS_MS = 60_000
const READER_MS = 120_000
/** The file size limit of a reader process, in 512-byte blocks: 200 MiB. */
const MAX_FILE_BLOCKS = 409_600
/** How many words an entry keeps as samples, and how many files the summary lists. */
const SAMPLE = 20
const TOP = 20
/** A progress line is written each time this many more files are done. */
const PROGRESS_FILES = 50
/** The extensions whose tracked deletions LibreOffice's direct export keeps. */
const WORD_EXTENSIONS = new Set(['docx', 'docm', 'dotx', 'dotm'])

/** @type {Reading} */
const FAILED = { status: 'failed', text: '' }

/** @param {readonly string[]} list @returns {string[]} */
const same = (list) => [...list]

/**
 * One reference against our text: how many words the reference has, which of them we lack and which of ours it lacks.
 * In a spreadsheet only the words that hold a letter count. LibreOffice's direct export of a Writer or Calc file is
 * compared without its list labels, note anchors and the text of tracked deletions (`deleted`).
 *
 * @param {string} ours
 * @param {string} reference
 * @param {{ reader: string, extension: string, deleted: string }} o
 * @returns {{ words: number, missing: string[], extra: string[] }}
 */
export function compareOne(ours, reference, o) {
  const family = familyOf(o.extension)
  const pick = family === 'calc' ? lettered : same
  if (o.reader === 'lo-direct' && family !== undefined) {
    const stripped = stripListLabels(reference)
    return {
      words: pick(words(stripped)).length,
      missing: directGap(ours, reference, { family, deleted: o.deleted }),
      extra: pick(missingWords(stripped, ours)),
    }
  }
  return {
    words: pick(words(reference)).length,
    missing: pick(missingWords(ours, reference)),
    extra: pick(missingWords(reference, ours)),
  }
}

/**
 * The comparison entry of one file: our reading, each reader's against it (zeros for a reader that did not read it),
 * and the words at least two readers have that we lack.
 *
 * @param {string} file
 * @param {Uint8Array} bytes
 * @param {Reading} ours
 * @param {Record<string, Reading>} reads
 * @returns {FileEntry}
 */
export function entryOf(file, bytes, ours, reads) {
  const extension = extensionOf(file)
  const deleted = WORD_EXTENSIONS.has(extension) ? trackedDeletions(bytes) : ''
  const pick = familyOf(extension) === 'calc' ? lettered : same
  /** @type {Record<string, ReaderEntry>} */
  const readers = {}
  /** @type {string[][]} */
  const missingLists = []
  for (const [reader, r] of Object.entries(reads)) {
    if (r.status !== 'ok') {
      readers[reader] = { status: r.status, words: 0, missing: 0, extra: 0, missingSample: [], extraSample: [] }
      continue
    }
    const c = compareOne(ours.text, r.text, { reader, extension, deleted })
    missingLists.push(c.missing)
    readers[reader] = {
      status: 'ok',
      words: c.words,
      missing: c.missing.length,
      extra: c.extra.length,
      missingSample: c.missing.slice(0, SAMPLE),
      extraSample: c.extra.slice(0, SAMPLE),
    }
  }
  const both = agreed(missingLists)
  return {
    ours: { status: ours.status, words: ours.status === 'ok' ? pick(words(ours.text)).length : 0 },
    readers,
    agreedMissing: both.length,
    agreedSample: both.slice(0, SAMPLE),
  }
}

/**
 * @param {number} total the reader's words
 * @param {number} missing
 * @returns {number} the share of the reader's words we have, to four decimals; 1 when it has none
 */
const recallOf = (total, missing) => (total === 0 ? 1 : Math.round((1 - missing / total) * 10_000) / 10_000)

/**
 * The totals per reader and the files to look at first: those some reader has missing words in, by the words at least
 * two readers have, then by the largest count of one reader, then by name.
 *
 * @param {Record<string, FileEntry>} files
 * @returns {CompareSummary}
 */
export function summarizeCompare(files) {
  /** @type {Map<string, { files: number, ok: number, words: number, missing: number, extra: number }>} */
  const totals = new Map()
  let agreedMissing = 0
  /** @type {Array<{ file: string, agreedMissing: number, missing: number }>} */
  const top = []
  for (const [file, entry] of Object.entries(files)) {
    agreedMissing += entry.agreedMissing
    let most = 0
    for (const [reader, r] of Object.entries(entry.readers)) {
      let t = totals.get(reader)
      if (t === undefined) {
        t = { files: 0, ok: 0, words: 0, missing: 0, extra: 0 }
        totals.set(reader, t)
      }
      t.files++
      if (r.status === 'ok') t.ok++
      t.words += r.words
      t.missing += r.missing
      t.extra += r.extra
      most = Math.max(most, r.missing)
    }
    if (most > 0) top.push({ file, agreedMissing: entry.agreedMissing, missing: most })
  }
  top.sort((a, b) => b.agreedMissing - a.agreedMissing || b.missing - a.missing || byCodeUnit(a.file, b.file))
  return {
    files: Object.keys(files).length,
    agreedMissing,
    readers: Object.fromEntries(
      [...totals].map(([reader, t]) => [reader, { ...t, recall: recallOf(t.words, t.missing) }]),
    ),
    top: top.slice(0, TOP),
  }
}

/**
 * Sends SIGKILL to the process group of `pid`; a group with no process left (ESRCH) is not an error.
 *
 * @param {number} pid
 */
function killGroup(pid) {
  try {
    process.kill(-pid, 'SIGKILL')
  } catch (e) {
    if (/** @type {NodeJS.ErrnoException} */ (e).code !== 'ESRCH') throw e
  }
}

/**
 * The result line of a reader: the last line of its stdout when that is a JSON object with a string status and text.
 *
 * @param {string} stdout
 * @returns {Reading | undefined}
 */
function resultLine(stdout) {
  const last = stdout.trimEnd().split('\n').at(-1) ?? ''
  try {
    const value = JSON.parse(last)
    if (
      value !== null &&
      typeof value === 'object' &&
      typeof value.status === 'string' &&
      typeof value.text === 'string'
    )
      return { status: value.status, text: value.text }
  } catch {
    // not a result line: the reader failed
  }
  return undefined
}

/**
 * Runs one reader on one file in a process of its own, under a file size limit and in its own process group, which is
 * killed at the time limit (`timeout`) and again when the reader exits. The reader's line when it exits with 0,
 * `failed` otherwise.
 *
 * @param {string} script
 * @param {string} reader
 * @param {string} path
 * @param {number} timeoutMs
 * @returns {Promise<Reading>}
 */
export function read(script, reader, path, timeoutMs) {
  return new Promise((settle) => {
    const child = spawn(
      '/bin/sh',
      ['-c', `ulimit -f ${MAX_FILE_BLOCKS} && exec "$0" "$@"`, process.execPath, script, reader, path],
      { detached: true, stdio: ['ignore', 'pipe', 'ignore'] },
    )
    /** @type {string[]} */
    const chunks = []
    let timedOut = false
    let settled = false
    /** @param {Reading} result */
    const finish = (result) => {
      if (settled) return
      settled = true
      clearTimeout(timer)
      settle(result)
    }
    /** Kills what is left of the group; an error here leaves the reader's result as it is. */
    const stop = () => {
      try {
        if (child.pid !== undefined) killGroup(child.pid)
      } catch {
        // the group cannot be signalled: nothing more can be done about it
      }
    }
    const timer = setTimeout(() => {
      timedOut = true
      stop()
    }, timeoutMs)
    child.stdout.setEncoding('utf8')
    child.stdout.on('data', (/** @type {string} */ chunk) => chunks.push(chunk))
    child.on('error', () => {
      // Only a shell that never started ends here; any other error is followed by 'close'.
      if (child.pid === undefined) finish(FAILED)
    })
    child.on('close', (code) => {
      stop()
      if (timedOut) return finish({ status: 'timeout', text: '' })
      finish((code === 0 ? resultLine(chunks.join('')) : undefined) ?? FAILED)
    })
  })
}

/**
 * @typedef {{
 *   dir?: string, ext: Set<string>, unexplained: boolean, readers: string[], jobs: number, out?: string,
 *   script?: string
 * }} Args
 */

/**
 * @param {string} value
 * @returns {string[]}
 */
const list = (value) => value.split(',').filter((item) => item !== '')

/**
 * @param {string[]} args
 * @returns {Args | undefined}
 */
function parse(args) {
  /** @type {Args} */
  const o = {
    ext: new Set(NATIVE_EXTENSIONS),
    unexplained: false,
    readers: DEFAULT_READERS,
    jobs: Math.min(4, availableParallelism()),
  }
  for (let i = 0; i < args.length; i++) {
    const arg = args[i]
    if (arg === '--unexplained') {
      o.unexplained = true
      continue
    }
    const value = args[++i]
    if (value === undefined) return undefined
    if (arg === '--dir') o.dir = value
    else if (arg === '--out') o.out = value
    else if (arg === '--readers-script') o.script = value
    else if (arg === '--ext') o.ext = new Set(list(value).map((e) => e.toLowerCase()))
    else if (arg === '--readers') o.readers = list(value)
    else if (arg === '--jobs') {
      if (!/^[1-9]\d*$/.test(value) || !Number.isSafeInteger(Number(value))) return undefined
      o.jobs = Number(value)
    } else return undefined
  }
  if (o.ext.size === 0 || o.readers.length === 0 || new Set(o.readers).size !== o.readers.length) return undefined
  // The readers of the real script are known; a stand-in script (the tests') names its own.
  if (o.script === undefined && o.readers.some((r) => r === 'ours' || !Object.hasOwn(READERS, r))) return undefined
  return o
}

/** @param {string} path @returns {any} */
const readJson = (path) => JSON.parse(readFileSync(path, 'utf8'))

/** @param {string} path @returns {boolean} */
const isDirectory = (path) => existsSync(path) && statSync(path).isDirectory()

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
  const dir = o.dir === undefined ? join(ROOT, POI_DIR) : resolve(o.dir)
  if (!isDirectory(dir)) {
    log('the corpus folder does not exist')
    return 2
  }
  const reportPath = join(ROOT, REPORT)
  // test/corpus/report.json is the report of the POI corpus: a run on another folder does not look at it.
  /** @type {{ files: Array<{ file: string, outcome: string, inputFormat?: string }> } | undefined} */
  const report = o.dir === undefined && existsSync(reportPath) ? readJson(reportPath) : undefined

  /** @type {string[]} */
  let files
  if (o.unexplained) {
    if (!existsSync(reportPath)) {
      log('no report; run pnpm corpus:run first')
      return 2
    }
    /** @type {{ files: Array<{ file: string, outcome: string, inputFormat?: string }> }} */
    const all = report ?? readJson(reportPath)
    const expectationsPath = join(ROOT, EXPECTATIONS)
    /** @type {Record<string, unknown>} */
    const expectations = existsSync(expectationsPath) ? readJson(expectationsPath) : {}
    files = all.files
      .filter((f) => needsExpectation(f) && !FATAL.has(f.outcome) && !Object.hasOwn(expectations, f.file))
      .map((f) => f.file)
      .sort(byCodeUnit)
  } else files = walk(dir).files.filter((f) => o.ext.has(extensionOf(f)))

  /** @type {Set<string>} */
  const fatal = new Set(report?.files.filter((f) => FATAL.has(f.outcome)).map((f) => f.file) ?? [])
  const script = o.script === undefined ? READERS_SCRIPT : resolve(o.script)
  /** @type {Map<string, FileEntry>} */
  const entries = new Map()
  let next = 0
  let done = 0
  const lane = async () => {
    for (let i = next++; i < files.length; i = next++) {
      const file = /** @type {string} */ (files[i])
      const path = join(dir, file)
      const ours = fatal.has(file) ? FAILED : await read(script, 'ours', path, OURS_MS)
      /** @type {Record<string, Reading>} */
      const reads = {}
      for (const reader of o.readers) reads[reader] = await read(script, reader, path, READER_MS)
      entries.set(file, entryOf(file, new Uint8Array(readFileSync(path)), ours, reads))
      done++
      if (done % PROGRESS_FILES === 0 && done !== files.length) log(`${done}/${files.length}`)
    }
  }
  await Promise.all(Array.from({ length: Math.max(1, Math.min(o.jobs, files.length)) }, lane))
  log(`${files.length}/${files.length}`)

  // fromEntries, not assignment: a file named __proto__ must stay a key
  const byName = Object.fromEntries([...entries].sort(([a], [b]) => byCodeUnit(a, b)))
  const summary = summarizeCompare(byName)
  const out = o.out === undefined ? join(ROOT, COMPARE) : resolve(o.out)
  mkdirSync(dirname(out), { recursive: true })
  writeFileSync(out, `${JSON.stringify({ schema: 1, readers: o.readers, summary, files: byName }, null, 1)}\n`)

  for (const reader of o.readers) {
    const t = summary.readers[reader] ?? { files: 0, ok: 0, words: 0, missing: 0, extra: 0, recall: 1 }
    log(
      `${reader}: ${t.ok}/${t.files} files read, ${t.words} words, ${t.missing} missing here, ${t.extra} only here, ` +
        `recall ${t.recall}`,
    )
  }
  log(`missing against at least two readers: ${summary.agreedMissing}`)
  return 0
}

if (process.argv[1] !== undefined && import.meta.url === pathToFileURL(process.argv[1]).href)
  process.exitCode = await main(process.argv.slice(2))
