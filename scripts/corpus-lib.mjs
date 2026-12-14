// @ts-check
// The constants and small file helpers the corpus scripts share (corpus-fetch, corpus-run, corpus-gate and the
// comparison scripts). Paths are relative to the repository root and use `/`.
import { createHash } from 'node:crypto'
import { lstatSync, readdirSync } from 'node:fs'
import { join } from 'node:path'
import { fileURLToPath } from 'node:url'

/** The repository root, with a trailing separator. */
export const ROOT = fileURLToPath(new URL('..', import.meta.url))
export const POI_DIR = 'test/corpus/files/poi'
export const MANIFEST = 'test/corpus/poi.manifest.json'
export const REPORT = 'test/corpus/report.json'
export const PRIVATE_REPORT = 'test/corpus/report.private.json'
export const BASELINE = 'test/corpus/baseline.json'
export const EXPECTATIONS = 'test/corpus/expectations.json'
export const COMPARE = 'test/corpus/compare.json'
/** The environment variable that names the folder of the private corpus. */
export const PRIVATE_ENV = 'JS_OFFICEPARSER_PRIVATE_CORPUS'

/**
 * The options of the run the gate judges.
 *
 * @type {Readonly<{ limits: 'default', include: 'default', heapMb: 512, timeoutMs: 60000 }>}
 */
export const GATE_OPTIONS = Object.freeze({ limits: 'default', include: 'default', heapMb: 512, timeoutMs: 60_000 })

/** A file that takes longer than this is listed as slow in a report's summary. */
export const SLOW_MS = 10_000

/**
 * The extensions the root entry point reads itself, without LibreOffice.
 *
 * @type {ReadonlySet<string>}
 */
export const NATIVE_EXTENSIONS = new Set([
  'docx',
  'docm',
  'dotx',
  'dotm',
  'xlsx',
  'xlsm',
  'xltx',
  'xltm',
  'xlsb',
  'pptx',
  'pptm',
  'ppsx',
  'ppsm',
  'potx',
  'potm',
])

/**
 * The outcomes that fail the gate whatever the expectations say.
 *
 * @type {ReadonlySet<string>}
 */
export const FATAL = new Set(['error:INTERNAL', 'hang', 'crash', 'threw'])

/**
 * The extension of the last name of `path`, lower-case and without the dot; `''` when the name has no dot or its
 * only dot is the first character.
 *
 * @param {string} path
 * @returns {string}
 */
export function extensionOf(path) {
  const name = path.slice(path.lastIndexOf('/') + 1)
  const dot = name.lastIndexOf('.')
  return dot <= 0 ? '' : name.slice(dot + 1).toLowerCase()
}

/**
 * Whether the root entry point reads the file natively: by its extension or by the input format the result names.
 *
 * @param {{ file: string, inputFormat?: string }} entry
 * @returns {boolean}
 */
export function isNative(entry) {
  return (
    NATIVE_EXTENSIONS.has(extensionOf(entry.file)) ||
    (entry.inputFormat !== undefined && NATIVE_EXTENSIONS.has(entry.inputFormat))
  )
}

/**
 * Orders strings by UTF-16 code unit, the same on every machine and locale.
 *
 * @param {string} a
 * @param {string} b
 * @returns {number}
 */
export function byCodeUnit(a, b) {
  return a < b ? -1 : a > b ? 1 : 0
}

/**
 * The entries under `dir` as POSIX paths relative to it, in code unit order: regular files in `files`, anything else
 * that is not a directory (a symbolic link included) in `other`. Directories are entered; links are not followed.
 *
 * @param {string} dir
 * @returns {{ files: string[], other: string[] }}
 */
export function walk(dir) {
  /** @type {string[]} */
  const files = []
  /** @type {string[]} */
  const other = []
  /** @param {string} rel */
  const visit = (rel) => {
    for (const name of readdirSync(rel === '' ? dir : join(dir, rel))) {
      const path = rel === '' ? name : `${rel}/${name}`
      const stat = lstatSync(join(dir, path))
      if (stat.isDirectory()) visit(path)
      else if (stat.isFile()) files.push(path)
      else other.push(path)
    }
  }
  visit('')
  return { files: files.sort(byCodeUnit), other: other.sort(byCodeUnit) }
}

/**
 * The SHA-256 of `bytes`, in lower-case hex.
 *
 * @param {Uint8Array} bytes
 * @returns {string}
 */
export function sha256(bytes) {
  return createHash('sha256').update(bytes).digest('hex')
}

/**
 * The nearest-rank percentile `p` (0–1) of an ascending list; 0 for an empty list.
 *
 * @param {readonly number[]} sorted
 * @param {number} p
 * @returns {number}
 */
export function percentile(sorted, p) {
  const n = sorted.length
  if (n === 0) return 0
  return sorted[Math.min(n - 1, Math.max(0, Math.ceil(p * n) - 1))] ?? 0
}
