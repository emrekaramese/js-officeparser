// @ts-check
// LibreOffice's own text of a file, without this package in between: Writer's UTF-8 text export and Calc's CSV export
// of every sheet (the second line of the oracle, roadmap v2 §7.3), and the text of a DOCX's tracked deletions, which
// that export keeps. POSIX only: soffice runs under a file size limit in a process group of its own.
// profile.ts is loaded through Node's type stripping (as in scripts/gen-fixtures.mjs), so this runs on Node 24 only.
import { spawn } from 'node:child_process'
import { mkdirSync, mkdtempSync, readdirSync, readFileSync, rmSync, writeFileSync } from 'node:fs'
import { tmpdir } from 'node:os'
import { join, resolve } from 'node:path'
import { pathToFileURL } from 'node:url'
import { unzipSync } from 'fflate'
import { registryModifications, sofficeArgs, sofficeEnv } from '../src/libreoffice/profile.ts'
import { byCodeUnit } from './corpus-lib.mjs'

/**
 * The extensions Writer exports as text.
 *
 * @type {ReadonlySet<string>}
 */
export const WRITER_EXTENSIONS = new Set(['docx', 'docm', 'dotx', 'dotm', 'doc', 'dot', 'rtf', 'odt', 'ott'])

/**
 * The extensions Calc exports as CSV.
 *
 * @type {ReadonlySet<string>}
 */
export const CALC_EXTENSIONS = new Set(['xlsx', 'xlsm', 'xltx', 'xltm', 'xlsb', 'xls', 'xlt', 'ods', 'ots'])

/** Writer's text export, in UTF-8. */
export const TXT_FILTER = 'txt:Text (encoded):UTF8'

/**
 * Calc's CSV export: tab-separated, `"` as the text delimiter, UTF-8 (76), from line 1, cells as shown, every sheet
 * (-1) in a file of its own.
 */
export const CSV_FILTER = 'csv:Text - txt - csv (StarCalc):9,34,76,1,,0,false,true,false,false,false,-1'

/** The file size limit of the export, in 512-byte blocks: 100 MiB. */
export const MAX_FILE_BLOCKS = 204_800

const TIMEOUT_MS = 120_000

/** @typedef {{ status: 'ok' | 'failed' | 'timeout' | 'unsupported' | 'unavailable', text: string }} Read */

/**
 * The LibreOffice application that exports files of this extension, or undefined when neither does.
 *
 * @param {string} extension
 * @returns {'writer' | 'calc' | undefined}
 */
export function familyOf(extension) {
  if (WRITER_EXTENSIONS.has(extension)) return 'writer'
  if (CALC_EXTENSIONS.has(extension)) return 'calc'
  return undefined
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
 * Runs soffice in `dir` under the file size limit, in a process group of its own, which is killed at the time limit
 * and again when soffice exits (so that nothing it started is left).
 *
 * @param {string} soffice
 * @param {string[]} args
 * @param {string} dir
 * @param {number} timeoutMs
 * @returns {Promise<{ timedOut: boolean, code: number | null }>}
 */
function runGrouped(soffice, args, dir, timeoutMs) {
  return new Promise((settle, fail) => {
    const child = spawn('/bin/sh', ['-c', `ulimit -f ${MAX_FILE_BLOCKS} && exec "$0" "$@"`, soffice, ...args], {
      cwd: dir,
      env: sofficeEnv(process.env, dir, process.platform),
      detached: true, // its own process group, so that the whole tree can be killed
      stdio: 'ignore',
    })
    let timedOut = false
    let settled = false
    /** @param {() => void} then */
    const finish = (then) => {
      if (settled) return
      settled = true
      clearTimeout(timer)
      then()
    }
    const timer = setTimeout(() => {
      timedOut = true
      try {
        if (child.pid !== undefined) killGroup(child.pid)
      } catch (e) {
        finish(() => fail(e))
      }
    }, timeoutMs)
    child.on('error', () => {
      // Only a shell that never started ends here; any other error is followed by 'close'.
      if (child.pid === undefined) finish(() => settle({ timedOut: false, code: null }))
    })
    child.on('close', (code) => {
      finish(() => {
        try {
          if (child.pid !== undefined) killGroup(child.pid)
        } catch (e) {
          fail(e)
          return
        }
        settle({ timedOut, code })
      })
    })
  })
}

/**
 * LibreOffice's own text of a file: Writer's text export or Calc's CSV export of every sheet (the files joined with a
 * line feed, in name order). `unsupported` without starting a process for an extension neither application exports,
 * and on Windows; `timeout` at the time limit; `failed` for an unclean exit (the file size limit included) or no
 * output. The folder it works in is removed on every path.
 *
 * @param {Uint8Array} bytes
 * @param {string} extension
 * @param {{ soffice: string, timeoutMs?: number, tempDir?: string }} o
 * @returns {Promise<Read>}
 */
export async function loDirectText(bytes, extension, o) {
  const family = familyOf(extension)
  if (family === undefined || process.platform === 'win32') return { status: 'unsupported', text: '' }
  // Absolute, because soffice runs inside the folder and its arguments must not depend on its working directory.
  const dir = mkdtempSync(join(resolve(o.tempDir ?? tmpdir()), 'js-officeparser-direct-'))
  try {
    const profile = join(dir, 'profile')
    mkdirSync(join(profile, 'user'), { recursive: true })
    writeFileSync(join(profile, 'user', 'registrymodifications.xcu'), registryModifications(), {
      mode: 0o600,
      flag: 'wx',
    })
    mkdirSync(join(dir, 'in'))
    const outDir = join(dir, 'out')
    mkdirSync(outDir)
    const input = join(dir, 'in', `input.${extension}`)
    writeFileSync(input, bytes, { mode: 0o600, flag: 'wx' })
    const args = sofficeArgs({
      profileUrl: pathToFileURL(profile).href,
      inFilter: undefined,
      convertTo: family === 'writer' ? TXT_FILTER : CSV_FILTER,
      outDir,
      input,
    })
    const run = await runGrouped(o.soffice, args, dir, o.timeoutMs ?? TIMEOUT_MS)
    if (run.timedOut) return { status: 'timeout', text: '' }
    const outputs = readdirSync(outDir)
      .filter((name) => name.endsWith('.txt') || name.endsWith('.csv'))
      .sort(byCodeUnit)
    if (run.code !== 0 || outputs.length === 0) return { status: 'failed', text: '' }
    return { status: 'ok', text: outputs.map((name) => readFileSync(join(outDir, name), 'utf8')).join('\n') }
  } finally {
    rmSync(dir, { recursive: true, force: true, maxRetries: 5 })
  }
}

const DELETED_TEXT = /<w:delText(?:\s[^>]*)?>([^<]*)<\/w:delText>/g
const ENTITY = /&(lt|gt|amp|quot|apos);/g
/** @type {Readonly<Record<string, string>>} */
const ENTITIES = { lt: '<', gt: '>', amp: '&', quot: '"', apos: "'" }

/**
 * The text of the tracked deletions (`w:delText`) of a DOCX's word/*.xml parts, joined with a space, with the five
 * XML entities decoded; `''` for bytes that are not a ZIP or cannot be read.
 *
 * @param {Uint8Array} bytes
 * @returns {string}
 */
export function trackedDeletions(bytes) {
  /** @type {Record<string, Uint8Array>} */
  let parts
  try {
    parts = unzipSync(bytes, { filter: (file) => /^word\/[^/]+\.xml$/.test(file.name) })
  } catch {
    return ''
  }
  const decoder = new TextDecoder()
  /** @type {string[]} */
  const texts = []
  for (const name of Object.keys(parts).sort(byCodeUnit)) {
    const xml = decoder.decode(parts[name])
    for (const m of xml.matchAll(DELETED_TEXT))
      texts.push((m[1] ?? '').replace(ENTITY, (_, entity) => ENTITIES[entity] ?? ''))
  }
  return texts.join(' ')
}
