// @ts-check
// One file, one reader: the text this package or another reader makes of a file, for the corpus comparison
// (scripts/corpus-compare.mjs runs each reader in a process of its own).
//
//   node scripts/corpus-readers.mjs <reader> <file>
//
// writes one line of JSON, { status, text }, to stdout. The readers load dist/ and their optional packages when they
// are called, so this module can be imported without a build. It loads src/libreoffice/profile.ts through
// scripts/lo-export.mjs and so runs on Node 24 only.
//
// Exit codes: 0 a result was written, 2 a wrong call.
import { readFileSync } from 'node:fs'
import { join } from 'node:path'
import { pathToFileURL } from 'node:url'
import { extensionOf, ROOT } from './corpus-lib.mjs'
import { familyOf, loDirectText } from './lo-export.mjs'

/** @typedef {import('./lo-export.mjs').Read} Read */
/** @typedef {(bytes: Uint8Array, extension: string) => Promise<Read>} Reader */

/** The time limit of one LibreOffice run of a reader. */
const LIBREOFFICE_MS = 60_000

/** @type {Read} */
const FAILED = { status: 'failed', text: '' }

/** The extensions LibreOffice's Impress opens; with Writer's and Calc's, the ones the bridge converts. */
const IMPRESS_EXTENSIONS = new Set(['pptx', 'pptm', 'ppsx', 'ppsm', 'potx', 'potm', 'ppt', 'pps', 'pot', 'odp', 'otp'])

/**
 * A module of the build, by its absolute path.
 *
 * @param {string} name
 * @returns {Promise<any>}
 */
const dist = (name) => import(pathToFileURL(join(ROOT, 'dist', name)).href)

/**
 * The OOXML format LibreOffice converts a file of this extension to, or undefined.
 *
 * @param {string} extension
 * @returns {'docx' | 'xlsx' | 'pptx' | undefined}
 */
function bridgeTarget(extension) {
  const family = familyOf(extension)
  if (family === 'writer') return 'docx'
  if (family === 'calc') return 'xlsx'
  return IMPRESS_EXTENSIONS.has(extension) ? 'pptx' : undefined
}

/**
 * The text of an extract result read with hidden content, or `failed` for an error.
 *
 * @param {Uint8Array} bytes
 * @returns {Promise<Read>}
 */
async function extractText(bytes) {
  const { extract } = await dist('index.js')
  const r = await extract(bytes, { include: { hidden: true } })
  return r.status === 'error' ? FAILED : { status: 'ok', text: r.text }
}

/** @type {Record<string, Reader>} */
export const READERS = {
  /** This package, with hidden content. */
  async ours(bytes) {
    try {
      return await extractText(bytes)
    } catch {
      return FAILED
    }
  },
  /** LibreOffice converts the file to OOXML and this package reads the result. */
  async 'lo-bridge'(bytes, extension) {
    const to = bridgeTarget(extension)
    if (to === undefined) return { status: 'unsupported', text: '' }
    try {
      const { convertWithLibreOffice, findLibreOffice } = await dist('libreoffice.js')
      const path = await findLibreOffice()
      if (path === undefined) return { status: 'unavailable', text: '' }
      return await extractText(await convertWithLibreOffice(bytes, { path, to, extension, timeoutMs: LIBREOFFICE_MS }))
    } catch (error) {
      return /** @type {{ kind?: unknown } | null} */ (error)?.kind === 'timeout'
        ? { status: 'timeout', text: '' }
        : FAILED
    }
  },
  /** LibreOffice's own text or CSV export (scripts/lo-export.mjs). */
  async 'lo-direct'(bytes, extension) {
    try {
      const { findLibreOffice } = await dist('libreoffice.js')
      const soffice = await findLibreOffice()
      if (soffice === undefined) return { status: 'unavailable', text: '' }
      return await loDirectText(bytes, extension, { soffice, timeoutMs: LIBREOFFICE_MS })
    } catch {
      return FAILED
    }
  },
  /** SheetJS (the xlsx dev dependency): every cell with a value of every sheet, hidden ones too; a row per line. */
  async sheetjs(bytes, extension) {
    if (familyOf(extension) !== 'calc') return { status: 'unsupported', text: '' }
    try {
      const XLSX = await import('xlsx')
      const book = XLSX.read(bytes, { type: 'array', dense: true })
      /** @type {string[]} */
      const lines = []
      for (const name of book.SheetNames) {
        /** @type {import('xlsx').CellObject[][] | undefined} */
        const rows = book.Sheets[name]?.['!data']
        for (const row of rows ?? []) {
          if (row === undefined) continue
          /** @type {string[]} */
          const cells = []
          for (const cell of row) if (cell !== undefined && cell.v !== undefined) cells.push(cellText(cell))
          lines.push(cells.join('\t'))
        }
      }
      return { status: 'ok', text: lines.join('\n') }
    } catch {
      return FAILED
    }
  },
  /**
   * anydoc (the @firecrawl/anydoc dev dependency): its Markdown, whose marks count as no word. The format is left to
   * the package to detect, and no options are given: a PDF that needs OCR is rejected, never sent anywhere.
   */
  async anydoc(bytes) {
    try {
      const { toMarkdownBytes } = await import('@firecrawl/anydoc')
      return { status: 'ok', text: await toMarkdownBytes(bytes) }
    } catch {
      return FAILED
    }
  },
}

/**
 * The text of a SheetJS cell that has a value: TRUE or FALSE for a boolean, the error text for an error, an ISO date
 * for a date, the value as a string otherwise.
 *
 * @param {import('xlsx').CellObject} cell
 * @returns {string}
 */
function cellText(cell) {
  if (cell.t === 'b') return cell.v ? 'TRUE' : 'FALSE'
  if (cell.t === 'e') return cell.w ?? ''
  if (cell.v instanceof Date) return cell.v.toISOString()
  return String(cell.v)
}

/**
 * @param {string[]} args
 * @param {(line: string) => void} [print] where the result line goes
 * @param {(line: string) => void} [log] where the usage line goes
 * @returns {Promise<number>} the exit code
 */
export async function main(
  args,
  print = (line) => process.stdout.write(`${line}\n`),
  log = (line) => process.stderr.write(`${line}\n`),
) {
  const [name, file] = args
  const reader = name !== undefined && Object.hasOwn(READERS, name) ? READERS[name] : undefined
  if (reader === undefined || file === undefined || args.length !== 2) {
    log(`usage: node scripts/corpus-readers.mjs <${Object.keys(READERS).join('|')}> <file>`)
    return 2
  }
  print(JSON.stringify(await reader(new Uint8Array(readFileSync(file)), extensionOf(file))))
  return 0
}

if (process.argv[1] !== undefined && import.meta.url === pathToFileURL(process.argv[1]).href)
  process.exitCode = await main(process.argv.slice(2))
