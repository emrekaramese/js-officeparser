// @ts-check
// Real tables in the three table text formats, side by side (roadmap v2 §6.7): reads each file with tableText 'tab',
// 'pipe' and 'csv', picks the table with the most rows, and writes the first lines of its text in each format to a
// Markdown file, the sparsest tables first. Only the last part of a file's path goes into that file. Not published;
// it reads the built package, so run `pnpm build` first.
//
//   node scripts/table-text-samples.mjs --out <file.md> [--max <n>] <file-or-folder>...
import { existsSync, mkdirSync, readFileSync, statSync, writeFileSync } from 'node:fs'
import { basename, dirname, join } from 'node:path'
import { pathToFileURL } from 'node:url'
import { byCodeUnit, extensionOf, sha256, walk } from './corpus-lib.mjs'

/** @typedef {import('../src/index.ts').TableTextFormat} Format */
/**
 * @typedef {{ file: string, title: string, rows: number, columns: number, values: number, separators: number,
 *   texts: Record<Format, string> }} Sample
 */
/** @typedef {readonly (readonly unknown[])[]} Rows */

/** @type {readonly Format[]} */
export const FORMATS = Object.freeze(['tab', 'pipe', 'csv'])
/** The lines of each table's text the comparison shows. */
export const MAX_LINES = 12

const USAGE = 'usage: node scripts/table-text-samples.mjs --out <file.md> [--max <n>] <file-or-folder>...'
const DEFAULT_MAX = 12
/** Fewer samples than this do not make a comparison: the script still writes them, and exits with 1. */
const MIN_SAMPLES = 10
const TIMEOUT_MS = 30_000
/** The extensions of the files read, in a folder and on the command line. */
const EXTENSIONS = new Set([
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
  'potx',
])

/** @param {unknown} cell @returns {boolean} */
const hasValue = (cell) => cell !== null && cell !== undefined && cell !== ''

/** The length of the longest row: a table's column count. @param {Rows} rows @returns {number} */
function columnsOf(rows) {
  let columns = 0
  for (const row of rows) if (row.length > columns) columns = row.length
  return columns
}

/**
 * The index of the table block of `result` with the most rows (the first among equals) that has at least 2 rows and 2
 * columns; -1 when it has none.
 *
 * @param {{ blocks: readonly { kind: string, rows?: Rows | undefined }[] }} result
 * @returns {number}
 */
export function pickTable(result) {
  let best = -1
  let most = 1
  result.blocks.forEach((block, i) => {
    const rows = block.kind === 'table' ? block.rows : undefined
    if (rows === undefined || rows.length <= most || columnsOf(rows) < 2) return
    best = i
    most = rows.length
  })
  return best
}

/**
 * The cells of `block.rows` with a value (not null, not ''), and the separators its lines need: for each row, the index
 * of its last cell with a value.
 *
 * @param {{ rows: Rows }} block
 * @returns {{ values: number, separators: number }}
 */
export function measure(block) {
  let values = 0
  let separators = 0
  for (const row of block.rows) {
    let last = -1
    row.forEach((cell, j) => {
      if (!hasValue(cell)) return
      values++
      last = j
    })
    if (last > 0) separators += last
  }
  return { values, separators }
}

/**
 * The first MAX_LINES lines of `text`.
 *
 * @param {string} text
 * @returns {string}
 */
export function head(text) {
  let end = -1
  for (let line = 0; line < MAX_LINES; line++) {
    end = text.indexOf('\n', end + 1)
    if (end === -1) return text
  }
  return text.slice(0, end)
}

/** Separators per value; 0 for a table without a value. @param {Sample} s @returns {number} */
const perValue = (s) => (s.values === 0 ? 0 : s.separators / s.values)

/** The most separators per value first, ties by file name. @param {Sample} a @param {Sample} b @returns {number} */
const bySparsity = (a, b) => perValue(b) - perValue(a) || byCodeUnit(a.file, b.file)

/** `text` on one line, for a heading. @param {string} text @returns {string} */
const oneLine = (text) => text.replace(/[\r\n]+/g, ' ')

/**
 * A code fence longer than any run of backticks in `text`, so that no line of it closes the block.
 *
 * @param {string} text
 * @returns {string}
 */
function fenceFor(text) {
  let longest = 0
  for (const run of text.matchAll(/`+/g)) if (run[0].length > longest) longest = run[0].length
  return '`'.repeat(Math.max(3, longest + 1))
}

/**
 * The Markdown of the comparison: one section per sample, the sample with the most separators per value first (ties by
 * file name).
 *
 * @param {readonly Sample[]} samples
 * @param {string} date
 * @returns {string}
 */
export function render(samples, date) {
  const sorted = [...samples].sort(bySparsity)
  const out = [
    '# Table text: tab, pipe and csv on real files',
    '',
    `Generated on ${date} from ${sorted.length} samples.`,
  ]
  sorted.forEach((s, i) => {
    out.push(
      '',
      `## ${i + 1}. ${oneLine(s.file)} — ${oneLine(s.title)} (${s.rows} rows × ${s.columns} columns; ` +
        `${s.values} values, ${s.separators} separators, ${perValue(s).toFixed(2)} per value)`,
      '',
      '| Format | Characters |',
      '| --- | --- |',
      ...FORMATS.map((f) => `| ${f} | ${s.texts[f].length} |`),
    )
    for (const f of FORMATS) {
      const text = f === 'tab' ? s.texts.tab.replaceAll('\t', '→') : s.texts[f]
      const fence = fenceFor(text)
      out.push('', f === 'tab' ? '### tab (each tab shown as →)' : `### ${f}`, '', `${fence}text`, text, fence)
    }
  })
  return `${out.join('\n')}\n`
}

/** @param {import('../src/index.ts').Source} source @returns {string} */
const titleOf = (source) =>
  source.format === 'xlsx' ? source.sheet : source.format === 'pptx' ? `slide ${source.slide}` : 'table'

/** @param {string} file the last part of the path @param {string} message */
const skip = (file, message) => process.stderr.write(`skipped ${file}: ${message}\n`)

/**
 * The sample of the file at `path`, or undefined when it has none: its result is an error, it has no table of at least
 * 2 rows and 2 columns, a file read before had the same bytes, or a read failed (the last two written to stderr).
 *
 * @param {typeof import('../src/index.ts').extract} extract
 * @param {string} path
 * @param {Map<string, string>} seen the SHA-256 of each file read before, to its name
 * @returns {Promise<Sample | undefined>}
 */
async function sampleOf(extract, path, seen) {
  const file = basename(path)
  try {
    const read = readFileSync(path)
    const bytes = new Uint8Array(read.buffer, read.byteOffset, read.byteLength)
    // The same file in two folders would be the same table twice.
    const hash = sha256(bytes)
    const earlier = seen.get(hash)
    if (earlier !== undefined) {
      skip(file, `the same bytes as ${earlier}`)
      return undefined
    }
    seen.set(hash, file)
    /** @param {Format} tableText */
    const extractAs = (tableText) => extract(bytes, { tableText, signal: AbortSignal.timeout(TIMEOUT_MS) })
    const first = await extractAs('tab')
    if (first.status === 'error') return undefined
    const index = pickTable(first)
    const block = first.blocks[index]
    if (block?.kind !== 'table') return undefined
    /** @type {Record<Format, string>} */
    const texts = { tab: head(block.text), pipe: '', csv: '' }
    // The other formats are read only for a file with a sample; the sample is the block at the same index in each.
    for (const f of FORMATS) {
      if (f === 'tab') continue
      const r = await extractAs(f)
      if (r.status === 'error') {
        skip(file, `the ${f} result is an error: ${r.error.code}: ${r.error.message}`)
        return undefined
      }
      const other = r.blocks[index]
      if (other?.kind !== 'table') {
        skip(file, `the ${f} result has no table at block ${index}`)
        return undefined
      }
      texts[f] = head(other.text)
    }
    return {
      file,
      title: titleOf(block.source),
      rows: block.rows.length,
      columns: columnsOf(block.rows),
      ...measure(block),
      texts,
    }
  } catch (error) {
    skip(file, error instanceof Error ? error.message : String(error))
    return undefined
  }
}

/**
 * The files to read: a folder's files with one of EXTENSIONS, recursively and in code unit order; a file with one of
 * them as it is. A file named with another extension is skipped, with a line on stderr.
 *
 * @param {string} input
 * @returns {string[]}
 */
function filesOf(input) {
  if (statSync(input).isDirectory())
    return walk(input)
      .files.filter((f) => EXTENSIONS.has(extensionOf(f)))
      .map((f) => join(input, f))
  if (EXTENSIONS.has(extensionOf(input))) return [input]
  skip(basename(input), `not read: the script reads ${[...EXTENSIONS].join(', ')}`)
  return []
}

/**
 * @param {readonly string[]} args
 * @returns {{ out: string, max: number, inputs: string[] } | undefined} undefined for a usage error
 */
function parseArgs(args) {
  /** @type {string | undefined} */
  let out
  let max = DEFAULT_MAX
  /** @type {string[]} */
  const inputs = []
  for (let i = 0; i < args.length; i++) {
    const arg = args[i] ?? ''
    if (arg === '--out' || arg === '--max') {
      const value = args[++i]
      if (value === undefined) return undefined
      if (arg === '--out') out = value
      else if (/^[1-9]\d*$/.test(value)) max = Number(value)
      else return undefined
    } else if (arg.startsWith('--')) return undefined
    else inputs.push(arg)
  }
  return out === undefined || inputs.length === 0 ? undefined : { out, max, inputs }
}

/** @param {string[]} args @returns {Promise<number>} the exit code */
async function main(args) {
  const parsed = parseArgs(args)
  if (parsed === undefined) {
    process.stderr.write(`${USAGE}\n`)
    return 2
  }
  const missing = parsed.inputs.find((input) => !existsSync(input))
  if (missing !== undefined) {
    process.stderr.write(`not found: ${missing}\n`)
    return 2
  }
  // Imported at run time: dist/ does not exist where only the tests run, and a static import would fail the typecheck.
  const library = new URL('../dist/index.js', import.meta.url)
  if (!existsSync(library)) {
    process.stderr.write('dist/index.js not found: run pnpm build first\n')
    return 2
  }
  const { extract } = /** @type {typeof import('../src/index.ts')} */ (await import(library.href))
  const files = parsed.inputs.flatMap(filesOf)
  /** @type {Sample[]} */
  const samples = []
  /** @type {Map<string, string>} */
  const seen = new Map()
  for (const path of files) {
    const sample = await sampleOf(extract, path, seen)
    if (sample !== undefined) samples.push(sample)
  }
  const written = samples.sort(bySparsity).slice(0, parsed.max)
  mkdirSync(dirname(parsed.out), { recursive: true })
  writeFileSync(parsed.out, render(written, new Date().toISOString().slice(0, 10)))
  process.stdout.write(`${written.length} samples from ${files.length} files → ${parsed.out}\n`)
  if (samples.length < MIN_SAMPLES) {
    process.stderr.write(`fewer than ${MIN_SAMPLES} samples: add more files\n`)
    return 1
  }
  return 0
}

if (process.argv[1] !== undefined && import.meta.url === pathToFileURL(process.argv[1]).href)
  process.exitCode = await main(process.argv.slice(2))
