// @ts-check
// Regenerates the LibreOffice-made fixtures in test/fixtures/real from their hand-written sources in
// test/fixtures/src, with the converter's hardened en-US profile (D25), and records their SHA-256 and the LibreOffice
// version in test/fixtures/SOURCES.md. Every file needs its SOURCES.md row before it is generated.
//   node scripts/gen-fixtures.mjs [target…]   (no target: every row of TABLE)
// profile.ts and find.ts are loaded through Node's type stripping; they make no relative value import.
import { spawnSync } from 'node:child_process'
import { createHash } from 'node:crypto'
import { copyFileSync, existsSync, mkdirSync, mkdtempSync, readFileSync, rmSync, writeFileSync } from 'node:fs'
import { tmpdir } from 'node:os'
import { extname, join } from 'node:path'
import { fileURLToPath, pathToFileURL } from 'node:url'
import { findLibreOffice } from '../src/libreoffice/find.ts'
import { registryModifications, sofficeArgs, sofficeEnv } from '../src/libreoffice/profile.ts'

/**
 * Source (under test/fixtures/src), target (under test/fixtures/real) and LibreOffice export filter. Templates and
 * macro-enabled files have their own filters: the plain ones would write a document content type into them.
 *
 * @type {ReadonlyArray<{ source: string, target: string, filter: string }>}
 */
export const TABLE = [
  { source: 'libreoffice-features.fodp', target: 'libreoffice-features.pptx', filter: 'Impress Office Open XML' },
  { source: 'libreoffice-features.fodt', target: 'libreoffice-features.docx', filter: 'Office Open XML Text' },
  { source: 'libreoffice-features.fodt', target: 'libreoffice-features.dotx', filter: 'MS Word 2007 XML Template' },
  { source: 'libreoffice-features.fods', target: 'libreoffice-features.xlsx', filter: 'Calc Office Open XML' },
  {
    source: 'libreoffice-features.fods',
    target: 'libreoffice-features.xltx',
    filter: 'Calc MS Excel 2007 XML Template',
  },
  { source: 'libreoffice-features.fods', target: 'libreoffice-features.xlsm', filter: 'Calc MS Excel 2007 VBA XML' },
  { source: 'legacy-word.fodt', target: 'legacy-word.doc', filter: 'MS Word 97' },
  { source: 'legacy-word.fodt', target: 'legacy-word.dot', filter: 'MS Word 97 Vorlage' },
  { source: 'legacy-word.fodt', target: 'legacy-word.rtf', filter: 'Rich Text Format' },
  { source: 'legacy-word.fodt', target: 'legacy-word.odt', filter: 'writer8' },
  { source: 'legacy-word.fodt', target: 'legacy-word.ott', filter: 'writer8_template' },
  { source: 'legacy-calc.fods', target: 'legacy-calc.xls', filter: 'MS Excel 97' },
  { source: 'legacy-calc.fods', target: 'legacy-calc.xlt', filter: 'MS Excel 97 Vorlage/Template' },
  { source: 'legacy-calc.fods', target: 'legacy-calc.ods', filter: 'calc8' },
  { source: 'legacy-calc.fods', target: 'legacy-calc.ots', filter: 'calc8_template' },
  { source: 'legacy-impress.fodp', target: 'legacy-impress.ppt', filter: 'MS PowerPoint 97' },
  { source: 'legacy-impress.fodp', target: 'legacy-impress.pps', filter: 'MS PowerPoint 97 AutoPlay' },
  { source: 'legacy-impress.fodp', target: 'legacy-impress.pot', filter: 'MS PowerPoint 97 Vorlage' },
  { source: 'legacy-impress.fodp', target: 'legacy-impress.odp', filter: 'impress8' },
  { source: 'legacy-impress.fodp', target: 'legacy-impress.otp', filter: 'impress8_template' },
]

/** @param {string} s @returns {string} */
const escapeRegExp = (s) => s.replace(/[.*+?^${}()|[\]\\]/g, '\\$&')

/**
 * The SOURCES.md text with the row of `file` (its first cell is `` `file` ``) carrying `sha256` in its SHA-256 cell
 * and, when `version` is given, `version` after "Generated locally by LibreOffice". The SHA-256 cell is the only
 * backticked 64-digit hex value of a row; the other cells may hold any number of backticked spans.
 *
 * @param {string} markdown
 * @param {string} file
 * @param {string} sha256
 * @param {string} [version]
 * @returns {string}
 */
export function updateSourcesRow(markdown, file, sha256, version) {
  const row = new RegExp(`^\\| \`${escapeRegExp(file)}\` \\|.*$`, 'm').exec(markdown)
  if (row === null) throw new Error(`SOURCES.md has no row for ${file}`)
  const line = row[0]
  const hash = /`[0-9a-f]{64}`/
  if (!hash.test(line)) throw new Error(`SOURCES.md row for ${file} has no SHA-256`)
  let next = line.replace(hash, `\`${sha256}\``)
  if (version !== undefined) {
    const named = /(Generated locally by LibreOffice )\d+(?:\.\d+)*/
    if (!named.test(next)) throw new Error(`SOURCES.md row for ${file} names no LibreOffice version`)
    next = next.replace(named, `$1${version}`)
  }
  return markdown.slice(0, row.index) + next + markdown.slice(row.index + line.length)
}

/**
 * The version number in the output of `soffice --version` ("LibreOffice 26.8.2.2 <build hash> …").
 *
 * @param {string} output
 * @returns {string}
 */
export function sofficeVersion(output) {
  const match = /LibreOffice (\d+(?:\.\d+)+)/.exec(output)
  if (match?.[1] === undefined) throw new Error(`cannot read the LibreOffice version from: ${output.trim()}`)
  return match[1]
}

/** @param {string} path @returns {string} */
const sha256Of = (path) => createHash('sha256').update(readFileSync(path)).digest('hex')

/**
 * Runs `fn` with a new temporary folder holding the hardened profile (profile/user/registrymodifications.xcu), and
 * removes the folder afterwards, whatever happens.
 *
 * @template T
 * @param {(dir: string, profileUrl: string) => T} fn
 * @returns {T}
 */
function withProfile(fn) {
  const dir = mkdtempSync(join(tmpdir(), 'js-officeparser-gen-'))
  try {
    const profile = join(dir, 'profile')
    mkdirSync(join(profile, 'user'), { recursive: true })
    writeFileSync(join(profile, 'user', 'registrymodifications.xcu'), registryModifications(), { mode: 0o600 })
    return fn(dir, pathToFileURL(profile).href)
  } finally {
    rmSync(dir, { recursive: true, force: true, maxRetries: 5 })
  }
}

/** @param {string[]} args @returns {Promise<number>} the exit code */
async function main(args) {
  const root = fileURLToPath(new URL('..', import.meta.url))
  const src = join(root, 'test/fixtures/src')
  const real = join(root, 'test/fixtures/real')
  const sourcesPath = join(root, 'test/fixtures/SOURCES.md')

  /** @type {Array<{ source: string, target: string, filter: string }>} */
  const rows = []
  for (const target of args) {
    const row = TABLE.find((r) => r.target === target)
    if (row === undefined) {
      process.stderr.write(`unknown target: ${target}\n`)
      return 1
    }
    rows.push(row)
  }
  if (rows.length === 0) rows.push(...TABLE)
  const sources = [...new Set(rows.map((r) => r.source))]

  // Every row must exist before anything is generated.
  let markdown = readFileSync(sourcesPath, 'utf8')
  for (const file of [...rows.map((r) => r.target), ...sources.map((s) => `src/${s}`)])
    updateSourcesRow(markdown, file, '0'.repeat(64))

  const soffice = await findLibreOffice()
  if (soffice === undefined) {
    process.stderr.write('LibreOffice not found: install it or set JS_OFFICEPARSER_SOFFICE\n')
    return 1
  }
  const versionRun = withProfile((dir, profileUrl) =>
    spawnSync(soffice, [`-env:UserInstallation=${profileUrl}`, '--version'], {
      env: sofficeEnv(process.env, dir, process.platform),
      encoding: 'utf8',
      timeout: 60_000,
      killSignal: 'SIGKILL',
    }),
  )
  if (versionRun.error !== undefined || versionRun.status !== 0) {
    process.stderr.write(`${soffice} --version failed\n`)
    return 1
  }
  const version = sofficeVersion(versionRun.stdout)

  for (const { source, target, filter } of rows) {
    const ok = withProfile((dir, profileUrl) => {
      const outDir = join(dir, 'out')
      mkdirSync(outDir)
      const run = spawnSync(
        soffice,
        sofficeArgs({
          profileUrl,
          inFilter: undefined,
          convertTo: `${extname(target).slice(1)}:${filter}`,
          outDir,
          input: join(src, source),
        }),
        {
          env: sofficeEnv(process.env, dir, process.platform),
          stdio: ['ignore', 'inherit', 'inherit'],
          timeout: 180_000,
          killSignal: 'SIGKILL',
        },
      )
      // The target has the source's base name, so LibreOffice writes it under the target's name.
      const output = join(outDir, target)
      if (run.error !== undefined || run.status !== 0 || !existsSync(output)) return false
      copyFileSync(output, join(real, target))
      return true
    })
    if (!ok) {
      process.stderr.write(`${target}: LibreOffice failed\n`)
      return 1
    }
    process.stdout.write(`${target}: ok\n`)
  }

  for (const { target } of rows) markdown = updateSourcesRow(markdown, target, sha256Of(join(real, target)), version)
  for (const source of sources) markdown = updateSourcesRow(markdown, `src/${source}`, sha256Of(join(src, source)))
  writeFileSync(sourcesPath, markdown)
  process.stdout.write(`SOURCES.md: ${rows.length + sources.length} rows updated (LibreOffice ${version})\n`)
  return 0
}

if (process.argv[1] === fileURLToPath(import.meta.url)) {
  main(process.argv.slice(2)).then(
    (code) => {
      process.exitCode = code
    },
    (e) => {
      process.stderr.write(`${e instanceof Error ? e.message : String(e)}\n`)
      process.exitCode = 1
    },
  )
}
