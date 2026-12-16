// Tests the packed tarball the way consumers install it (spec §10 and §11). Run `pnpm build` first.
//
//   node scripts/smoke.mjs --pack   packs dist/ into .tmp/smoke/js-officeparser.tgz, writes the test files there,
//                                   copies each smoke project (test/smoke/*) beside them and installs it with npm:
//                                   its tools from its committed package-lock.json, then the tarball
//   node scripts/smoke.mjs --run    runs the installed projects and the installed bin; it never installs, so it
//                                   behaves the same on every supported Node version
//   node scripts/smoke.mjs          both
//
// The run exits 1 when any check fails. The ESM project also runs on Bun and Deno when they are on PATH; a missing
// one is reported as `skipped`. SMOKE_REQUIRE (comma-separated runtime names, e.g. `SMOKE_REQUIRE=bun,deno`) makes
// a listed runtime mandatory: when it is missing or its `--version` probe fails, the run fails instead of skipping it.
// CI that installs both should set it, so a broken install cannot pass as a skip.
//
// The smoke projects' tools (Jest, TypeScript and their dependencies) run on the developer's machine, beside the
// dist/ that the release workflow publishes. So they are installed exactly as each project's committed package-lock.json
// lists them, with no install scripts. To update the lockfiles with the date of a week ago, or the date given, run
//   pnpm smoke:lockfiles [--before=YYYY-MM-DD]
// The committed manifests leave js-officeparser out, so the lockfiles never hold the tarball, which changes with each
// build.
import { spawn, spawnSync } from 'node:child_process'
import {
  closeSync,
  cpSync,
  existsSync,
  mkdirSync,
  mkdtempSync,
  openSync,
  readdirSync,
  readFileSync,
  rmSync,
  writeFileSync,
} from 'node:fs'
import { devNull, tmpdir } from 'node:os'
import { join, relative } from 'node:path'
import process from 'node:process'
import { fileURLToPath } from 'node:url'
import { strToU8, zipSync } from 'fflate'

const ROOT = fileURLToPath(new URL('..', import.meta.url))
const SMOKE = join(ROOT, '.tmp', 'smoke')
const PROJECTS = ['esm', 'cjs', 'jest-cjs', 'types']
/** The package under test. */
const PACKAGE = 'js-officeparser'
const TARBALL = join(SMOKE, 'js-officeparser.tgz')
/** One slide with one text box: "Merhaba". */
const DECK = join(SMOKE, 'deck.pptx')
/**
 * 5000 lines of text (about 300 kB), more than a pipe buffer holds: for the closed-pipe checks of the bin. --json
 * writes each of its 5000 blocks on its own: for the check of a stdout that cannot be written.
 */
const BIG_DECK = join(SMOKE, 'big.pptx')
/** The deck cut in half: a ZIP without its central directory. */
const CORRUPT_DECK = join(SMOKE, 'corrupt.pptx')
/** A document with one paragraph: "Merhaba". */
const DOC = join(SMOKE, 'doc.docx')
/** A workbook with one sheet, Sayfa1, and one row: "Merhaba" and 42. */
const BOOK = join(SMOKE, 'book.xlsx')
/** A deck as an OpenDocument presentation whose content.xml holds a `FAKE ok` line with the deck: see FAKE_SOFFICE. */
const ODP = join(SMOKE, 'deck.odp')
/** The stand-in for soffice in the repository's tests; it is never packed, so the smoke runs it from here. */
const FAKE_SOFFICE = join(ROOT, 'test', 'helpers', 'fake-soffice.mjs')
/** npm, npx, pnpm and the installed bin are .cmd shims on Windows, which only a shell runs. */
const SHELL = process.platform === 'win32'

const project = (name) => join(SMOKE, name)

// ── --pack ──────────────────────────────────────────────────────────

function pack() {
  if (!existsSync(join(ROOT, 'dist', 'index.js'))) throw new Error('dist/ is missing; run pnpm build first')
  rmSync(SMOKE, { recursive: true, force: true })
  mkdirSync(SMOKE, { recursive: true })
  mustSucceed('pnpm pack', exec('pnpm', ['pack', '--out', TARBALL], ROOT))
  const deck = pptx(['Merhaba'])
  writeFileSync(DECK, deck)
  writeFileSync(ODP, fakeOdp(`ok ${Buffer.from(deck).toString('base64')}`))
  const lines = Array.from({ length: 5000 }, (_, i) => `Line ${i + 1} of a text longer than a pipe buffer holds.`)
  writeFileSync(BIG_DECK, pptx(lines))
  writeFileSync(CORRUPT_DECK, deck.subarray(0, deck.length >> 1))
  writeFileSync(DOC, docx(['Merhaba']))
  writeFileSync(BOOK, xlsx([['Merhaba', 42]]))
  for (const name of PROJECTS) {
    const dir = project(name)
    cpSync(join(ROOT, 'test', 'smoke', name), dir, { recursive: true })
    const flags = ['--ignore-scripts', '--no-audit', '--no-fund']
    // The tools exactly as the committed lockfile lists them; npm ci fails rather than resolve anything afresh.
    mustSucceed(`npm ci (${name})`, exec('npm', ['ci', ...flags], dir))
    // Then the package under test, not saved, so the lockfile is never rewritten with the tarball.
    const tarball = relative(dir, TARBALL)
    mustSucceed(`npm install ${tarball} (${name})`, exec('npm', ['install', '--no-save', ...flags, tarball], dir))
    const unlocked = unlockedPackages(dir)
    if (unlocked.length > 0)
      throw new Error(`npm installed packages that ${name}/package-lock.json does not lock: ${unlocked.join(', ')}`)
    // List it in the copy's manifest, as a consumer's project does: runtimes such as Deno read the dependencies there.
    const manifest = readJson(join(dir, 'package.json'))
    manifest.dependencies = { ...manifest.dependencies, [PACKAGE]: `file:${tarball}` }
    writeFileSync(join(dir, 'package.json'), `${JSON.stringify(manifest, null, 2)}\n`)
  }
  console.log(`packed ${TARBALL} and installed ${PROJECTS.join(', ')}`)
}

/**
 * The packages installed in `dir` (npm's record of node_modules, node_modules/.package-lock.json) other than the
 * package under test that the project's package-lock.json does not list at the same version and integrity. A
 * package the lockfile lists may be missing: an optional dependency for another platform is not installed.
 */
function unlockedPackages(dir) {
  const locked = readJson(join(dir, 'package-lock.json')).packages
  const installed = readJson(join(dir, 'node_modules', '.package-lock.json')).packages
  return Object.entries(installed)
    .filter(([path, pkg]) => {
      if (path === `node_modules/${PACKAGE}`) return false
      const lock = locked[path]
      return lock === undefined || lock.version !== pkg.version || lock.integrity !== pkg.integrity
    })
    .map(([path, pkg]) => `${path}@${pkg.version}`)
}

/**
 * An OpenDocument presentation whose content.xml is the fake soffice's `FAKE <command>` line. Stored (level 0), so that
 * the fake soffice sees the line in the raw bytes of the archive.
 */
function fakeOdp(command) {
  return zipSync({
    mimetype: [strToU8('application/vnd.oasis.opendocument.presentation'), { level: 0 }],
    'content.xml': [strToU8(`\nFAKE ${command}\n`), { level: 0 }],
  })
}

const NS_P = 'http://schemas.openxmlformats.org/presentationml/2006/main'
const NS_A = 'http://schemas.openxmlformats.org/drawingml/2006/main'
const NS_W = 'http://schemas.openxmlformats.org/wordprocessingml/2006/main'
const NS_X = 'http://schemas.openxmlformats.org/spreadsheetml/2006/main'
const NS_R = 'http://schemas.openxmlformats.org/officeDocument/2006/relationships'
const NS_RELS = 'http://schemas.openxmlformats.org/package/2006/relationships'
const NS_CT = 'http://schemas.openxmlformats.org/package/2006/content-types'
const PML = 'application/vnd.openxmlformats-officedocument.presentationml'
const WML = 'application/vnd.openxmlformats-officedocument.wordprocessingml'
const SML = 'application/vnd.openxmlformats-officedocument.spreadsheetml'
const XML_DECL = '<?xml version="1.0" encoding="UTF-8" standalone="yes"?>'

const escapeXml = (s) => s.replace(/&/g, '&amp;').replace(/</g, '&lt;')

/** A one-slide PPTX whose only shape is a text box with one paragraph per string. */
function pptx(paragraphs) {
  const text = paragraphs.map((p) => `<a:p><a:r><a:t>${escapeXml(p)}</a:t></a:r></a:p>`).join('')
  const files = {
    '[Content_Types].xml':
      `${XML_DECL}<Types xmlns="${NS_CT}">` +
      '<Default Extension="rels" ContentType="application/vnd.openxmlformats-package.relationships+xml"/>' +
      '<Default Extension="xml" ContentType="application/xml"/>' +
      `<Override PartName="/ppt/presentation.xml" ContentType="${PML}.presentation.main+xml"/>` +
      `<Override PartName="/ppt/slides/slide1.xml" ContentType="${PML}.slide+xml"/></Types>`,
    '_rels/.rels':
      `${XML_DECL}<Relationships xmlns="${NS_RELS}">` +
      `<Relationship Id="rId1" Type="${NS_R}/officeDocument" Target="ppt/presentation.xml"/></Relationships>`,
    'ppt/presentation.xml':
      `${XML_DECL}<p:presentation xmlns:a="${NS_A}" xmlns:r="${NS_R}" xmlns:p="${NS_P}">` +
      '<p:sldIdLst><p:sldId id="256" r:id="rId1"/></p:sldIdLst>' +
      '<p:sldSz cx="12192000" cy="6858000"/><p:notesSz cx="6858000" cy="9144000"/></p:presentation>',
    'ppt/_rels/presentation.xml.rels':
      `${XML_DECL}<Relationships xmlns="${NS_RELS}">` +
      `<Relationship Id="rId1" Type="${NS_R}/slide" Target="slides/slide1.xml"/></Relationships>`,
    'ppt/slides/slide1.xml':
      `${XML_DECL}<p:sld xmlns:a="${NS_A}" xmlns:r="${NS_R}" xmlns:p="${NS_P}"><p:cSld><p:spTree>` +
      '<p:nvGrpSpPr><p:cNvPr id="1" name=""/><p:cNvGrpSpPr/><p:nvPr/></p:nvGrpSpPr><p:grpSpPr/>' +
      '<p:sp><p:nvSpPr><p:cNvPr id="2" name="TextBox 1"/><p:cNvSpPr txBox="1"/><p:nvPr/></p:nvSpPr><p:spPr/>' +
      `<p:txBody><a:bodyPr/><a:lstStyle/>${text}</p:txBody></p:sp></p:spTree></p:cSld></p:sld>`,
  }
  return zipFiles(files)
}

/** A DOCX whose body holds one paragraph per string. */
function docx(paragraphs) {
  const text = paragraphs.map((p) => `<w:p><w:r><w:t>${escapeXml(p)}</w:t></w:r></w:p>`).join('')
  return zipFiles({
    '[Content_Types].xml':
      `${XML_DECL}<Types xmlns="${NS_CT}">` +
      '<Default Extension="rels" ContentType="application/vnd.openxmlformats-package.relationships+xml"/>' +
      '<Default Extension="xml" ContentType="application/xml"/>' +
      `<Override PartName="/word/document.xml" ContentType="${WML}.document.main+xml"/></Types>`,
    '_rels/.rels':
      `${XML_DECL}<Relationships xmlns="${NS_RELS}">` +
      `<Relationship Id="rId1" Type="${NS_R}/officeDocument" Target="word/document.xml"/></Relationships>`,
    'word/document.xml': `${XML_DECL}<w:document xmlns:w="${NS_W}"><w:body>${text}</w:body></w:document>`,
  })
}

/**
 * An XLSX with one sheet, Sayfa1, holding `rows` (arrays of strings and numbers, in columns A to Z) from cell A1:
 * strings as inline strings, so the workbook needs no shared strings part.
 */
function xlsx(rows) {
  const column = (i) => String.fromCharCode(65 + i)
  const cell = (value, ref) =>
    typeof value === 'number'
      ? `<c r="${ref}"><v>${value}</v></c>`
      : `<c r="${ref}" t="inlineStr"><is><t>${escapeXml(value)}</t></is></c>`
  const data = rows
    .map((row, r) => `<row r="${r + 1}">${row.map((v, c) => cell(v, `${column(c)}${r + 1}`)).join('')}</row>`)
    .join('')
  return zipFiles({
    '[Content_Types].xml':
      `${XML_DECL}<Types xmlns="${NS_CT}">` +
      '<Default Extension="rels" ContentType="application/vnd.openxmlformats-package.relationships+xml"/>' +
      '<Default Extension="xml" ContentType="application/xml"/>' +
      `<Override PartName="/xl/workbook.xml" ContentType="${SML}.sheet.main+xml"/>` +
      `<Override PartName="/xl/worksheets/sheet1.xml" ContentType="${SML}.worksheet+xml"/></Types>`,
    '_rels/.rels':
      `${XML_DECL}<Relationships xmlns="${NS_RELS}">` +
      `<Relationship Id="rId1" Type="${NS_R}/officeDocument" Target="xl/workbook.xml"/></Relationships>`,
    'xl/workbook.xml':
      `${XML_DECL}<workbook xmlns="${NS_X}" xmlns:r="${NS_R}">` +
      '<sheets><sheet name="Sayfa1" sheetId="1" r:id="rId1"/></sheets></workbook>',
    'xl/_rels/workbook.xml.rels':
      `${XML_DECL}<Relationships xmlns="${NS_RELS}">` +
      `<Relationship Id="rId1" Type="${NS_R}/worksheet" Target="worksheets/sheet1.xml"/></Relationships>`,
    'xl/worksheets/sheet1.xml': `${XML_DECL}<worksheet xmlns="${NS_X}"><sheetData>${data}</sheetData></worksheet>`,
  })
}

/** A ZIP archive of `files` (name → XML text), with a fixed modification time. */
function zipFiles(files) {
  const entries = Object.entries(files).map(([name, xml]) => [name, strToU8(xml)])
  return zipSync(Object.fromEntries(entries), { mtime: new Date(2000, 0, 1) })
}

// ── --run ───────────────────────────────────────────────────────────

let failures = 0

/** The other runtimes the ESM project runs on, with their arguments. */
const RUNTIMES = {
  bun: ['smoke.mjs', DECK, DOC, BOOK],
  deno: ['run', '-A', 'smoke.mjs', DECK, DOC, BOOK],
}

async function runAll() {
  if (!existsSync(TARBALL)) throw new Error('nothing is packed; run node scripts/smoke.mjs --pack first')
  const required = requiredRuntimes()
  console.log(`smoke checks with Node ${process.version}`)

  check('node ESM import', smokeOk(exec(process.execPath, ['smoke.mjs', DECK, DOC, BOOK], project('esm'))))
  check(
    'node ESM import dist/js-officeparser.min.js',
    smokeOk(exec(process.execPath, ['min.mjs', DECK], project('esm'))),
  )
  check('node CJS require', smokeOk(exec(process.execPath, ['smoke.cjs', DECK, DOC, BOOK], project('cjs'))))
  check('jest CJS require', jestPassed())
  // js-officeparser/libreoffice runs the fake soffice, a Node script: Node only, and POSIX only.
  if (process.platform === 'win32') console.log('skipped: js-officeparser/libreoffice on win32')
  else {
    const args = [DECK, ODP, FAKE_SOFFICE]
    check(
      'node ESM import js-officeparser/libreoffice',
      smokeOk(exec(process.execPath, ['libreoffice.mjs', ...args], project('esm'))),
    )
    check(
      'node CJS require js-officeparser/libreoffice',
      smokeOk(exec(process.execPath, ['libreoffice.cjs', ...args], project('cjs'))),
    )
  }

  const types = project('types')
  const tsc = join(types, 'node_modules', 'typescript', 'bin', 'tsc')
  const { version: tsVersion } = readJson(join(types, 'node_modules', 'typescript', 'package.json'))
  const configs = readdirSync(types).filter((f) => /^tsconfig\..+\.json$/.test(f) && f !== 'tsconfig.base.json')
  if (configs.length === 0) check('types matrix', 'no tsconfig.<environment>-<resolution>.json found')
  for (const config of configs) {
    const r = exec(process.execPath, [tsc, '-p', config], types)
    check(`types (TypeScript ${tsVersion}) ${config}`, r.status === 0 ? undefined : failure(r))
  }

  await checkBin()

  for (const [runtime, args] of Object.entries(RUNTIMES)) {
    const probe = exec(runtime, ['--version'], project('esm'))
    const name = `${runtime} ESM import`
    const missing = `SMOKE_REQUIRE lists ${runtime}, but \`${runtime} --version\` failed`
    if (probe.status === 0) check(name, smokeOk(exec(runtime, args, project('esm'))))
    else if (required.has(runtime)) check(name, `${missing}\n${failure(probe)}`)
    else console.log(`skipped: ${runtime} not installed`)
  }

  if (failures > 0) {
    console.log(`\n${failures} smoke check(s) failed`)
    process.exitCode = 1
  } else console.log('\nall smoke checks passed')
}

/** The runtimes SMOKE_REQUIRE names. An unknown name is an error, so a typo cannot turn the requirement off. */
function requiredRuntimes() {
  const names = (process.env.SMOKE_REQUIRE ?? '').split(',').map((s) => s.trim())
  const required = new Set(names.filter((s) => s !== ''))
  const unknown = [...required].filter((name) => !Object.hasOwn(RUNTIMES, name)).join(', ')
  const known = Object.keys(RUNTIMES).join(', ')
  if (unknown !== '') throw new Error(`SMOKE_REQUIRE names an unknown runtime: ${unknown} (known: ${known})`)
  return required
}

/**
 * Runs the Jest project and reads Jest's own verdict from its JSON report: every suite passed, with at least one test.
 * Watchman is off: the project sits inside this repository, which watchman would crawl. `npx --no` runs only the
 * installed jest; without it, npx would download one when the local install is missing. The `--` ends npx's own
 * options: npx reads `--no jest` as an option with a value and would then take Jest's flags as npm's.
 */
function jestPassed() {
  const dir = project('jest-cjs')
  const report = join(dir, 'jest-report.json')
  rmSync(report, { force: true })
  const args = ['--no', '--', 'jest', '--ci', '--no-watchman', '--json', `--outputFile=${report}`]
  const r = exec('npx', args, dir, { SMOKE_DECK: DECK, SMOKE_DOC: DOC, SMOKE_BOOK: BOOK })
  if (r.status !== 0 || !existsSync(report)) return failure(r)
  const { success, numTotalTests, numPassedTests, testResults } = readJson(report)
  const passed = success === true && numTotalTests > 0 && numPassedTests === numTotalTests
  return passed && testResults.every((suite) => suite.status === 'passed') ? undefined : failure(r)
}

/**
 * The installed bin, from the ESM project: exit codes, output streams, --version, a reader that stops early, a stdout
 * that cannot be written, and --libreoffice with the fake soffice.
 */
async function checkBin() {
  const dir = project('esm')
  const installed = join(dir, 'node_modules', 'js-officeparser')
  const pkg = readJson(join(installed, 'package.json'))
  if (typeof pkg.bin?.['js-officeparser'] !== 'string') {
    check('bin', 'the packed package.json has no js-officeparser bin')
    return
  }
  const bin = join(dir, 'node_modules', '.bin', SHELL ? 'js-officeparser.cmd' : 'js-officeparser')
  const binFile = join(installed, pkg.bin['js-officeparser'])
  const source = readFileSync(binFile, 'utf8')
  check(
    'bin runs the built root and libreoffice entries',
    source.startsWith('#!/usr/bin/env node\n') &&
      /\bfrom\s*["']\.\/index\.js["']/.test(source) &&
      /\bfrom\s*["']\.\/libreoffice\.js["']/.test(source)
      ? undefined
      : `${binFile} must start with a node shebang and import ./index.js and ./libreoffice.js rather than bundle them`,
  )

  const text = exec(bin, [DECK], dir)
  check('bin <deck>: text, exit 0', expect(text, { status: 0, stdout: 'Merhaba\n', stderr: '' }))
  check(
    'bin <deck> <deck>: two sections, exit 0',
    expect(exec(bin, [DECK, DECK], dir), {
      status: 0,
      stdout: `==> ${DECK} <==\nMerhaba\n\n==> ${DECK} <==\nMerhaba\n`,
      stderr: '',
    }),
  )
  const corrupt = exec(bin, [CORRUPT_DECK], dir)
  check(
    'bin <corrupt deck>: exit 1',
    expect(corrupt, { status: 1, stdout: '' }) ??
      (corrupt.stderr.startsWith('error: CORRUPT: ') ? undefined : failure(corrupt)),
  )
  const usage = exec(bin, ['--bogus'], dir)
  check(
    'bin --bogus: exit 2',
    expect(usage, { status: 2, stdout: '' }) ??
      (usage.stderr.startsWith('error: unknown option --bogus\n') ? undefined : failure(usage)),
  )
  // The version of the package.json packed into the tarball, which the bin reads from beside dist/.
  const { version } = pkg
  check(
    `bin --version: ${version}`,
    expect(exec(bin, ['--version'], dir), { status: 0, stdout: `${version}\n`, stderr: '' }),
  )
  const early = await readFirstByte(bin, [BIG_DECK], dir)
  check('bin <big deck> | head -c 1: no stack trace, exit 0', expect(early, { status: 0, stdout: 'L', stderr: '' }))
  const earlyJson = await readFirstByte(bin, ['--json', BIG_DECK], dir)
  check(
    'bin --json <big deck> | head -c 1: no stack trace, exit 0',
    expect(earlyJson, { status: 0, stdout: '{', stderr: '' }),
  )
  const unwritable = writeToReadOnly(binFile, ['--json', BIG_DECK], dir)
  check(
    'bin --json <big deck> 1</dev/null: one error line, exit 2',
    expect(unwritable, { status: 2 }) ??
      (/^error: cannot write the output: [^\n]*\n$/.test(unwritable.stderr) ? undefined : failure(unwritable)),
  )

  // --libreoffice runs the fake soffice, a Node script, and signals a process group: POSIX only.
  if (process.platform === 'win32') {
    console.log('skipped: bin --libreoffice on win32')
    return
  }
  // LibreOffice is looked up only for a file that needs the converter: a PPTX is read natively without it.
  check(
    'bin <deck> --libreoffice=/nonexistent/soffice: text, exit 0',
    expect(exec(bin, [DECK, '--libreoffice=/nonexistent/soffice'], dir), {
      status: 0,
      stdout: 'Merhaba\n',
      stderr: '',
    }),
  )
  check(
    'bin <odp> --libreoffice=/nonexistent/soffice: one error line, exit 2',
    expect(exec(bin, [ODP, '--libreoffice=/nonexistent/soffice'], dir), {
      status: 2,
      stdout: '',
      stderr: 'error: LibreOffice was not found at /nonexistent/soffice\n',
    }),
  )
  // The ODP goes through the converter (a PPTX would not). The time limit catches a timer that runSoffice leaves
  // running, which would keep the bin alive for timeoutMs after its output.
  check(
    'bin <odp> --libreoffice=<fake soffice>: text, exit 0',
    expect(exec(bin, [ODP, `--libreoffice=${FAKE_SOFFICE}`], dir, {}, 15_000), {
      status: 0,
      stdout: 'Merhaba\n',
      stderr: '',
    }),
  )
  // The bin must die by the signal, as it does without --libreoffice, once soffice is stopped and its folder removed.
  check('bin stops LibreOffice on Ctrl-C and dies by SIGINT', await interruptBin(bin, dir, 'SIGINT'))
  check('bin stops LibreOffice on SIGTERM and dies by SIGTERM', await interruptBin(bin, dir, 'SIGTERM'))
  check('bin stops LibreOffice on SIGHUP and dies by SIGHUP', await interruptBin(bin, dir, 'SIGHUP'))
  // bash ends a loop on Ctrl-C only when the child died of SIGINT ("wait and cooperative exit").
  if (existsSync('/bin/bash'))
    check('bash loop over the bin ends on Ctrl-C', await interruptBin(bin, dir, 'SIGINT', { loop: true }))
  else console.log('skipped: bash loop over the bin (no /bin/bash)')
}

/**
 * Runs the bin with --libreoffice=<fake soffice> on an ODP that makes the fake soffice hang, with TMPDIR in a fresh
 * folder, and sends `signal` once the fake soffice has written its pids: to the bin, or with `loop`, to the process
 * group of a bash loop over two such runs, as a terminal's Ctrl-C does. Undefined when the bin (and bash) died by
 * `signal` with nothing printed, the fake soffice and its child died, TMPDIR held the conversion folder before the
 * signal and nothing after it, and the loop never started its second run.
 */
async function interruptBin(bin, cwd, signal, { loop = false } = {}) {
  const root = mkdtempSync(join(tmpdir(), 'jsop-smoke-'))
  const tmp = join(root, 'tmp')
  const pidfiles = [join(root, 'pids1'), join(root, 'pids2')]
  const option = `--libreoffice=${FAKE_SOFFICE}`
  let child
  try {
    mkdirSync(tmp)
    for (const [i, pidfile] of pidfiles.entries())
      writeFileSync(join(root, `hang${i + 1}.odp`), fakeOdp(`hang ${pidfile}`))
    const options = { cwd, env: { ...process.env, TMPDIR: tmp }, stdio: ['ignore', 'pipe', 'pipe'], detached: loop }
    child = loop
      ? spawn('/bin/bash', ['-c', 'for i in 1 2; do "$0" "$1/hang$i.odp" "$2"; done', bin, root, option], options)
      : spawn(bin, [join(root, 'hang1.odp'), option], options)
    const run = { status: null, stdout: '', stderr: '' }
    child.stdout.setEncoding('utf8').on('data', (s) => {
      run.stdout += s
    })
    child.stderr.setEncoding('utf8').on('data', (s) => {
      run.stderr += s
    })
    const closed = new Promise((resolve) => {
      child.on('error', (err) => {
        run.stderr += err.message
        resolve()
      })
      child.on('close', (status, sig) => {
        run.status = status ?? sig
        resolve()
      })
    })
    if (!(await waitFor(() => existsSync(pidfiles[0]), 10_000)))
      return `the fake soffice wrote no pids within 10 s\n${failure(run)}`
    // The pids are written after the conversion folder is made, so its absence below means something.
    const before = readdirSync(tmp)
    if (before.length !== 1 || !before[0].startsWith('js-officeparser-'))
      return `TMPDIR does not hold the conversion folder alone: ${JSON.stringify(before)}`
    if (loop) process.kill(-child.pid, signal)
    else child.kill(signal)
    if (!(await waitFor(closed, 10_000))) return `${loop ? 'bash' : 'the bin'} did not end within 10 s of ${signal}`
    const problem = expect(run, { status: signal, stdout: '', stderr: '' })
    if (problem !== undefined) return problem
    const pids = readPids(pidfiles[0])
    if (!(await waitFor(() => !pids.some(alive), 5000))) return `still running 5 s after the bin ended: ${pids}`
    if (existsSync(pidfiles[1])) return 'the loop went on to its second run'
    const after = readdirSync(tmp)
    return after.length === 0 ? undefined : `left in TMPDIR: ${after.join(', ')}`
  } finally {
    // After a failure, nothing started here may keep running: the bin (or bash) and each fake soffice's group.
    if (child?.pid !== undefined && child.exitCode === null && child.signalCode === null) {
      if (loop) killGroup(child.pid)
      else child.kill('SIGKILL')
    }
    for (const pidfile of pidfiles) {
      const pids = existsSync(pidfile) ? readPids(pidfile) : []
      if (pids.some(alive)) killGroup(pids[0])
    }
    rmSync(root, { recursive: true, force: true })
  }
}

/** The pids a fake soffice wrote: its own, then its child's. */
function readPids(pidfile) {
  return readFileSync(pidfile, 'utf8').trim().split(/\s+/).map(Number)
}

/** Whether a process with this pid exists; one we may not signal (EPERM) exists too. */
function alive(pid) {
  try {
    process.kill(pid, 0)
    return true
  } catch (err) {
    return err.code === 'EPERM'
  }
}

/** Kills the process group `pid` leads; never throws. */
function killGroup(pid) {
  try {
    process.kill(-pid, 'SIGKILL')
  } catch {
    // Gone already.
  }
}

/**
 * True once `until` holds (a function, checked every 50 ms) or settles (a promise); false after `ms`.
 */
async function waitFor(until, ms) {
  const deadline = Date.now() + ms
  if (typeof until !== 'function') {
    let timer
    const timeout = new Promise((resolve) => {
      timer = setTimeout(resolve, ms, false)
    })
    return Promise.race([until.then(() => true), timeout]).finally(() => clearTimeout(timer))
  }
  while (!until()) {
    if (Date.now() >= deadline) return false
    await new Promise((resolve) => setTimeout(resolve, 50))
  }
  return true
}

/**
 * Runs `node bin args 1</dev/null`: stdout is opened read-only, so every write to it fails (EBADF). The first failure
 * must end the output: one error line, however many writes the output would take.
 */
function writeToReadOnly(bin, args, cwd) {
  const stdout = openSync(devNull, 'r')
  try {
    const r = spawnSync(process.execPath, [bin, ...args], { cwd, encoding: 'utf8', stdio: ['ignore', stdout, 'pipe'] })
    return { status: r.status, stdout: '', stderr: r.error ? r.error.message : (r.stderr ?? '') }
  } finally {
    closeSync(stdout)
  }
}

/**
 * Runs `command` like `command args | head -c 1`: reads the first byte of its stdout, then closes the pipe while the
 * command is still writing, so its next write fails with EPIPE.
 */
function readFirstByte(command, args, cwd) {
  return new Promise((resolve) => {
    const child = spawn(command, args, { cwd, shell: SHELL, stdio: ['ignore', 'pipe', 'pipe'] })
    let stdout = ''
    let stderr = ''
    child.stdout.once('data', (chunk) => {
      stdout = chunk.subarray(0, 1).toString('utf8')
      child.stdout.destroy()
    })
    child.stderr.setEncoding('utf8').on('data', (s) => {
      stderr += s
    })
    child.on('error', (err) => resolve({ status: null, stdout, stderr: `${stderr}${err.message}` }))
    child.on('close', (status) => resolve({ status, stdout, stderr }))
  })
}

// ── helpers ─────────────────────────────────────────────────────────

/**
 * Runs a command to its end; never throws. A command that cannot start, or that `timeout` (ms) stops, has status null
 * and the reason on stderr.
 */
function exec(command, args, cwd, env = {}, timeout = undefined) {
  const shell = SHELL && command !== process.execPath
  const r = spawnSync(command, args, { cwd, shell, encoding: 'utf8', env: { ...process.env, ...env }, timeout })
  return { status: r.status, stdout: r.stdout ?? '', stderr: r.error ? r.error.message : (r.stderr ?? '') }
}

function mustSucceed(what, r) {
  if (r.status !== 0) throw new Error(`${what} failed\n${failure(r)}`)
}

/** A smoke project's run: exit 0 and `smoke ok` on stdout. */
function smokeOk(r) {
  return r.status === 0 && r.stdout.trim() === 'smoke ok' ? undefined : failure(r)
}

/** Undefined when `r` has each expected field, else a description of the run. */
function expect(r, fields) {
  return Object.entries(fields).every(([key, value]) => r[key] === value) ? undefined : failure(r, fields)
}

function failure(r, expected) {
  const lines = [`exit status ${r.status}`, `stdout: ${JSON.stringify(r.stdout.slice(0, 2000))}`]
  lines.push(`stderr: ${JSON.stringify(r.stderr.slice(0, 4000))}`)
  if (expected !== undefined) lines.push(`expected: ${JSON.stringify(expected)}`)
  return lines.join('\n')
}

/** Prints the outcome of one check; `problem` is undefined when it passed. */
function check(name, problem) {
  if (problem === undefined) {
    console.log(`ok    ${name}`)
    return
  }
  failures++
  console.log(`FAIL  ${name}\n${problem.replace(/^/gm, '      ')}`)
}

function readJson(file) {
  return JSON.parse(readFileSync(file, 'utf8'))
}

// ── main ────────────────────────────────────────────────────────────

const modes = process.argv.slice(2)
const unknown = modes.filter((m) => m !== '--pack' && m !== '--run')
if (unknown.length > 0) {
  console.error(`unknown argument ${unknown[0]}\nusage: node scripts/smoke.mjs [--pack] [--run]`)
  process.exit(2)
}
try {
  if (modes.length === 0 || modes.includes('--pack')) pack()
  if (modes.length === 0 || modes.includes('--run')) await runAll()
} catch (err) {
  console.error(`smoke: ${err instanceof Error ? err.message : String(err)}`)
  process.exitCode = 1
}
