// @ts-check
// pnpm corpus:gate: judges a corpus report (scripts/corpus-run.mjs) against the manifest of the POI corpus, the
// expectations that explain its errors (test/corpus/expectations.json) and the last known outcome of every file
// (test/corpus/baseline.json). pnpm corpus:baseline records a report as the baseline.
//
//   node scripts/corpus-gate.mjs [--report <file>] [--release | --fatal-only | --write-baseline | --propose]
//
//   --release          a release allows no fatal outcome, deferred or not
//   --fatal-only       any report (--dir, --include all): only INTERNAL, hang, crash and threw fail it
//   --write-baseline   records the report as the baseline when it passes without one
//   --propose          drafts an expectation for every file that needs one and has none
//
// Time and memory are shown against the baseline but do not gate: machines differ. What gates them are the absolute
// limits the run was made with, 60 seconds and 512 MB.
//
// Exit codes: 0 passed, 1 failed, 2 a wrong call or a missing file.
import { existsSync, readFileSync, writeFileSync } from 'node:fs'
import { join, resolve } from 'node:path'
import { pathToFileURL } from 'node:url'
import {
  BASELINE,
  byCodeUnit,
  COMPARE,
  EXPECTATIONS,
  FATAL,
  GATE_OPTIONS,
  isNative,
  MANIFEST,
  REPORT,
  ROOT,
} from './corpus-lib.mjs'

/** @typedef {import('./corpus-run.mjs').Report} Report */
/** @typedef {import('./corpus-fetch.mjs').Manifest} Manifest */
/**
 * @typedef {{
 *   outcome: string, class: 'broken' | 'encrypted' | 'finding' | 'deferred', reason: string, id?: string,
 *   plan?: string
 * }} Expectation
 */
/** @typedef {Record<string, Expectation>} Expectations */
/**
 * @typedef {{
 *   schema: 1, corpus: string, commit: string | undefined, extractorVersion: number,
 *   reference: {
 *     node: string, platform: string, totalMs: number, p95Ms: number, maxMs: number, p95PeakRssKb: number,
 *     maxPeakRssKb: number
 *   },
 *   outcomes: Record<string, string>
 * }} Baseline
 */

const USAGE =
  'usage: node scripts/corpus-gate.mjs [--report <file>] [--release | --fatal-only | --write-baseline | --propose]'
/** How many problems are listed before the count of the rest. */
const SHOWN_PROBLEMS = 60
const CLASSES = new Set(['broken', 'encrypted', 'finding', 'deferred'])
const KOR_ID = /^KOR-[1-9]\d*$/
const DEFERRED_RULE = 'the class deferred is for INTERNAL, hang, crash and threw, and only for them'
const OPTIONS_RULE =
  `the report was not made with the gate's options (limits ${GATE_OPTIONS.limits}, include ${GATE_OPTIONS.include}, ` +
  `heap ${GATE_OPTIONS.heapMb} MB, timeout ${GATE_OPTIONS.timeoutMs} ms)`
const BASELINE_PROBLEMS = ['changed: ', 'not in the baseline: ', 'only in the baseline: ']
const BASELINE_HINT = `the outcomes differ from ${BASELINE}: when every change is intended, record them with pnpm corpus:baseline and review the diff`

/**
 * Whether an outcome needs an expectation: a fatal outcome on any file, an error on a file the root entry point reads
 * natively.
 *
 * @param {{ file: string, outcome: string, inputFormat?: string }} e
 * @returns {boolean}
 */
export function needsExpectation(e) {
  return FATAL.has(e.outcome) || (e.outcome.startsWith('error:') && isNative(e))
}

/** @param {unknown} value @returns {boolean} */
const blank = (value) => typeof value !== 'string' || value.trim() === ''

/**
 * The first rule the expectation breaks, or `undefined` when it is valid.
 *
 * @param {Expectation} x
 * @returns {string | undefined}
 */
export function invalidExpectation(x) {
  if (blank(x.outcome)) return 'no outcome'
  if (!CLASSES.has(x.class)) return `unknown class "${x.class}"`
  if (blank(x.reason)) return 'no reason'
  if ((x.class === 'deferred') !== FATAL.has(x.outcome)) return DEFERRED_RULE
  if (x.class === 'encrypted' && x.outcome !== 'error:ENCRYPTED') return 'the class encrypted is for error:ENCRYPTED'
  if (x.class === 'finding' || x.class === 'deferred') {
    if (typeof x.id !== 'string' || !KOR_ID.test(x.id)) return 'no id (KOR-<n>)'
    if (blank(x.plan)) return 'no plan'
  }
  return undefined
}

/**
 * The files of a report by path.
 *
 * @param {Report} report
 * @returns {Map<string, Report['files'][number]>}
 */
function byFile(report) {
  return new Map(report.files.map((f) => [f.file, f]))
}

/**
 * Every way the expectations and the outcomes of the report disagree, in code unit order. Each expectation gives at
 * most one line, the first rule that holds: not in the report, needs none, invalid, an id an earlier entry has, a
 * different outcome, deferred in a release.
 *
 * @param {Report} report
 * @param {Expectations} expectations
 * @param {{ release: boolean }} o
 * @returns {string[]}
 */
export function checkExpectations(report, expectations, o) {
  /** @type {string[]} */
  const problems = []
  const files = byFile(report)
  const entries = new Map(Object.entries(expectations))
  /** @type {Map<string, string>} the first file, in path order, that holds each id */
  const ids = new Map()
  for (const file of [...entries.keys()].sort(byCodeUnit)) {
    const x = /** @type {Expectation} */ (entries.get(file))
    const id = typeof x.id === 'string' && x.id !== '' ? x.id : undefined
    const first = id === undefined ? undefined : ids.get(id)
    if (id !== undefined && first === undefined) ids.set(id, file)
    const f = files.get(file)
    if (f === undefined) problems.push(`stale expectation: ${file}: not in the report`)
    else if (!needsExpectation(f)) problems.push(`stale expectation: ${file}: ${f.outcome} needs none`)
    else {
      const invalid = invalidExpectation(x)
      if (invalid !== undefined) problems.push(`invalid expectation: ${file}: ${invalid}`)
      else if (first !== undefined) problems.push(`invalid expectation: ${file}: ${id} is also the id of ${first}`)
      else if (x.outcome !== f.outcome)
        problems.push(`expectation does not match: ${file}: expected ${x.outcome}, got ${f.outcome}`)
      else if (o.release && x.class === 'deferred')
        problems.push(`fatal, deferred as ${id} and not allowed in a release: ${file}: ${f.outcome}`)
    }
  }
  for (const f of report.files) {
    if (!needsExpectation(f) || entries.has(f.file)) continue
    problems.push(`${FATAL.has(f.outcome) ? 'fatal' : 'unexplained'}: ${f.file}: ${f.outcome}`)
  }
  return problems.sort(byCodeUnit)
}

/**
 * Every reason the report fails the gate, in code unit order. A report of another schema or corpus, or one made with
 * other options, gives that one line alone. The baseline, when given, must be equal: an improvement fails too.
 *
 * @param {Report} report
 * @param {Pick<Manifest, 'commit' | 'files'>} manifest
 * @param {Baseline | undefined} baseline
 * @param {Expectations} expectations
 * @param {{ release: boolean }} o
 * @returns {string[]}
 */
export function gate(report, manifest, baseline, expectations, o) {
  if (report.schema !== 1) return [`unknown report schema ${report.schema}`]
  if (report.corpus !== 'poi') return [`the report is not of the POI corpus (corpus: ${report.corpus})`]
  const options = report.options
  if (
    options?.limits !== GATE_OPTIONS.limits ||
    options.include !== GATE_OPTIONS.include ||
    options.heapMb !== GATE_OPTIONS.heapMb ||
    options.timeoutMs !== GATE_OPTIONS.timeoutMs
  )
    return [OPTIONS_RULE]

  /** @type {string[]} */
  const problems = []
  const files = byFile(report)
  if (report.commit !== manifest.commit)
    problems.push(`the report is of another commit (${report.commit}, manifest ${manifest.commit})`)
  const listed = new Set(manifest.files.map(([file]) => file))
  for (const file of listed) if (!files.has(file)) problems.push(`not in the report: ${file}`)
  for (const file of files.keys()) if (!listed.has(file)) problems.push(`not in the manifest: ${file}`)

  problems.push(...checkExpectations(report, expectations, o))

  if (baseline !== undefined) {
    if (baseline.commit !== report.commit)
      problems.push(`the baseline is of another commit (${baseline.commit}, report ${report.commit})`)
    const was = new Map(Object.entries(baseline.outcomes))
    for (const f of report.files) {
      const before = was.get(f.file)
      if (before === undefined) problems.push(`not in the baseline: ${f.file}: ${f.outcome}`)
      else if (before !== f.outcome) problems.push(`changed: ${f.file}: ${before} -> ${f.outcome}`)
    }
    for (const file of was.keys()) if (!files.has(file)) problems.push(`only in the baseline: ${file}`)
  }
  return problems.sort(byCodeUnit)
}

/**
 * Every fatal outcome of any report, in code unit order. Reads neither the manifest, the baseline nor the
 * expectations.
 *
 * @param {Report} report
 * @returns {string[]}
 */
export function fatalOnly(report) {
  return report.files
    .filter((f) => FATAL.has(f.outcome))
    .map((f) => `fatal: ${f.file}: ${f.outcome}`)
    .sort(byCodeUnit)
}

/**
 * The baseline a report records: its outcomes by path, and its time and memory as a reference.
 *
 * @param {Report} report
 * @returns {Baseline}
 */
export function baselineOf(report) {
  const { ms, peakRssKb } = report.summary
  return {
    schema: 1,
    corpus: report.corpus,
    commit: report.commit,
    extractorVersion: report.package.extractorVersion,
    reference: {
      node: report.node,
      platform: report.platform,
      totalMs: ms.total,
      p95Ms: ms.p95,
      maxMs: ms.max,
      p95PeakRssKb: peakRssKb.p95,
      maxPeakRssKb: peakRssKb.max,
    },
    outcomes: Object.fromEntries(
      [...report.files].sort((a, b) => byCodeUnit(a.file, b.file)).map((f) => [f.file, f.outcome]),
    ),
  }
}

/**
 * A draft expectation, in path order, for every file that needs one and has none. `second` holds what a second
 * reader (LibreOffice) made of each file; a file it reads words from is a finding, one it cannot read either is
 * broken.
 *
 * @param {Report} report
 * @param {Expectations} expectations
 * @param {Record<string, { status: string, words: number }>} second
 * @returns {Record<string, Omit<Expectation, 'class'> & { class: string }>}
 */
export function propose(report, expectations, second) {
  /** @type {Array<[string, Omit<Expectation, 'class'> & { class: string }]>} */
  const drafts = []
  const files = [...report.files].sort((a, b) => byCodeUnit(a.file, b.file))
  for (const { file, outcome, inputFormat } of files) {
    const entry = inputFormat === undefined ? { file, outcome } : { file, outcome, inputFormat }
    if (!needsExpectation(entry) || Object.hasOwn(expectations, file)) continue
    const other = Object.hasOwn(second, file) ? second[file] : undefined
    if (FATAL.has(outcome)) drafts.push([file, { outcome, class: 'deferred', id: '', plan: '', reason: '' }])
    else if (outcome === 'error:ENCRYPTED')
      drafts.push([file, { outcome, class: 'encrypted', reason: 'The file is encrypted; no reader decrypts it.' }])
    else if (other === undefined) drafts.push([file, { outcome, class: '', reason: '' }])
    else if (other.status === 'ok' && other.words > 0)
      drafts.push([
        file,
        { outcome, class: 'finding', id: '', plan: '', reason: `LibreOffice reads ${other.words} words from it.` },
      ])
    else
      drafts.push([
        file,
        { outcome, class: 'broken', reason: `LibreOffice gives no text for it either (${other.status}).` },
      ])
  }
  return Object.fromEntries(drafts)
}

/** @typedef {'release' | 'fatal-only' | 'write-baseline' | 'propose'} Mode */
/** @type {ReadonlyMap<string, Mode>} */
const MODES = new Map([
  ['--release', 'release'],
  ['--fatal-only', 'fatal-only'],
  ['--write-baseline', 'write-baseline'],
  ['--propose', 'propose'],
])

/**
 * @param {string[]} args
 * @returns {{ report?: string, mode?: Mode } | undefined}
 */
function parse(args) {
  /** @type {{ report?: string, mode?: Mode }} */
  const o = {}
  for (let i = 0; i < args.length; i++) {
    const arg = args[i] ?? ''
    const mode = MODES.get(arg)
    if (mode !== undefined) {
      if (o.mode !== undefined) return undefined
      o.mode = mode
    } else if (arg === '--report') {
      const value = args[++i]
      if (value === undefined) return undefined
      o.report = value
    } else return undefined
  }
  return o
}

/** @param {string} path @returns {any} */
const readJson = (path) => JSON.parse(readFileSync(path, 'utf8'))

/**
 * `x<now / before>` with two decimals; `n/a` when the baseline value is 0.
 *
 * @param {number} now
 * @param {number} before
 * @returns {string}
 */
const ratio = (now, before) => (before === 0 ? 'n/a' : `x${(now / before).toFixed(2)}`)

/**
 * Writes the first problems, then the count; returns the exit code 1.
 *
 * @param {string[]} problems
 * @param {(line: string) => void} log
 * @returns {number}
 */
function fail(problems, log) {
  for (const p of problems.slice(0, SHOWN_PROBLEMS)) log(p)
  if (problems.length > SHOWN_PROBLEMS) log(`… and ${problems.length - SHOWN_PROBLEMS} more`)
  log(`corpus gate: FAILED, ${problems.length} problem(s)`)
  if (problems.some((p) => BASELINE_PROBLEMS.some((start) => p.startsWith(start)))) log(BASELINE_HINT)
  return 1
}

/**
 * @param {string[]} args
 * @param {(line: string) => void} [log]
 * @param {string} [root] the repository root the files of the corpus are read from and written to
 * @returns {number} the exit code
 */
export function main(args, log = (line) => process.stdout.write(`${line}\n`), root = ROOT) {
  const o = parse(args)
  if (o === undefined) {
    log(USAGE)
    return 2
  }
  try {
    const reportPath = o.report === undefined ? join(root, REPORT) : resolve(o.report)
    if (!existsSync(reportPath)) {
      log('no report; run pnpm corpus:run first')
      return 2
    }
    /** @type {Report} */
    const report = readJson(reportPath)

    if (o.mode === 'fatal-only') {
      const problems = fatalOnly(report)
      if (problems.length > 0) return fail(problems, log)
      log(`corpus gate: ${report.files.length} files, no INTERNAL, hang or crash`)
      return 0
    }

    if (!existsSync(join(root, MANIFEST))) {
      log(`${MANIFEST} is missing`)
      return 2
    }
    /** @type {Manifest} */
    const manifest = readJson(join(root, MANIFEST))
    /** @type {Expectations} */
    const expectations = existsSync(join(root, EXPECTATIONS)) ? readJson(join(root, EXPECTATIONS)) : {}

    if (o.mode === 'propose') {
      /** @type {Record<string, { status: string, words: number }>} */
      const second = {}
      if (existsSync(join(root, COMPARE))) {
        const compare = readJson(join(root, COMPARE))
        for (const [file, entry] of Object.entries(compare.files ?? {})) {
          const read = entry?.readers?.['lo-bridge']
          // defineProperty, not assignment: a file named __proto__ must stay a key
          if (read !== undefined)
            Object.defineProperty(second, file, {
              value: { status: read.status, words: read.words },
              enumerable: true,
            })
        }
      }
      log(JSON.stringify(propose(report, expectations, second), null, 1))
      return 0
    }

    if (o.mode === 'write-baseline') {
      const problems = gate(report, manifest, undefined, expectations, { release: false })
      if (problems.length > 0) return fail(problems, log)
      writeFileSync(join(root, BASELINE), `${JSON.stringify(baselineOf(report), null, 1)}\n`)
      log(`${BASELINE}: ${report.files.length} outcomes written`)
      return 0
    }

    if (!existsSync(join(root, BASELINE))) {
      log(`${BASELINE} is missing; write it with pnpm corpus:baseline`)
      return 2
    }
    /** @type {Baseline} */
    const baseline = readJson(join(root, BASELINE))
    const { ms, peakRssKb } = report.summary
    const reference = baseline.reference
    log(
      `time: total ${ms.total} ms (baseline ${reference.totalMs} ms, ${ratio(ms.total, reference.totalMs)}); ` +
        `peak RSS: max ${peakRssKb.max} kB (baseline ${reference.maxPeakRssKb} kB, ` +
        `${ratio(peakRssKb.max, reference.maxPeakRssKb)})`,
    )
    const problems = gate(report, manifest, baseline, expectations, { release: o.mode === 'release' })
    if (problems.length > 0) return fail(problems, log)
    const classes = Object.values(expectations).map((x) => x.class)
    const deferred = classes.filter((c) => c === 'deferred').length
    const findings = classes.filter((c) => c === 'finding').length
    log(`corpus gate: ${report.files.length} files, passed (deferred ${deferred}, findings ${findings})`)
    return 0
  } catch (error) {
    log(`corpus-gate: ${error instanceof Error ? error.message : String(error)}`)
    return 1
  }
}

if (process.argv[1] !== undefined && import.meta.url === pathToFileURL(process.argv[1]).href)
  process.exitCode = main(process.argv.slice(2))
