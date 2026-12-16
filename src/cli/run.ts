import type {
  Converter,
  ExtractOptions,
  ExtractResult,
  HiddenKind,
  HiddenSummary,
  Limits,
  TableTextFormat,
  Warning,
} from '../api/types'
import { DEFAULT_LIMITS, EDGE_LIMITS, extract } from '../index'
import { libreOffice } from '../libreoffice'
import { causeLine, failureMessage, oneLine } from './messages'

// The js-officeparser command (spec §6, CLI). It reads each file itself and hands its bytes to the root extract; the
// file name never decides the format. stdout carries only the text or the JSON results, so it can be piped; warnings,
// the hidden-content note and errors go to stderr.

/** What the command reads and writes; src/cli.ts gives the Node streams and files, tests give fakes. */
export interface CliIo {
  /**
   * Writes `s` to stdout. False in return means stdout has failed: runCli writes nothing more (src/cli/stdout.ts
   * reports the failure). A promise means stdout is backed up: runCli writes nothing more until it settles, and stops
   * if it settles to false.
   */
  stdout(s: string): void | boolean | Promise<void> | Promise<boolean>
  stderr(s: string): void
  /** Reads the file at `path`; past `maxBytes` it may stop early (extract then rejects the input as too large). */
  readFile(path: string, maxBytes?: number): Promise<Uint8Array>
  /** Reads stdin to its end; past `maxBytes` it may stop early, as readFile. */
  readStdin(maxBytes?: number): Promise<Uint8Array>
  /** The npm package version (package.json `version`), for --version; not the result's `version` field. */
  readVersion(): Promise<string>
  /** The soffice to run for --libreoffice[=path]; undefined when none is found. Missing means none is ever found. */
  locateLibreOffice?(path: string | undefined): Promise<string | undefined>
  /** A signal that aborts after `ms` milliseconds; AbortSignal.timeout when absent. */
  timeout?(ms: number): AbortSignal
}

/**
 * Exit codes (spec §6, CLI): success (ok, partial or empty), a document error or a timeout, a usage error, a read error
 * (LibreOffice not found included), a partial result with --strict, and an interrupt (base.signal aborted), the code a
 * shell reports for SIGINT. src/cli.ts dies by the signal itself instead, where it can. With several files the worst
 * one wins: a usage or read error, then a document error, then a partial result.
 */
const EXIT_OK = 0
const EXIT_DOCUMENT_ERROR = 1
const EXIT_USAGE = 2
const EXIT_IO = 2
const EXIT_PARTIAL = 3
const EXIT_INTERRUPTED = 130

const USAGE = `Usage: js-officeparser [options] <file|->...
       js-officeparser --help | --version

Prints the text of DOCX, XLSX, XLSB and PPTX files. "-" reads one file from stdin.

  --format=text|json|jsonl    text (default); json: the whole result of one file; jsonl: one JSON line per file
  --json                      the same as --format=json
  --table-text=tab|pipe|csv   how the cells of a table row are joined in the text (default: tab)
  --hidden                    include hidden text, slides and shapes (XLSX, XLSB: sheets, rows, columns)
  --comments                  Word documents: include comments
  --no-footnotes              leave out DOCX footnotes and endnotes
  --no-notes                  leave out PPTX speaker notes
  --no-headers-footers        leave out DOCX headers and footers and PPTX slide footers
  --limits=default|edge|none  the limits of each file: the default ones, the lower EDGE_LIMITS, or none
  --timeout=<ms>              give up on a file after this many milliseconds; it counts as a document error
  --on-output-limit=error     fail instead of truncating when an output limit is reached
  --strict                    exit 3 when a file was read only in part (status "partial")
  --libreoffice[=path]        convert legacy and OpenDocument files with LibreOffice: those without a native reader, and those the native reader finds corrupt (needs LibreOffice installed)
  --                          treat every argument after it as a file
  -h, --help                  print this help
  --version                   print the package version

Exit codes: 0 success, 1 document error or timeout, 2 usage or I/O error, 3 partial result with --strict.
With several files: 2 if any had a usage or I/O error, else 1 if any had a document error, else 3 or 0.
`

/** What a usage error prints after its reason, instead of the whole usage. */
const HINT = 'Run "js-officeparser --help" for the options.\n'

/** The largest --timeout: the largest delay a timer takes. */
const MAX_TIMEOUT = 2_147_483_647

type OutputFormat = 'text' | 'json' | 'jsonl'
type LimitsName = 'default' | 'edge' | 'none'

const FORMATS: readonly OutputFormat[] = ['text', 'json', 'jsonl']
const TABLE_TEXTS: readonly TableTextFormat[] = ['tab', 'pipe', 'csv']
const LIMITS: readonly LimitsName[] = ['default', 'edge', 'none']

/** The hidden-content kinds in the order the note names them, with their singular nouns. */
const HIDDEN_NOUNS: ReadonlyArray<readonly [HiddenKind, string]> = [
  ['slides', 'slide'],
  ['sheets', 'sheet'],
  ['rows', 'row'],
  ['columns', 'column'],
  ['shapes', 'shape'],
  ['paragraphs', 'paragraph'],
]

/**
 * A parsed command line: help, the version, or an extraction (the files in order, '-' for stdin; the output format; the
 * limits of each file, its timeout and whether a partial result fails; the options; with --libreoffice, the soffice
 * path given, undefined to look for one).
 */
type Command =
  | { action: 'help' }
  | { action: 'version' }
  | {
      action: 'extract'
      files: string[]
      format: OutputFormat
      limits: LimitsName
      timeout: number | undefined
      strict: boolean
      options: ExtractOptions
      libreoffice: { path: string | undefined } | undefined
    }

/**
 * Runs the command for `argv` (the arguments after the script name) and resolves to its exit code. `base.limits` is
 * for tests only (small limits, laid over those of --limits); `base.signal` is given by src/cli.ts, which aborts it on
 * SIGINT, SIGTERM or SIGHUP when --libreoffice is given. Once it is aborted, runCli writes nothing more, stops waiting
 * for a backed-up stdout and resolves to 130. Rejects only on a bug: every document problem is a failed result, every
 * usage or read problem exit 2.
 *
 * The files are read in the order given, one at a time; a file that cannot be read, fails or times out does not stop
 * the ones after it. With several files, text mode writes the text of each file that was read under a line
 * `==> name <==`, and each stderr line names its file.
 *
 * With --libreoffice, LibreOffice is looked up only when a file needs the converter, once for the run (see
 * lazyLibreOffice). A file that needed it when it was not found and so has no reader (UNSUPPORTED_FORMAT) gives one
 * error line saying so, and counts as a read error; any other result is written as usual.
 */
export async function runCli(
  argv: string[],
  io: CliIo,
  base?: Pick<ExtractOptions, 'limits' | 'signal'>,
): Promise<number> {
  const interrupted = (): boolean => base?.signal?.aborted === true
  const command = parse(argv)
  if (typeof command === 'string') {
    io.stderr(`error: ${oneLine(command)}\n${HINT}`)
    return EXIT_USAGE
  }
  if (command.action === 'help') {
    await write(io, USAGE)
    return EXIT_OK
  }
  if (command.action === 'version') {
    let version: string
    try {
      version = await io.readVersion()
    } catch (err) {
      io.stderr(`error: cannot read the version: ${oneLine(messageOf(err))}\n`)
      return EXIT_IO
    }
    await write(io, `${version}\n`)
    return EXIT_OK
  }
  const { files, format, timeout } = command
  const limits: Limits = { ...limitsOf(command.limits), ...base?.limits }
  const signal = base?.signal
  const several = files.length > 1
  let ioError = false
  let documentError = false
  let partial = false
  /** The text sections written so far (several files in text mode): each after the first starts with a blank line. */
  let sections = 0
  const lookup = command.libreoffice === undefined ? undefined : lazyLibreOffice(io, command.libreoffice.path, timeout)
  if (lookup !== undefined) command.options.convert = lookup.convert
  for (const file of files) {
    const name = file === '-' ? 'stdin' : oneLine(file)
    const label = several ? `${name}: ` : ''
    let bytes: Uint8Array
    try {
      bytes = file === '-' ? await io.readStdin(limits.maxInputBytes) : await io.readFile(file, limits.maxInputBytes)
    } catch (err) {
      // src/cli.ts destroys stdin on an interrupt, so a read of stdin fails then.
      if (interrupted()) return EXIT_INTERRUPTED
      io.stderr(`error: cannot read ${name}: ${oneLine(messageOf(err))}\n`)
      ioError = true
      continue
    }
    const missed = lookup?.missed ?? 0
    const timer = timeout === undefined ? undefined : (io.timeout?.(timeout) ?? AbortSignal.timeout(timeout))
    const stop = timer === undefined ? signal : signal === undefined ? timer : AbortSignal.any([signal, timer])
    let result: ExtractResult
    try {
      result = await extract(bytes, { ...command.options, limits, ...(stop === undefined ? {} : { signal: stop }) })
    } catch (err) {
      // An abort rejects extract with the signal's reason; anything else is a bug.
      if (interrupted()) return EXIT_INTERRUPTED
      if (timer?.aborted === true) {
        io.stderr(`error: ${label}timed out after ${timeout} ms\n`)
        documentError = true
        continue
      }
      throw err
    }
    if (interrupted()) return EXIT_INTERRUPTED
    // The file needed LibreOffice, which was not found, and has no reader without it.
    const notFound =
      lookup !== undefined &&
      lookup.missed > missed &&
      result.status === 'error' &&
      result.error.code === 'UNSUPPORTED_FORMAT'
    const libreoffice = command.libreoffice !== undefined
    let open = true
    if (format === 'text') {
      const header = several ? `${sections > 0 ? '\n' : ''}==> ${name} <==\n` : ''
      if (result.status !== 'error') sections++
      if (!notFound) open = await printText(result, io, signal, label, header, libreoffice)
    } else {
      open = format === 'json' ? await printJson(result, io, signal) : await printJsonLine(file, result, io, signal)
      // The JSON has no cause (it is not enumerable): a failed conversion still names it on stderr.
      if (!notFound && result.status === 'error' && result.error.code === 'CONVERSION_FAILED' && !interrupted()) {
        if (causeLine(result) !== undefined)
          io.stderr(`error: ${label}CONVERSION_FAILED: ${oneLine(failureMessage(result, libreoffice))}\n`)
      }
    }
    if (interrupted()) return EXIT_INTERRUPTED
    if (notFound) {
      const path = command.libreoffice?.path
      io.stderr(
        path === undefined
          ? `error: ${label}LibreOffice was not found; install it or give its path with --libreoffice=<path>\n`
          : `error: ${label}LibreOffice was not found at ${oneLine(path)}\n`,
      )
      ioError = true
    } else if (result.status === 'error') documentError = true
    else if (result.status === 'partial') partial = true
    // Nothing more can be written once stdout has failed.
    if (!open) break
  }
  if (ioError) return EXIT_IO
  if (documentError) return EXIT_DOCUMENT_ERROR
  return command.strict && partial ? EXIT_PARTIAL : EXIT_OK
}

/** The converter of --libreoffice for a run, and how many of its calls gave null because LibreOffice was not found. */
interface LazyLibreOffice {
  readonly convert: Converter
  readonly missed: number
}

/**
 * The converter of --libreoffice, one for the whole run: LibreOffice is looked up (io.locateLibreOffice with `path`,
 * undefined to look for one) when a file first needs it, once, and every file it converts goes to the one libreOffice
 * converter made then (mode 'fallback'; with --timeout, timeoutMs that value). When it is not found, that call and every
 * later one give null without looking again, and are counted in `missed`, unless the file's signal aborted meanwhile
 * (its extract has rejected, and another file may be read by then). A call for a file read natively (native: true)
 * gives null at once and is not counted: such a file never looks LibreOffice up.
 */
function lazyLibreOffice(io: CliIo, path: string | undefined, timeoutMs: number | undefined): LazyLibreOffice {
  let found: Promise<Converter | undefined> | undefined
  const locate = async (): Promise<Converter | undefined> => {
    const soffice = await io.locateLibreOffice?.(path)
    if (soffice === undefined) return undefined
    return libreOffice({ path: soffice, mode: 'fallback', ...(timeoutMs === undefined ? {} : { timeoutMs }) })
  }
  const lazy = {
    missed: 0,
    convert: async (file: Parameters<Converter>[0]): Promise<Uint8Array | null> => {
      if (file.native === true) return null
      found ??= locate()
      const convert = await found
      if (convert !== undefined) return convert(file)
      // A file given up while LibreOffice was looked up (its timeout) has its result already: the miss is not its, and
      // must not fall on the file read now.
      if (file.signal?.aborted !== true) lazy.missed++
      return null
    },
  }
  return lazy
}

/** The limits of --limits: DEFAULT_LIMITS, EDGE_LIMITS, or each key of DEFAULT_LIMITS Infinity. */
function limitsOf(name: LimitsName): Limits {
  if (name === 'default') return DEFAULT_LIMITS
  if (name === 'edge') return EDGE_LIMITS
  const none = { ...DEFAULT_LIMITS }
  for (const key of Object.keys(none) as (keyof Limits)[]) none[key] = Number.POSITIVE_INFINITY
  return none
}

/**
 * Writes `s` to stdout and, when stdout is backed up, waits until it can take more. False once stdout has failed or
 * `signal` is aborted: the rest of the output is dropped. An abort ends the wait at once, so a reader that stopped
 * reading (`| less`) cannot hold up an interrupt. No listener stays on the signal.
 */
async function write(io: CliIo, s: string, signal?: AbortSignal): Promise<boolean> {
  if (signal?.aborted) return false
  let onAbort = (): void => {}
  const aborted = new Promise<false>((resolve) => {
    onAbort = () => resolve(false)
    signal?.addEventListener('abort', onAbort)
  })
  try {
    return (await Promise.race([io.stdout(s), aborted])) !== false && !signal?.aborted
  } finally {
    signal?.removeEventListener('abort', onAbort)
  }
}

/**
 * The command `argv` asks for, or why it is not a valid command line. The arguments are read from left to right:
 * after `--` each one is a file; before it, one that starts with `-` (but `-` itself) is an option. An invalid argument
 * wins over --help and --version; --help and --version win over a missing file and over --format=json with several.
 */
function parse(argv: readonly string[]): Command | string {
  const files: string[] = []
  let format: OutputFormat = 'text'
  let tableText: TableTextFormat | undefined
  let limits: LimitsName = 'default'
  let timeout: number | undefined
  let strict = false
  let help = false
  let version = false
  let stdin = false
  let options = true
  const include = { notes: true, footnotes: true, headersFooters: true, comments: false, hidden: false }
  let failOnOutputLimit = false
  let libreoffice: { path: string | undefined } | undefined
  for (const arg of argv) {
    if (!options || arg === '-' || !arg.startsWith('-')) {
      if (arg === '-') {
        if (stdin) return '"-" (stdin) can be given only once'
        stdin = true
      }
      files.push(arg)
      continue
    }
    switch (arg) {
      case '--':
        options = false
        break
      case '--json':
        format = 'json'
        break
      case '--strict':
        strict = true
        break
      case '--hidden':
        include.hidden = true
        break
      case '--comments':
        include.comments = true
        break
      case '--no-footnotes':
        include.footnotes = false
        break
      case '--no-notes':
        include.notes = false
        break
      case '--no-headers-footers':
        include.headersFooters = false
        break
      case '--on-output-limit=error':
        failOnOutputLimit = true
        break
      case '--libreoffice':
        libreoffice = { path: undefined }
        break
      case '--help':
      case '-h':
        help = true
        break
      case '--version':
        version = true
        break
      default: {
        // An option that takes a value is written --name=value; without the `=` it is not known.
        const at = arg.indexOf('=')
        const value = arg.slice(at + 1)
        switch (at === -1 ? '' : arg.slice(0, at)) {
          case '--format':
            if (!isOneOf(value, FORMATS)) return `--format accepts text, json or jsonl (got "${value}")`
            format = value
            break
          case '--table-text':
            if (!isOneOf(value, TABLE_TEXTS)) return `--table-text accepts tab, pipe or csv (got "${value}")`
            tableText = value
            break
          case '--limits':
            if (!isOneOf(value, LIMITS)) return `--limits accepts default, edge or none (got "${value}")`
            limits = value
            break
          case '--timeout':
            if (!/^[1-9]\d*$/.test(value) || Number(value) > MAX_TIMEOUT)
              return `--timeout needs a whole number of milliseconds from 1 to ${MAX_TIMEOUT} (got "${value}")`
            timeout = Number(value)
            break
          case '--on-output-limit':
            return `--on-output-limit accepts only "error" (got "${value}")`
          case '--libreoffice':
            if (value === '') return '--libreoffice= needs a path'
            libreoffice = { path: value }
            break
          default:
            return `unknown option ${arg}`
        }
      }
    }
  }
  if (help) return { action: 'help' }
  if (version) return { action: 'version' }
  if (files.length === 0) return 'no file given (use - to read from stdin)'
  if (format === 'json' && files.length > 1) return '--format=json takes one file; use --format=jsonl for several'
  const extractOptions: ExtractOptions = { include }
  if (tableText !== undefined) extractOptions.tableText = tableText
  if (failOnOutputLimit) extractOptions.onOutputLimit = 'error'
  return { action: 'extract', files, format, limits, timeout, strict, options: extractOptions, libreoffice }
}

function isOneOf<T extends string>(value: string, values: readonly T[]): value is T {
  return (values as readonly string[]).includes(value)
}

/**
 * --format=json: exactly what `JSON.stringify(result, null, 2)` gives, and a line break, but written piece by piece,
 * each piece with U+007F to U+009F escaped too (jsonSafe: the same JSON value, and no C1 control reaches a terminal).
 * The JSON is not bounded by the output limits, because every block repeats its path and source: a small deck inside
 * every default limit can give more JSON than an engine can hold in one string. Each piece waits while stdout is backed
 * up, so the memory used stays about one block, not the result. Once stdout has failed or `signal` is aborted, nothing
 * more is serialized, and false is returned.
 */
async function printJson(result: ExtractResult, io: CliIo, signal: AbortSignal | undefined): Promise<boolean> {
  for (const piece of jsonPieces(result)) if (!(await write(io, jsonSafe(piece), signal))) return false
  return true
}

/**
 * --format=jsonl: exactly what `JSON.stringify({ file, result })` gives, and a line break, written piece by piece as
 * printJson writes (U+007F to U+009F escaped too): the head, each top-level field of the result, and each block on its
 * own. False once stdout has failed or `signal` is aborted.
 */
async function printJsonLine(
  file: string,
  result: ExtractResult,
  io: CliIo,
  signal: AbortSignal | undefined,
): Promise<boolean> {
  for (const piece of jsonLinePieces(file, result)) if (!(await write(io, jsonSafe(piece), signal))) return false
  return true
}

/** The JSON line of `file` and its `result` (see printJsonLine), made one piece at a time. */
function* jsonLinePieces(file: string, result: ExtractResult): Generator<string, void, undefined> {
  yield `{"file":${JSON.stringify(file)},"result":{`
  let separator = ''
  for (const [key, value] of Object.entries(result)) {
    if (key === 'blocks' && Array.isArray(value) && value.length > 0) {
      yield `${separator}"blocks":[`
      let itemSeparator = ''
      for (const block of value) {
        yield `${itemSeparator}${JSON.stringify(block)}`
        itemSeparator = ','
      }
      yield ']'
    } else {
      // JSON.stringify leaves out a field whose value has no JSON form, such as undefined.
      const json: string | undefined = JSON.stringify(value)
      if (json === undefined) continue
      yield `${separator}${JSON.stringify(key)}:${json}`
    }
    separator = ','
  }
  yield '}}\n'
}

/** The JSON of `result` (see printJson), made one piece at a time: each top-level field, and each block on its own. */
function* jsonPieces(result: ExtractResult): Generator<string, void, undefined> {
  let separator = '{\n  '
  for (const [key, value] of Object.entries(result)) {
    if (key === 'blocks' && Array.isArray(value) && value.length > 0) {
      yield `${separator}"blocks": [`
      let itemSeparator = '\n    '
      for (const block of value) {
        yield `${itemSeparator}${indent(JSON.stringify(block, null, 2), '    ')}`
        itemSeparator = ',\n    '
      }
      yield '\n  ]'
    } else {
      // JSON.stringify leaves out a field whose value has no JSON form, such as undefined.
      const json: string | undefined = JSON.stringify(value, null, 2)
      if (json === undefined) continue
      yield `${separator}${JSON.stringify(key)}: ${indent(json, '  ')}`
    }
    separator = ',\n  '
  }
  yield separator === '{\n  ' ? '{}\n' : '\n}\n'
}

/**
 * Indents every line of `json` but the first by `pad`, as JSON.stringify indents a nested value. A line break inside a
 * JSON string is escaped, so each one in `json` is a line break of the layout.
 */
function indent(json: string, pad: string): string {
  return json.replaceAll('\n', `\n${pad}`)
}

/**
 * Text mode: `header` and the text on stdout, with control characters but tab and line feed as U+FFFD (terminalSafe:
 * a document cannot drive the terminal); each warning, the hidden-content note or the error on its own stderr
 * line, after `label` (a failed result's warnings follow its error, worded for the command line by failureMessage, and
 * it writes nothing on stdout). The text is a single write, so a failed stdout leaves nothing more to stop; the stderr
 * lines still follow, unless `signal` is aborted. False once stdout has failed or `signal` is aborted.
 */
async function printText(
  result: ExtractResult,
  io: CliIo,
  signal: AbortSignal | undefined,
  label: string,
  header: string,
  libreoffice: boolean,
): Promise<boolean> {
  if (result.status === 'error') {
    io.stderr(`error: ${label}${result.error.code}: ${oneLine(failureMessage(result, libreoffice))}\n`)
    for (const warning of result.warnings) io.stderr(warningLine(warning, label))
    return true
  }
  const open = await write(io, terminalSafe(`${header}${result.text}\n`), signal)
  if (signal?.aborted) return false
  for (const warning of result.warnings) io.stderr(warningLine(warning, label))
  const note = hiddenNote(result.hidden, label)
  if (note !== undefined) io.stderr(note)
  return open
}

/** `text` with every control character but tab and line feed as U+FFFD: what text mode writes to stdout. */
export function terminalSafe(text: string): string {
  // \p{Cc} is U+0000–U+001F and U+007F–U+009F.
  return text.replace(/[^\P{Cc}\t\n]/gu, '\ufffd')
}

/** `json` with U+007F–U+009F written as \u007f…\u009f: what the JSON formats write to stdout. Lossless. */
export function jsonSafe(json: string): string {
  return json.replace(/[\u007f-\u009f]/g, (c) => `\\u${c.charCodeAt(0).toString(16).padStart(4, '0')}`)
}

function warningLine(w: Warning, label: string): string {
  const part = w.part === undefined ? '' : ` ${oneLine(w.part)}`
  return `warning: ${label}${w.code}${part} ${oneLine(w.message)}\n`
}

/**
 * The note on hidden content left out (spec §6, CLI), e.g. `note: 1 hidden slide, 2 hidden shapes skipped; …`, after
 * `label`. When the output was truncated the file was not scanned to its end, so each count is a lower bound:
 * `at least 1 hidden …`.
 */
function hiddenNote(hidden: HiddenSummary, label: string): string | undefined {
  if (!hidden.found || hidden.included) return undefined
  const atLeast = hidden.complete ? '' : 'at least '
  const counts = HIDDEN_NOUNS.filter(([kind]) => hidden[kind] > 0).map(
    ([kind, noun]) => `${atLeast}${hidden[kind]} hidden ${noun}${hidden[kind] === 1 ? '' : 's'}`,
  )
  return `note: ${label}${counts.join(', ')} skipped; use --hidden\n`
}

/** The message of a thrown value; never throws. */
function messageOf(err: unknown): string {
  try {
    return err instanceof Error ? err.message : String(err)
  } catch {
    return 'unknown error'
  }
}
