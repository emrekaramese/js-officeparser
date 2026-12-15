import type { ExtractOptions, ExtractResult, HiddenKind, HiddenSummary, Warning } from '../api/types'
import { extract } from '../index'
import { libreOffice } from '../libreoffice'

// The js-officeparser command (spec §6, CLI). It reads the file itself and hands its bytes to the root extract; the
// file name never decides the format. stdout carries only the text or the JSON result, so it can be piped; warnings,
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
  readFile(path: string): Promise<Uint8Array>
  readStdin(): Promise<Uint8Array>
  /** The npm package version (package.json `version`), for --version; not the result's `version` field. */
  readVersion(): Promise<string>
  /** The soffice to run for --libreoffice[=path]; undefined when none is found. Missing means none is ever found. */
  locateLibreOffice?(path: string | undefined): Promise<string | undefined>
}

/**
 * Exit codes (spec §6, CLI): success (ok, partial or empty), a document error, a usage error, a read error (LibreOffice
 * not found included), and an interrupt (base.signal aborted), the code a shell reports for SIGINT. src/cli.ts dies by
 * the signal itself instead, where it can.
 */
const EXIT_OK = 0
const EXIT_DOCUMENT_ERROR = 1
const EXIT_USAGE = 2
const EXIT_IO = 2
const EXIT_INTERRUPTED = 130

const USAGE = `Usage: js-officeparser <file|-> [--json] [--hidden] [--comments] [--no-footnotes] [--no-notes] [--no-headers-footers] [--on-output-limit=error] [--libreoffice[=path]]
       js-officeparser --help | --version

Prints the text of a DOCX, XLSX, XLSB or PPTX file. "-" reads the file from stdin.

  --json                   print the whole result as JSON
  --hidden                 include hidden text, slides and shapes (XLSX, XLSB: sheets, rows, columns)
  --comments               Word documents: include comments
  --no-footnotes           leave out DOCX footnotes and endnotes
  --no-notes               leave out PPTX speaker notes
  --no-headers-footers     leave out DOCX headers and footers and PPTX slide footers
  --on-output-limit=error  fail instead of truncating when an output limit is reached
  --libreoffice[=path]     convert legacy and OpenDocument files with LibreOffice (needs LibreOffice installed; used for files without a native reader and for files the native reader finds corrupt)
  -h, --help               print this help
  --version                print the package version

Exit codes: 0 success, 1 document error, 2 usage or I/O error.
`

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
 * A parsed command line: help, the version, or an extraction (the file, '-' for stdin; the output mode; the options;
 * with --libreoffice, the soffice path given, undefined to look for one).
 */
type Command =
  | { action: 'help' }
  | { action: 'version' }
  | {
      action: 'extract'
      file: string
      json: boolean
      options: ExtractOptions
      libreoffice: { path: string | undefined } | undefined
    }

/**
 * Runs the command for `argv` (the arguments after the script name) and resolves to its exit code. `base.limits` is
 * for tests only (small limits); `base.signal` is given by src/cli.ts, which aborts it on SIGINT, SIGTERM or SIGHUP
 * when --libreoffice is given. Once it is aborted, runCli writes nothing more, stops waiting for a backed-up stdout and
 * resolves to 130. Rejects only on a bug: every document problem is a failed result (exit 1), every usage or read
 * problem exit 2.
 */
export async function runCli(
  argv: string[],
  io: CliIo,
  base?: Pick<ExtractOptions, 'limits' | 'signal'>,
): Promise<number> {
  const interrupted = (): boolean => base?.signal?.aborted === true
  const command = parse(argv)
  if (typeof command === 'string') {
    io.stderr(`error: ${oneLine(command)}\n${USAGE}`)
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
  let bytes: Uint8Array
  try {
    bytes = command.file === '-' ? await io.readStdin() : await io.readFile(command.file)
  } catch (err) {
    // src/cli.ts destroys stdin on an interrupt, so a read of stdin fails then.
    if (interrupted()) return EXIT_INTERRUPTED
    const name = command.file === '-' ? 'stdin' : command.file
    io.stderr(`error: cannot read ${oneLine(name)}: ${oneLine(messageOf(err))}\n`)
    return EXIT_IO
  }
  if (command.libreoffice !== undefined) {
    const { path } = command.libreoffice
    const located = await io.locateLibreOffice?.(path)
    if (interrupted()) return EXIT_INTERRUPTED
    if (located === undefined) {
      io.stderr(
        path === undefined
          ? 'error: LibreOffice was not found; install it or give its path with --libreoffice=<path>\n'
          : `error: LibreOffice was not found at ${oneLine(path)}\n`,
      )
      return EXIT_IO
    }
    command.options.convert = libreOffice({ path: located, mode: 'fallback' })
  }
  let result: ExtractResult
  try {
    result = await extract(bytes, { ...base, ...command.options })
  } catch (err) {
    // An abort rejects extract with signal.reason; anything else is a bug.
    if (interrupted()) return EXIT_INTERRUPTED
    throw err
  }
  if (interrupted()) return EXIT_INTERRUPTED
  const { signal } = base ?? {}
  if (command.json) await printJson(result, io, signal)
  else await printText(result, io, signal)
  if (interrupted()) return EXIT_INTERRUPTED
  return result.status === 'error' ? EXIT_DOCUMENT_ERROR : EXIT_OK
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
 * The command `argv` asks for, or why it is not a valid command line. An invalid argument wins over --help and
 * --version; --help and --version win over a missing file.
 */
function parse(argv: readonly string[]): Command | string {
  let file: string | undefined
  let json = false
  let help = false
  let version = false
  const include = { notes: true, footnotes: true, headersFooters: true, comments: false, hidden: false }
  let failOnOutputLimit = false
  let libreoffice: { path: string | undefined } | undefined
  for (const arg of argv) {
    switch (arg) {
      case '--json':
        json = true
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
      default:
        if (arg.startsWith('--on-output-limit='))
          return `--on-output-limit accepts only "error" (got "${arg.slice('--on-output-limit='.length)}")`
        if (arg.startsWith('--libreoffice=')) {
          const path = arg.slice('--libreoffice='.length)
          if (path === '') return '--libreoffice= needs a path'
          libreoffice = { path }
          break
        }
        if (arg.startsWith('-') && arg !== '-') return `unknown option ${arg}`
        if (file !== undefined) return `unexpected argument ${arg}; give a single file`
        file = arg
    }
  }
  if (help) return { action: 'help' }
  if (version) return { action: 'version' }
  if (file === undefined) return 'no file given (use - to read from stdin)'
  const options: ExtractOptions = { include }
  if (failOnOutputLimit) options.onOutputLimit = 'error'
  return { action: 'extract', file, json, options, libreoffice }
}

/**
 * --json: exactly what `JSON.stringify(result, null, 2)` gives, and a line break, but written piece by piece. The JSON
 * is not bounded by the output limits, because every block repeats its path and source: a small deck inside every
 * default limit can give more JSON than an engine can hold in one string. Each piece waits while stdout is backed up,
 * so the memory used stays about one block, not the result. Once stdout has failed or `signal` is aborted, nothing
 * more is serialized.
 */
async function printJson(result: ExtractResult, io: CliIo, signal: AbortSignal | undefined): Promise<void> {
  for (const piece of jsonPieces(result)) if (!(await write(io, piece, signal))) return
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
 * Text mode: the text on stdout; each warning, the hidden-content note or the error on its own stderr line (a failed
 * result's warnings follow its error). The text is a single write, so a failed stdout leaves nothing more to stop; the
 * stderr lines still follow, unless `signal` is aborted.
 */
async function printText(result: ExtractResult, io: CliIo, signal: AbortSignal | undefined): Promise<void> {
  if (result.status === 'error') {
    io.stderr(`error: ${result.error.code}: ${oneLine(result.error.message)}\n`)
    for (const warning of result.warnings) io.stderr(warningLine(warning))
    return
  }
  await write(io, `${result.text}\n`, signal)
  if (signal?.aborted) return
  for (const warning of result.warnings) io.stderr(warningLine(warning))
  const note = hiddenNote(result.hidden)
  if (note !== undefined) io.stderr(note)
}

function warningLine(w: Warning): string {
  const part = w.part === undefined ? '' : ` ${oneLine(w.part)}`
  return `warning: ${w.code}${part} ${oneLine(w.message)}\n`
}

/**
 * The note on hidden content left out (spec §6, CLI), e.g. `note: 1 hidden slide, 2 hidden shapes skipped; …`. When
 * the output was truncated the file was not scanned to its end, so each count is a lower bound: `at least 1 hidden …`.
 */
function hiddenNote(hidden: HiddenSummary): string | undefined {
  if (!hidden.found || hidden.included) return undefined
  const atLeast = hidden.complete ? '' : 'at least '
  const counts = HIDDEN_NOUNS.filter(([kind]) => hidden[kind] > 0).map(
    ([kind, noun]) => `${atLeast}${hidden[kind]} hidden ${noun}${hidden[kind] === 1 ? '' : 's'}`,
  )
  return `note: ${counts.join(', ')} skipped; use --hidden\n`
}

/**
 * `s` on one line and inert in a terminal: each control character (line breaks, the escape that starts a terminal
 * control sequence) becomes a space. Part names and messages can quote the document, which is untrusted.
 */
function oneLine(s: string): string {
  return s.replace(/\p{Cc}/gu, ' ')
}

/** The message of a thrown value; never throws. */
function messageOf(err: unknown): string {
  try {
    return err instanceof Error ? err.message : String(err)
  } catch {
    return 'unknown error'
  }
}
