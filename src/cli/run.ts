import type { ExtractOptions, ExtractResult, HiddenKind, HiddenSummary, Warning } from '../api/types'
import { extract } from '../index'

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
}

/** Exit codes (spec §6, CLI): success (ok, partial or empty), a document error, a usage error, a read error. */
const EXIT_OK = 0
const EXIT_DOCUMENT_ERROR = 1
const EXIT_USAGE = 2
const EXIT_IO = 2

const USAGE = `Usage: js-officeparser <file|-> [--json] [--hidden] [--comments] [--no-footnotes] [--no-notes] [--no-headers-footers] [--on-output-limit=error]
       js-officeparser --help | --version

Prints the text of a DOCX or PPTX file. "-" reads the file from stdin.
XLSX support is planned for 2.2.0.

  --json                   print the whole result as JSON
  --hidden                 include hidden text, slides and shapes (XLSX: sheets, rows, columns)
  --comments               Word documents: include comments
  --no-footnotes           leave out DOCX footnotes and endnotes
  --no-notes               leave out PPTX speaker notes
  --no-headers-footers     leave out DOCX headers and footers and PPTX slide footers
  --on-output-limit=error  fail instead of truncating when an output limit is reached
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

/** A parsed command line: help, the version, or an extraction (the file, '-' for stdin; the output mode; the options). */
type Command =
  | { action: 'help' }
  | { action: 'version' }
  | { action: 'extract'; file: string; json: boolean; options: ExtractOptions }

/**
 * Runs the command for `argv` (the arguments after the script name) and resolves to its exit code. `base` is for tests
 * only (small limits); the command itself never passes it. Rejects only on a bug: every document problem is a failed
 * result (exit 1), every usage or read problem exit 2.
 */
export async function runCli(argv: string[], io: CliIo, base?: Pick<ExtractOptions, 'limits'>): Promise<number> {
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
    const name = command.file === '-' ? 'stdin' : command.file
    io.stderr(`error: cannot read ${oneLine(name)}: ${oneLine(messageOf(err))}\n`)
    return EXIT_IO
  }
  const result = await extract(bytes, { ...base, ...command.options })
  if (command.json) await printJson(result, io)
  else await printText(result, io)
  return result.status === 'error' ? EXIT_DOCUMENT_ERROR : EXIT_OK
}

/**
 * Writes `s` to stdout and, when stdout is backed up, waits until it can take more. False once stdout has failed: the
 * rest of the output is dropped.
 */
async function write(io: CliIo, s: string): Promise<boolean> {
  return (await io.stdout(s)) !== false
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
  return { action: 'extract', file, json, options }
}

/**
 * --json: exactly what `JSON.stringify(result, null, 2)` gives, and a line break, but written piece by piece. The JSON
 * is not bounded by the output limits, because every block repeats its path and source: a small deck inside every
 * default limit can give more JSON than an engine can hold in one string. Each piece waits while stdout is backed up,
 * so the memory used stays about one block, not the result. Once stdout has failed, nothing more is serialized.
 */
async function printJson(result: ExtractResult, io: CliIo): Promise<void> {
  for (const piece of jsonPieces(result)) if (!(await write(io, piece))) return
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
 * Text mode: the text on stdout; each warning, the hidden-content note or the error on its own stderr line. The text
 * is a single write, so a failed stdout leaves nothing more to stop; the stderr lines still follow.
 */
async function printText(result: ExtractResult, io: CliIo): Promise<void> {
  if (result.status === 'error') {
    io.stderr(`error: ${result.error.code}: ${oneLine(result.error.message)}\n`)
    return
  }
  await write(io, `${result.text}\n`)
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
