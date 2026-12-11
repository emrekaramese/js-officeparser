import type { ExtractOptions, ExtractResult, HiddenKind, HiddenSummary, Warning } from '../api/types'
import { extract } from '../index'

// The js-officeparser command (spec §6, CLI). It reads the file itself and hands its bytes to the root extract; the
// file name never decides the format. stdout carries only the text or the JSON result, so it can be piped; warnings,
// the hidden-content note and errors go to stderr.

/** What the command reads and writes; src/cli.ts gives the Node streams and files, tests give fakes. */
export interface CliIo {
  stdout(s: string): void
  stderr(s: string): void
  readFile(path: string): Promise<Uint8Array>
  readStdin(): Promise<Uint8Array>
}

/** Exit codes (spec §6, CLI): success (ok, partial or empty), a document error, a usage error, a read error. */
const EXIT_OK = 0
const EXIT_DOCUMENT_ERROR = 1
const EXIT_USAGE = 2
const EXIT_IO = 2

const USAGE = `Usage: js-officeparser <file|-> [--json] [--hidden] [--comments] [--no-notes] [--no-headers-footers] [--on-output-limit=error]

Prints the text of a DOCX, XLSX or PPTX file. "-" reads the file from stdin.

  --json                   print the whole result as JSON
  --hidden                 include hidden slides, sheets, rows, columns, shapes and text
  --comments               include DOCX comments
  --no-notes               leave out PPTX speaker notes
  --no-headers-footers     leave out DOCX headers and footers and PPTX slide footers
  --on-output-limit=error  fail instead of truncating when an output limit is reached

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

/** A parsed command line: the file ('-' for stdin), the output mode and the extract options. */
interface Command {
  file: string
  json: boolean
  options: ExtractOptions
}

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
  let bytes: Uint8Array
  try {
    bytes = command.file === '-' ? await io.readStdin() : await io.readFile(command.file)
  } catch (err) {
    const name = command.file === '-' ? 'stdin' : command.file
    io.stderr(`error: cannot read ${oneLine(name)}: ${oneLine(messageOf(err))}\n`)
    return EXIT_IO
  }
  const result = await extract(bytes, { ...base, ...command.options })
  if (command.json) io.stdout(`${JSON.stringify(result, null, 2)}\n`)
  else printText(result, io)
  return result.status === 'error' ? EXIT_DOCUMENT_ERROR : EXIT_OK
}

/** The command `argv` asks for, or why it is not a valid command line. */
function parse(argv: readonly string[]): Command | string {
  let file: string | undefined
  let json = false
  const include = { notes: true, headersFooters: true, comments: false, hidden: false }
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
      case '--no-notes':
        include.notes = false
        break
      case '--no-headers-footers':
        include.headersFooters = false
        break
      case '--on-output-limit=error':
        failOnOutputLimit = true
        break
      default:
        if (arg.startsWith('-') && arg !== '-') return `unknown option ${arg}`
        if (file !== undefined) return `unexpected argument ${arg}; give a single file`
        file = arg
    }
  }
  if (file === undefined) return 'no file given (use - to read from stdin)'
  const options: ExtractOptions = { include }
  if (failOnOutputLimit) options.onOutputLimit = 'error'
  return { file, json, options }
}

/** Text mode: the text on stdout; each warning, the hidden-content note or the error on its own stderr line. */
function printText(result: ExtractResult, io: CliIo): void {
  if (result.status === 'error') {
    io.stderr(`error: ${result.error.code}: ${oneLine(result.error.message)}\n`)
    return
  }
  io.stdout(`${result.text}\n`)
  for (const warning of result.warnings) io.stderr(warningLine(warning))
  const note = hiddenNote(result.hidden)
  if (note !== undefined) io.stderr(note)
}

function warningLine(w: Warning): string {
  const part = w.part === undefined ? '' : ` ${oneLine(w.part)}`
  return `warning: ${w.code}${part} ${oneLine(w.message)}\n`
}

/** The note on hidden content left out (spec §6, CLI), e.g. `note: 1 hidden slide, 2 hidden shapes skipped; …`. */
function hiddenNote(hidden: HiddenSummary): string | undefined {
  if (!hidden.found || hidden.included) return undefined
  const counts = HIDDEN_NOUNS.filter(([kind]) => hidden[kind] > 0).map(
    ([kind, noun]) => `${hidden[kind]} hidden ${noun}${hidden[kind] === 1 ? '' : 's'}`,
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
