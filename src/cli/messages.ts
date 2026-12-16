import type { ExtractFailure } from '../api/types'

// The wording of a failed result at the command line: what to do there (convert the file, or use --libreoffice), where
// the PDF recipe is, and which files the command reads. The result's own message speaks to a caller of extract.

/** The formats the command reads, in its messages. */
export const READS = 'DOCX, XLSX, XLSB and PPTX'

/**
 * The formats extract reads only through a converter, and the format each is converted to: the format a message tells
 * the user to convert the file to.
 */
export const NEEDS_CONVERTER: Readonly<Record<string, string>> = Object.freeze({
  doc: 'DOCX',
  rtf: 'DOCX',
  odt: 'DOCX',
  xls: 'XLSX',
  ods: 'XLSX',
  ppt: 'PPTX',
  odp: 'PPTX',
})

/** The most characters of what the converter printed that the cause line ends with. */
const CAUSE_TAIL = 300

/**
 * The message of the error line for a failed result. `libreoffice`: the command was given --libreoffice, so the
 * converter was asked and the result's own message says what happened to a file without a native reader. A file
 * without a native reader is told to be converted first, or the command run again with --libreoffice (LibreOffice is
 * not the first advice, roadmap v2 §8); a PDF file where the recipe is; an unrecognized file what the command reads. A
 * failed conversion adds its cause (causeLine). Any other failure keeps its message.
 */
export function failureMessage(result: ExtractFailure, libreoffice: boolean): string {
  const { code, message } = result.error
  if (code === 'UNSUPPORTED_FORMAT') {
    const format: string = result.format
    const target = Object.hasOwn(NEEDS_CONVERTER, format) ? NEEDS_CONVERTER[format] : undefined
    if (target !== undefined && !libreoffice)
      return `${format.toUpperCase()} files have no native reader. Convert the file to ${target} first, or run the command again with --libreoffice (needs LibreOffice installed).`
    if (format === 'pdf')
      return 'PDF files are not read. Extract their text with a PDF engine; docs/pdf.md in this package shows how to combine one with js-officeparser.'
    if (format === 'unknown' || format === 'zip' || format === 'cfb')
      return `Unrecognized file. This command reads ${READS} files.`
  }
  if (code === 'CONVERSION_FAILED') {
    const cause = causeLine(result)
    if (cause !== undefined) return `${message} Cause: ${cause}`
  }
  return message
}

/**
 * The cause of a failed result on one line: the message of `error.cause` when it is an Error, else its text; undefined
 * when there is none. When the cause has a cause of its own (the end of what LibreOffice printed) that is not blank,
 * its last 300 characters follow in parentheses. Every control character becomes a space.
 */
export function causeLine(result: ExtractFailure): string | undefined {
  const { cause } = result.error
  if (cause === undefined) return undefined
  let line = textOf(cause)
  const inner: unknown = cause instanceof Error ? cause.cause : undefined
  // LibreOffice may have printed nothing (a timeout, say): no empty parentheses then.
  const printed = inner === undefined ? '' : tail(textOf(inner), CAUSE_TAIL)
  if (printed.trim() !== '') line += ` (${printed})`
  return oneLine(line)
}

/**
 * `s` on one line and inert in a terminal: each control character (line breaks, the escape that starts a terminal
 * control sequence) becomes a space. Part names and messages can quote the document, which is untrusted.
 */
export function oneLine(s: string): string {
  return s.replace(/\p{Cc}/gu, ' ')
}

/**
 * The line the command writes to stderr when it fails in a way it does not expect (a bug): `error: ` and the value as
 * String gives it, on one line and inert in a terminal (oneLine), since a message may quote the document. Never throws.
 */
export function crashLine(err: unknown): string {
  let text: string
  try {
    text = String(err)
  } catch {
    text = 'unknown error'
  }
  return `error: ${oneLine(text)}\n`
}

/** The message of an Error, the text of any other value; never throws. */
function textOf(value: unknown): string {
  try {
    return value instanceof Error ? value.message : String(value)
  } catch {
    return 'unknown error'
  }
}

/** The last `max` characters of `s`, never starting with the second half of a surrogate pair. */
function tail(s: string, max: number): string {
  if (s.length <= max) return s
  const c = s.charCodeAt(s.length - max)
  return s.slice(c >= 0xdc00 && c <= 0xdfff ? s.length - max + 1 : s.length - max)
}
