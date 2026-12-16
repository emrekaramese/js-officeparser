import { readFileSync } from 'node:fs'
import type { ExtractFailure } from '../../../src/api/types.ts'
import { causeLine, crashLine, failureMessage, NEEDS_CONVERTER, READS } from '../../../src/cli/messages.ts'
import { EXTRACTOR_VERSION, extract } from '../../../src/index.ts'

function failure(format: string, code: string, message = 'core message', cause?: unknown): ExtractFailure {
  const error = { code, message } as ExtractFailure['error']
  if (cause !== undefined) Object.defineProperty(error, 'cause', { value: cause, enumerable: false })
  return {
    status: 'error',
    format,
    error,
    text: '',
    blocks: [],
    metadata: {},
    warnings: [],
    version: EXTRACTOR_VERSION,
  } as unknown as ExtractFailure
}

it('words a file without a native reader for the command line: convert it, or --libreoffice', () => {
  expect(failureMessage(failure('doc', 'UNSUPPORTED_FORMAT'), false)).toBe(
    'DOC files have no native reader. Convert the file to DOCX first, or run the command again with --libreoffice (needs LibreOffice installed).',
  )
  expect(failureMessage(failure('ods', 'UNSUPPORTED_FORMAT'), false)).toBe(
    'ODS files have no native reader. Convert the file to XLSX first, or run the command again with --libreoffice (needs LibreOffice installed).',
  )
  // With --libreoffice the converter was asked: the result's own message says what happened.
  expect(failureMessage(failure('doc', 'UNSUPPORTED_FORMAT'), true)).toBe('core message')
})
it('names what the command reads for an unrecognized file, and where the PDF recipe is', () => {
  expect(READS).toBe('DOCX, XLSX, XLSB and PPTX')
  for (const format of ['unknown', 'zip', 'cfb'])
    expect(failureMessage(failure(format, 'UNSUPPORTED_FORMAT'), false)).toBe(
      'Unrecognized file. This command reads DOCX, XLSX, XLSB and PPTX files.',
    )
  expect(failureMessage(failure('pdf', 'UNSUPPORTED_FORMAT'), true)).toBe(
    'PDF files are not read. Extract their text with a PDF engine; docs/pdf.md in this package shows how to combine one with js-officeparser.',
  )
})
it('adds the cause of a failed conversion and the end of what the converter printed, on one line', () => {
  const cause = new Error('LibreOffice exited with code 1.', { cause: `${'x'.repeat(5000)}TAIL` })
  const failed = failure('doc', 'CONVERSION_FAILED', 'The converter failed to convert the DOC file.', cause)
  expect(failureMessage(failed, true)).toBe(
    `The converter failed to convert the DOC file. Cause: LibreOffice exited with code 1. (${'x'.repeat(296)}TAIL)`,
  )
  expect(causeLine(failure('doc', 'CONVERSION_FAILED', 'm', 'plain\nreason'))).toBe('plain reason')
  expect(causeLine(failure('doc', 'CONVERSION_FAILED'))).toBeUndefined()
})
it('writes no parentheses when the converter printed nothing', () => {
  for (const printed of ['', ' \n '])
    expect(causeLine(failure('doc', 'CONVERSION_FAILED', 'm', new Error('timed out.', { cause: printed })))).toBe(
      'timed out.',
    )
  // A tail that starts inside a surrogate pair starts after it.
  const pair = new Error('e', { cause: `😀${'x'.repeat(299)}` })
  expect(causeLine(failure('doc', 'CONVERSION_FAILED', 'm', pair))).toBe(`e (${'x'.repeat(299)})`)
})
it('keeps the message of every other failure', () => {
  for (const [format, code] of [
    ['docx', 'CORRUPT'],
    ['xlsx', 'ENCRYPTED'],
    ['pptx', 'LIMIT_EXCEEDED'],
    ['docx', 'INTERNAL'],
    ['pptx', 'UNSUPPORTED_FORMAT'],
  ])
    expect(failureMessage(failure(format as string, code as string), false)).toBe('core message')
})
it('lists as needing a converter exactly the files extract does not read without one', async () => {
  const samples: Record<string, string> = {
    doc: 'legacy-word.doc',
    rtf: 'legacy-word.rtf',
    odt: 'legacy-word.odt',
    xls: 'legacy-calc.xls',
    ods: 'legacy-calc.ods',
    ppt: 'legacy-impress.ppt',
    odp: 'legacy-impress.odp',
  }
  expect(NEEDS_CONVERTER).toEqual({
    doc: 'DOCX',
    rtf: 'DOCX',
    odt: 'DOCX',
    xls: 'XLSX',
    ods: 'XLSX',
    ppt: 'PPTX',
    odp: 'PPTX',
  })
  for (const [format, file] of Object.entries(samples)) {
    const r = await extract(readFileSync(new URL(`../../fixtures/real/${file}`, import.meta.url)))
    expect([r.status, r.format, r.status === 'error' && r.error.code], format).toEqual([
      'error',
      format,
      'UNSUPPORTED_FORMAT',
    ])
  }
})
it('crashLine writes an error the command did not expect on one line, inert in a terminal, and never throws', () => {
  // Only a bug reaches the line src/cli.ts writes when runCli rejects; its message may still quote the document.
  const ESC = String.fromCharCode(0x1b)
  expect(crashLine(new TypeError(`bad ${ESC}[31mred${ESC}[0m\r\nnext`))).toBe(
    'error: TypeError: bad  [31mred [0m  next\n',
  )
  expect(crashLine('plain')).toBe('error: plain\n')
  const hostile = {
    toString(): string {
      throw new Error('no text')
    },
  }
  expect(crashLine(hostile)).toBe('error: unknown error\n')
})
