import type { ExtractOptions, ExtractResult, Input } from './api/types'
import { opcReader, type Readers, runExtract, runExtractText } from './core/run'
import { readPptx } from './formats/pptx/read'

// The js-officeparser/pptx entry point (spec §6, Alt yollar): extract and extractText for PPTX files only. It shares
// the detection of the root entry point, so any other input is named by its format: a DOCX fails with
// UNSUPPORTED_FORMAT and format 'docx', a PDF with format 'pdf', an encrypted file with ENCRYPTED.

export type {
  Block,
  Cell,
  Conversion,
  Converter,
  ConvertibleFormat,
  DetectedFormat,
  ErrorCode,
  ExtractFailure,
  ExtractOptions,
  ExtractResult,
  ExtractSuccess,
  HeadingBlock,
  HiddenSummary,
  Input,
  InputFormat,
  Limits,
  ListItemBlock,
  Metadata,
  OfficeFormat,
  ParagraphBlock,
  Source,
  TableBlock,
  TableTextFormat,
  Warning,
} from './api/types'

/** The one format this entry point reads. */
const READERS: Readers = { pptx: opcReader(readPptx) }

/**
 * Extracts the text, blocks and metadata of a PPTX file (spec §6). A broken, encrypted, unsupported or oversized
 * document, any other format, and an internal error, resolve to `status: 'error'`; it never rejects for those. A
 * legacy or OpenDocument presentation (PPT, ODP) is read through `options.convert`.
 *
 * It rejects only
 * - with a TypeError for a wrong input or option (a RangeError for a negative or NaN limit);
 * - with the caller's own read error when reading the input fails (a failing stream or Blob);
 * - with `signal.reason` when the signal is aborted.
 */
export function extract(input: Input, options?: ExtractOptions): Promise<ExtractResult> {
  return runExtract(input, options, READERS, 'js-officeparser/pptx')
}

/**
 * Shortcut: the plain text of a successful result (ok, partial or empty); a failed one rejects with an ExtractError.
 * It is lossy: the partial status, the truncation warning and the hidden content summary are dropped. Use extract
 * when completeness matters. Rejects like extract otherwise.
 */
export function extractText(input: Input, options?: ExtractOptions): Promise<string> {
  return runExtractText(input, options, READERS, 'js-officeparser/pptx')
}
