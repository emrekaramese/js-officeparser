import { DocError, InputReadError } from './api/errors'
import { assertInput, resolveOptions } from './api/options'
import type { DetectedFormat, ExtractOptions, ExtractResult, Input, Limits } from './api/types'
import { createCtx } from './core/context'
import { opcReader, type Readers, runExtract, runExtractText } from './core/run'
import { readDocx } from './formats/docx/read'
import { readPptx } from './formats/pptx/read'
import { xlsbReader } from './formats/xlsb/read'
import { readXlsx } from './formats/xlsx/read'
import { toSource } from './io/source'
import { detect } from './sniff/detect'
import { type MagicKind, readMagic } from './sniff/magic'

export { ExtractError } from './api/errors'
export { DEFAULT_LIMITS, EDGE_LIMITS } from './api/limits'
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
export { EXTRACTOR_VERSION } from './api/version'

/** The formats the root entry point reads. */
const READERS: Readers = {
  docx: opcReader(readDocx),
  xlsx: opcReader(readXlsx),
  pptx: opcReader(readPptx),
  xlsb: xlsbReader,
}

/**
 * Extracts the text, blocks and metadata of a DOCX, XLSX, XLSB or PPTX file (spec §6). A broken, encrypted, unsupported or
 * oversized document, and an internal error, resolve to `status: 'error'`; it never rejects for those. This entry
 * point reads DOCX, XLSX, XLSB and PPTX natively; a legacy or OpenDocument file (DOC, RTF, ODT, XLS, ODS, PPT, ODP) is
 * read through `options.convert`.
 *
 * It rejects only
 * - with a TypeError for a wrong input or option (a RangeError for a negative or NaN limit);
 * - with the caller's own read error when reading the input fails (a failing stream or Blob);
 * - with `signal.reason` when the signal is aborted.
 */
export function extract(input: Input, options?: ExtractOptions): Promise<ExtractResult> {
  return runExtract(input, options, READERS, 'js-officeparser')
}

/**
 * Shortcut: the plain text of a successful result (ok, partial or empty); a failed one rejects with an ExtractError.
 * It is lossy: the partial status, the truncation warning and the hidden content summary are dropped. Use extract
 * when completeness matters. Rejects like extract otherwise.
 */
export function extractText(input: Input, options?: ExtractOptions): Promise<string> {
  return runExtractText(input, options, READERS, 'js-officeparser')
}

/**
 * Recognises the format of a file from its content (spec §8.5); the file name plays no part. In a ZIP archive it
 * reads the central directory, `[Content_Types].xml`, the package relationships (`_rels/.rels`) and, when needed,
 * the ODF `mimetype` entry, under the ZIP and XML security limits. It does not check whether the file is
 * password-protected.
 *
 * It rejects only
 * - with a TypeError for a wrong input or option (a RangeError for a negative or NaN limit);
 * - with the caller's own read error when reading the input fails (a failing stream or Blob);
 * - with `signal.reason` when the signal is aborted;
 * - with an Error whose message is that of the UNSUPPORTED_RUNTIME error, when the runtime lacks what reading the
 *   file needs: DecompressionStream('deflate-raw') for a compressed part when no inflateRaw is given, or a UTF-16
 *   TextDecoder for a part in UTF-16;
 * - with an unexpected internal error, rethrown as it is: a bug of this library.
 *
 * Every document problem resolves to a format instead: for a broken file or one over a limit the result is what its
 * first bytes say ('zip', 'cfb' or 'unknown'), and 'unknown' for an input larger than `maxInputBytes`.
 */
export async function detectFormat(
  input: Input,
  options?: { signal?: AbortSignal; limits?: Partial<Limits>; inflateRaw?: ExtractOptions['inflateRaw'] },
): Promise<DetectedFormat> {
  assertInput(input)
  const opts = resolveOptions(detectOptions(options))
  const ctx = createCtx(opts)
  // An aborted signal rejects before the input is touched.
  ctx.scheduler.check()
  let fallback: MagicKind = 'unknown'
  try {
    const source = await toSource(input, opts.limits.maxInputBytes, opts.signal)
    fallback = await readMagic(source)
    return (await detect(source, ctx, false)).format
  } catch (err) {
    // After an abort, whatever failed reports the abort.
    if (opts.signal?.aborted) throw opts.signal.reason
    if (err instanceof InputReadError) throw err.original
    // The runtime, not the document, cannot read the file: no format can be named.
    if (err instanceof DocError && err.code === 'UNSUPPORTED_RUNTIME') throw new Error(err.message)
    if (err instanceof DocError) return fallback
    // Not a document problem: a bug, reported as such.
    throw err
  }
}

/**
 * The options detectFormat uses, `signal`, `limits` and `inflateRaw`, for resolveOptions to check with the rules of
 * extract. Other keys are left out, so the options of an extract call can be passed as they are. Only own properties
 * are read, so a polluted prototype cannot inject options; anything but an object is passed on for resolveOptions to
 * reject.
 */
function detectOptions(options: unknown): unknown {
  if (typeof options !== 'object' || options === null || Array.isArray(options)) return options
  const own = (key: string): unknown =>
    Object.hasOwn(options, key) ? (options as Record<string, unknown>)[key] : undefined
  return { signal: own('signal'), limits: own('limits'), inflateRaw: own('inflateRaw') }
}
