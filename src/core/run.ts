import { DocError, ExtractError, InputReadError } from '../api/errors'
import { assertInput, isDetached, isUint8Array, resolveOptions, typeName } from '../api/options'
import type {
  Conversion,
  Converter,
  ConvertibleFormat,
  DetectedFormat,
  ExtractFailure,
  ExtractResult,
  ExtractSuccess,
  InputFormat,
  Metadata,
  OfficeFormat,
} from '../api/types'
import { EXTRACTOR_VERSION } from '../api/version'
import { type ByteSource, toSource } from '../io/source'
import { readMetadata } from '../opc/core-props'
import type { OpcPackage } from '../opc/package'
import { type Detection, detect } from '../sniff/detect'
import { clip } from '../xml/tokenizer'
import { type Ctx, createCtx } from './context'
import { ResultBuilder, StopReading } from './result'
import { tidy } from './strings'

// One extract call (spec §5.1, §6, §6.1): input → detection → reader or converter → result, with every error mapped
// by the throwing rule of spec §6.

/** Reads the document whose main part is `mainPart` into `out`. May throw StopReading once the output is full. */
export type FormatReader = (pkg: OpcPackage, mainPart: string, out: ResultBuilder) => Promise<void>

/** What a reader gets: the input's bytes, its detection and the call's context. */
export interface ReadInput {
  readonly source: ByteSource
  readonly detection: Detection
  readonly ctx: Ctx
}

/** Reads one kind of file: its metadata first, then its content (spec §5.1). */
export interface DocumentReader {
  metadata(input: ReadInput): Promise<Metadata>
  /** May throw StopReading once the output is full. */
  content(input: ReadInput, out: ResultBuilder): Promise<void>
}

/** The readers an entry point bundles; a format without one is not read by that entry point. */
export type Readers = Readonly<Partial<Record<OfficeFormat | ConvertibleFormat, DocumentReader>>>

/** Wraps a reader of an OPC package: the core properties are the metadata, the content starts at the main part. */
export function opcReader(read: FormatReader): DocumentReader {
  const need = (input: ReadInput): { pkg: OpcPackage; mainPart: string } => {
    const { pkg, mainPart } = input.detection
    if (pkg === undefined || mainPart === undefined)
      throw new Error(`The ${input.detection.format} detection has no package`)
    return { pkg, mainPart }
  }
  return {
    async metadata(input) {
      return readMetadata(need(input).pkg)
    },
    async content(input, out) {
      const { pkg, mainPart } = need(input)
      await read(pkg, mainPart, out)
    },
  }
}

/** The package entry point a call came through; it words the UNSUPPORTED_FORMAT messages. */
export type EntryName = 'js-officeparser' | 'js-officeparser/pptx' | 'js-officeparser/docx' | 'js-officeparser/xlsx'

/** The format a converter turns each convertible format into (spec §6.1). */
export const NATURAL_TARGET: Readonly<Record<ConvertibleFormat, OfficeFormat>> = Object.freeze({
  doc: 'docx',
  rtf: 'docx',
  odt: 'docx',
  xls: 'xlsx',
  xlsb: 'xlsx',
  ods: 'xlsx',
  ppt: 'pptx',
  odp: 'pptx',
})

const ROOT: EntryName = 'js-officeparser'

/**
 * The convertible formats the root entry point reads natively: the messages of a subpath entry point send their files
 * there. Each format plan adds its own.
 */
export const ROOT_NATIVE: ReadonlySet<ConvertibleFormat> = new Set<ConvertibleFormat>(['xlsb'])

/** Every format an entry point may read natively, in the order the PDF message lists them: the OOXML formats first. */
const NATIVE_ORDER: readonly (OfficeFormat | ConvertibleFormat)[] = [
  'docx',
  'xlsx',
  'pptx',
  ...(Object.keys(NATURAL_TARGET) as ConvertibleFormat[]),
]

/** The message for a convertible file whose natural target the entry point cannot read (roadmap §5.2, case b). */
export function targetUnreadableMessage(from: ConvertibleFormat, entry: EntryName): string {
  const to = NATURAL_TARGET[from]
  const native = entry !== ROOT && ROOT_NATIVE.has(from) ? ' The js-officeparser entry point reads them natively.' : ''
  return `${upper(from)} files are converted to ${upper(to)}, which this entry point cannot read.${native}`
}

const INTERNAL_MESSAGE =
  'Internal error in js-officeparser; please report it at https://github.com/emrekaramese/js-officeparser/issues: '

type FailureError = ExtractFailure['error']

/** The most characters of a part name a failed result shows, as a PART_SKIPPED warning does (MAX_PART in result.ts). */
const MAX_PART_CHARS = 1024

/**
 * Extracts the text of `input` (spec §6). Rejects only with a TypeError or RangeError for a wrong input or option,
 * with the caller's own error when reading the input fails, and with `signal.reason` once the signal is aborted;
 * every other problem, a bug included, resolves to a failed result.
 */
export async function runExtract(
  input: unknown,
  options: unknown,
  readers: Readers,
  entry: EntryName,
): Promise<ExtractResult> {
  assertInput(input)
  const opts = resolveOptions(options)
  const ctx = createCtx(opts)
  // An aborted signal rejects before the input is touched.
  ctx.scheduler.check()
  const run = new Run(ctx, readers, entry)
  try {
    const source = await toSource(input, opts.limits.maxInputBytes, opts.signal)
    return await run.read(source)
  } catch (err) {
    // After an abort, whatever failed reports the abort: the converter's own AbortError, a stream error, ….
    if (opts.signal?.aborted) throw opts.signal.reason
    // A transport problem, not a document problem: the caller gets its own error back.
    if (err instanceof InputReadError) throw err.original
    return run.failed(err)
  }
}

/** runExtract for extractText: the text of a successful result; a failed result rejects with an ExtractError. */
export async function runExtractText(
  input: unknown,
  options: unknown,
  readers: Readers,
  entry: EntryName,
): Promise<string> {
  const result = await runExtract(input, options, readers, entry)
  if (result.status === 'error') throw new ExtractError(result)
  return result.text
}

/** The converter of a call and the reader of the file it returns (`to`, the natural target). */
interface ConverterPath {
  readonly convert: Converter
  readonly target: DocumentReader
  readonly to: OfficeFormat
}

/**
 * Why a call of the converter gave no result: the CONVERSION_SKIPPED message, and the failed result of the rule without
 * a native reader (undefined for a null).
 */
interface NoFile {
  readonly reason: string
  readonly failure: ExtractFailure | undefined
}

/** The state of one call that its failed result depends on. */
class Run {
  readonly #ctx: Ctx
  readonly #readers: Readers
  readonly #entry: EntryName
  /** The format detected last: the input's, then the converted file's. Undefined before the first detection. */
  #format: DetectedFormat | undefined = undefined
  /** The input's own kind, from the first detection; the converted file's detection does not change it. */
  #inputFormat: InputFormat | undefined = undefined
  /**
   * Set once the converter returned something other than null, or threw; every later result carries it (spec §6.1),
   * unless the native reader reads the file after all (#converterFirst clears it).
   */
  #conversion: Conversion | undefined = undefined

  constructor(ctx: Ctx, readers: Readers, entry: EntryName) {
    this.#ctx = ctx
    this.#readers = readers
    this.#entry = entry
  }

  /** Detects the input and reads it, converts it, or tells why it cannot. */
  async read(source: ByteSource): Promise<ExtractResult> {
    const detection = await detect(source, this.#ctx, true)
    const { format } = detection
    this.#format = format
    this.#inputFormat = detection.inputFormat
    // An encrypted file never goes to the converter (spec §6.1).
    if (detection.encrypted) return this.#fail(format, 'ENCRYPTED', 'The document is password-protected.')
    if (isOffice(format)) {
      const reader = this.#readers[format]
      if (reader === undefined) return this.#fail(format, 'UNSUPPORTED_FORMAT', this.#unreadable(format))
      return this.#readWith(reader, source, detection, format, this.#ctx)
    }
    if (isConvertible(format)) return this.#convert(source, detection, format)
    if (format === 'pdf')
      return this.#fail(
        format,
        'UNSUPPORTED_FORMAT',
        `PDF is not supported. ${this.#entry} reads ${listOf(NATIVE_ORDER.filter((f) => this.#readers[f] !== undefined).map(upper))} files.`,
      )
    return this.#fail(format, 'UNSUPPORTED_FORMAT', 'Unrecognized file format.')
  }

  /**
   * The failed result `err` becomes: a DocError keeps its code, message, part and limit (never its cause) and names
   * its own format, else the format detected last; anything else is a bug (or a failing inflateRaw hook) and becomes
   * INTERNAL with `err` as its hidden cause. The message has no control characters and at most 1,024 characters (see
   * tidy), and the part at most 1,024, as a warning's: both may carry names taken from the archive.
   */
  failed(err: unknown): ExtractFailure {
    if (err instanceof DocError) {
      const error: FailureError = { code: err.code, message: tidy(err.message) }
      if (err.part !== undefined) error.part = clip(err.part, MAX_PART_CHARS)
      if (err.limit !== undefined) error.limit = err.limit
      return this.#result(err.format ?? this.#format ?? 'unknown', error)
    }
    return this.#result(
      this.#format ?? 'unknown',
      withCause({ code: 'INTERNAL', message: tidy(INTERNAL_MESSAGE + messageOf(err)) }, err),
    )
  }

  /**
   * Reads a file with `reader`: metadata first, then the content. `before`, when given, is called with the builder
   * before the content is read, so that what it adds comes first.
   */
  async #readWith(
    reader: DocumentReader,
    source: ByteSource,
    detection: Detection,
    format: OfficeFormat,
    ctx: Ctx,
    before?: (out: ResultBuilder) => void,
  ): Promise<ExtractSuccess> {
    const input: ReadInput = { source, detection, ctx }
    // Metadata is read before the content: once the output stops (spec §9) no part is read.
    const metadata = await reader.metadata(input)
    const out = new ResultBuilder(format, ctx.opts)
    if (before !== undefined) before(out)
    try {
      await reader.content(input, out)
    } catch (err) {
      ctx.scheduler.check()
      // The output budget is full: a normal end.
      if (!(err instanceof StopReading)) throw err
    }
    // Every part read so far, those read to detect the file included, used this context.
    for (const n of ctx.decoding.notes) out.warnEncoding(n.part, n.encoding, n.replaced)
    return out.handOver(metadata, this.#conversion, this.#inputFormat)
  }

  /**
   * Reads a convertible file by the converter rule v2 (roadmap v2 §6.1). With T the natural target, N the native reader
   * of the file's own format and C the converter (given, and the entry point reads T): N reads the file, and C is
   * called once only when that fails as corrupt; with `convertFirst`, C goes first and N reads the file when C gives
   * none; without N, C converts the file; without either the file is unsupported.
   */
  async #convert(source: ByteSource, detection: Detection, from: ConvertibleFormat): Promise<ExtractResult> {
    const to = NATURAL_TARGET[from]
    // A file of an old version of its format is never read natively (set from Plan 6 on).
    const native = detection.oldVersion === undefined ? this.#readers[from] : undefined
    // Read into a local: the hook is called as a plain function, never as a method of the options.
    const convert = this.#ctx.opts.convert
    const target = this.#readers[to]
    const converter: ConverterPath | undefined =
      convert !== undefined && target !== undefined ? { convert, target, to } : undefined
    if (native === undefined) {
      if (converter !== undefined) return this.#converterOnly(converter, source, from)
      // The entry point cannot read the target, or there is neither a converter nor a native reader.
      if (target === undefined)
        return this.#fail(from, 'UNSUPPORTED_FORMAT', targetUnreadableMessage(from, this.#entry))
      // A subpath entry point whose format the root reads natively already says so (case a3).
      if (this.#entry !== ROOT && ROOT_NATIVE.has(from))
        return this.#fail(
          from,
          'UNSUPPORTED_FORMAT',
          `This entry point (${this.#entry}) reads ${upper(from)} files only through options.convert; the js-officeparser entry point reads them natively.`,
        )
      return this.#fail(
        from,
        'UNSUPPORTED_FORMAT',
        `This is a legacy or OpenDocument file (${upper(from)}). Pass options.convert to read it, for example with the LibreOffice converter from js-officeparser/libreoffice.`,
      )
    }
    if (converter !== undefined && this.#ctx.opts.convertFirst)
      return this.#converterFirst(native, converter, source, detection, from)
    return this.#nativeFirst(native, converter, source, detection, from)
  }

  /**
   * Rows 2, 2a and 2b: the native reader reads the file, and its result has no conversion field. Only when it fails as
   * corrupt is the converter called, once: the file it returns makes a partial result that says so; without one the
   * native failure stays the result, with a CONVERSION_SKIPPED warning.
   */
  async #nativeFirst(
    native: DocumentReader,
    converter: ConverterPath | undefined,
    source: ByteSource,
    detection: Detection,
    from: ConvertibleFormat,
  ): Promise<ExtractResult> {
    try {
      return await this.#readWith(native, source, detection, NATURAL_TARGET[from], this.#ctx)
    } catch (err) {
      this.#ctx.scheduler.check()
      if (!(err instanceof DocError) || err.code !== 'CORRUPT' || converter === undefined) throw err
      // Built before the converter runs: its format and inputFormat are the input's, and it has no conversion field.
      const failure = this.failed(err)
      const got = await this.#viaConverter(converter, source, from, false, false, (out) =>
        out.nativeReadFailed(err.part, err.message),
      )
      if (!('reason' in got)) return got
      failure.warnings.push({ code: 'CONVERSION_SKIPPED', message: got.reason })
      return failure
    }
  }

  /**
   * Row 3 (`convertFirst`): the converter goes first, with a copy of the bytes. When it gives no file that can be read,
   * the native reader reads the file and the result has a CONVERSION_SKIPPED warning; a failure of the native reader
   * keeps that warning too.
   */
  async #converterFirst(
    native: DocumentReader,
    converter: ConverterPath,
    source: ByteSource,
    detection: Detection,
    from: ConvertibleFormat,
  ): Promise<ExtractResult> {
    const got = await this.#viaConverter(converter, source, from, true, true)
    if (!('reason' in got)) return got
    // The result is the native reader's: the input's format, no conversion field.
    this.#conversion = undefined
    this.#format = from
    const reason = got.reason
    try {
      return await this.#readWith(native, source, detection, converter.to, this.#ctx, (out) =>
        out.warnConversionSkipped(reason),
      )
    } catch (err) {
      this.#ctx.scheduler.check()
      // A transport problem is not a document problem: runExtract gives the caller its own error back.
      if (err instanceof InputReadError) throw err
      const failure = this.failed(err)
      failure.warnings.push({ code: 'CONVERSION_SKIPPED', message: reason })
      return failure
    }
  }

  /**
   * Row 4: without a native reader the converter decides, as it always has. A null gives UNSUPPORTED_FORMAT with a
   * CONVERSION_SKIPPED warning; every other failure stays as it was: the converter's CONVERSION_FAILED, or the error
   * of the file it returned, with the conversion field and no warning.
   */
  async #converterOnly(converter: ConverterPath, source: ByteSource, from: ConvertibleFormat): Promise<ExtractResult> {
    const got = await this.#viaConverter(converter, source, from, false, false)
    if (!('reason' in got)) return got
    if (got.failure !== undefined) return got.failure
    const result = this.#fail(from, 'UNSUPPORTED_FORMAT', `The converter could not convert the ${upper(from)} file.`)
    result.warnings.push({ code: 'CONVERSION_SKIPPED', message: got.reason })
    return result
  }

  /**
   * Hands the whole file to the converter, once, and reads what it returns with the target reader, in a fresh context
   * (byte and held budgets of its own). `copy` gives the converter a copy of the bytes, so the native reader can still
   * read them; `before` reaches #readWith. A call that gives no file that can be read is a NoFile: why, and the failed
   * result it makes without a native reader.
   */
  async #viaConverter(
    converter: ConverterPath,
    source: ByteSource,
    from: ConvertibleFormat,
    native: boolean,
    copy: boolean,
    before?: (out: ResultBuilder) => void,
  ): Promise<ExtractSuccess | NoFile> {
    const { opts, limits, scheduler } = this.#ctx
    const { convert, target, to } = converter
    // `file.bytes` is never read again: the converter may clear or transfer it.
    const bytes = await source.read(0, source.size)
    const file: Parameters<Converter>[0] = {
      bytes: copy ? bytes.slice() : bytes,
      from,
      to,
      maxBytes: limits.maxInputBytes,
    }
    if (opts.signal !== undefined) file.signal = opts.signal
    file.native = native
    // An abort while the input was read never starts the converter.
    scheduler.check()
    let output: unknown
    try {
      output = await raceAbort(convert(file), opts.signal)
    } catch (err) {
      // After an abort, the converter's failure (its own AbortError, say) reports the abort.
      scheduler.check()
      this.#conversion = { from, to }
      const message = `The converter failed to convert the ${upper(from)} file.`
      return {
        reason: `The converter failed: ${tidy(messageOf(err), 200)}`,
        failure: this.#result(from, withCause({ code: 'CONVERSION_FAILED', message }, err)),
      }
    }
    // An abort while the converter ran rejects, whatever it returned.
    scheduler.check()
    if (output === null) return { reason: 'The converter returned no file.', failure: undefined }
    this.#conversion = { from, to }
    if (!isUint8Array(output)) {
      const message = 'The converter returned neither a file nor null.'
      const cause = new TypeError(`The converter must return a Uint8Array or null, got ${typeName(output)}`)
      return { reason: message, failure: this.#result(from, withCause({ code: 'CONVERSION_FAILED', message }, cause)) }
    }
    if (isDetached(output.buffer)) {
      const message = 'The converter returned a detached buffer.'
      const cause = new TypeError('The converter returned a Uint8Array whose buffer was transferred')
      return { reason: message, failure: this.#result(from, withCause({ code: 'CONVERSION_FAILED', message }, cause)) }
    }
    try {
      // The converted file is untrusted input: the same limits, detection and part policy, with fresh budgets.
      const ctx = createCtx(opts)
      const converted = await toSource(output, limits.maxInputBytes, opts.signal)
      const detection = await detect(converted, ctx, true)
      this.#format = detection.format
      if (detection.format !== to) {
        const message = `The converter returned a file that is not ${upper(to)} (detected format: '${detection.format}').`
        return { reason: message, failure: this.#fail(from, 'CONVERSION_FAILED', message) }
      }
      return await this.#readWith(target, converted, detection, to, ctx, before)
    } catch (err) {
      // An abort while the converted file was read rejects.
      scheduler.check()
      const failure = this.failed(err)
      return {
        reason: `The converted file could not be read (${failure.error.code}: ${tidy(failure.error.message, 200)}).`,
        failure,
      }
    }
  }

  /** Why this entry point does not read a `format` file. */
  #unreadable(format: OfficeFormat): string {
    if (this.#entry !== ROOT)
      return `This entry point (${this.#entry}) reads only ${upper(entryFormat(this.#entry))} files; the input is ${upper(format)}.`
    return `This entry point cannot read ${upper(format)} files.`
  }

  #fail(format: DetectedFormat, code: FailureError['code'], message: string): ExtractFailure {
    return this.#result(format, { code, message })
  }

  #result(format: DetectedFormat, error: FailureError): ExtractFailure {
    const result: ExtractFailure = {
      status: 'error',
      format,
      ...(this.#inputFormat === undefined ? {} : { inputFormat: this.#inputFormat }),
      error,
      text: '',
      blocks: [],
      metadata: {},
      warnings: [],
      version: EXTRACTOR_VERSION,
    }
    if (this.#conversion !== undefined) result.conversion = this.#conversion
    return result
  }
}

/**
 * Settles with `value`, or rejects with `signal.reason` the moment the signal aborts, whichever comes first. A value
 * that loses the race is abandoned, and its later rejection is swallowed so it cannot go unhandled.
 */
function raceAbort<T>(value: PromiseLike<T> | T, signal: AbortSignal | undefined): Promise<T> {
  const work = Promise.resolve(value)
  if (signal === undefined) return work
  return new Promise<T>((resolve, reject) => {
    const onAbort = (): void => reject(signal.reason)
    if (signal.aborted) {
      work.catch(() => {})
      return onAbort()
    }
    signal.addEventListener('abort', onAbort, { once: true })
    work.then(
      (v) => {
        signal.removeEventListener('abort', onAbort)
        resolve(v)
      },
      (e: unknown) => {
        signal.removeEventListener('abort', onAbort)
        reject(e)
      },
    )
  })
}

const isOffice = (format: DetectedFormat): format is OfficeFormat =>
  format === 'docx' || format === 'xlsx' || format === 'pptx'

const isConvertible = (format: DetectedFormat): format is ConvertibleFormat => Object.hasOwn(NATURAL_TARGET, format)

const upper = (format: string): string => format.toUpperCase()

/** An English list: 'PPTX', 'XLSX and PPTX', 'DOCX, XLSX and PPTX'. */
const listOf = (items: readonly string[]): string =>
  items.length < 2 ? items.join('') : `${items.slice(0, -1).join(', ')} and ${items[items.length - 1]}`

/** The one format a subpath entry point reads: the last segment of its name. */
const entryFormat = (entry: EntryName): string => entry.slice(entry.lastIndexOf('/') + 1)

/** Adds `cause` to `error` as a non-enumerable property, so it stays out of JSON and logs (spec §7). */
function withCause(error: FailureError, cause: unknown): FailureError {
  Object.defineProperty(error, 'cause', { value: cause, writable: true, configurable: true, enumerable: false })
  return error
}

/** The message of a thrown value, for the INTERNAL message; never throws. */
function messageOf(err: unknown): string {
  try {
    if (typeof err === 'object' && err !== null && 'message' in err && typeof err.message === 'string')
      return err.message
    return String(err)
  } catch {
    return 'unknown error'
  }
}
