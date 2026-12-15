import { DocError, ExtractError, InputReadError } from '../api/errors'
import { assertInput, isDetached, isUint8Array, resolveOptions, typeName } from '../api/options'
import type {
  Conversion,
  Converter,
  ConvertibleFormat,
  DetectedFormat,
  ExtractFailure,
  ExtractResult,
  InputFormat,
  Metadata,
  OfficeFormat,
} from '../api/types'
import { EXTRACTOR_VERSION } from '../api/version'
import { type ByteSource, toSource } from '../io/source'
import { readMetadata } from '../opc/core-props'
import type { OpcPackage } from '../opc/package'
import { type Detection, detect } from '../sniff/detect'
import { type Ctx, createCtx } from './context'
import { ResultBuilder, StopReading } from './result'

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
 * The minor release that brings each OOXML format still missing from the root entry point. Empty: the root entry point
 * reads DOCX, XLSX and PPTX, so no OOXML format is still to come. The formats planned later are legacy and OpenDocument
 * formats, read natively in the releases NATIVE_PLANNED lists. The map stays for the messages that read it.
 */
const PLANNED: Readonly<Partial<Record<OfficeFormat, string>>> = Object.freeze({})

/** The release planned to read each legacy and OpenDocument format natively (roadmap §5.2); each plan removes its own. */
export type NativePlan = Readonly<Partial<Record<ConvertibleFormat, string>>>
export const NATIVE_PLANNED: NativePlan = Object.freeze({
  xls: '2.5.0',
  doc: '2.6.0',
  ppt: '2.7.0',
  ods: '2.8.0',
  odt: '2.9.0',
  odp: '2.9.0',
  rtf: '2.10.0',
})

/** The sentence naming the release that reads `from` natively; only the root entry point has one. */
export function nativeHint(from: ConvertibleFormat, entry: EntryName, planned: NativePlan = NATIVE_PLANNED): string {
  const version = entry === ROOT ? planned[from] : undefined
  return version === undefined ? '' : ` Native ${upper(from)} support is planned for ${version}.`
}

/** The message for a convertible file whose natural target the entry point cannot read (roadmap §5.2, case b). */
export function targetUnreadableMessage(
  from: ConvertibleFormat,
  entry: EntryName,
  planned: NativePlan = NATIVE_PLANNED,
): string {
  const to = NATURAL_TARGET[from]
  const version = entry === ROOT ? PLANNED[to] : undefined
  const target = version === undefined ? '' : ` ${upper(to)} support is planned for ${version}.`
  const native =
    entry !== ROOT && planned[from] === undefined ? ' The js-officeparser entry point reads them natively.' : ''
  return `${upper(from)} files are converted to ${upper(to)}, which this entry point cannot read.${target}${nativeHint(from, entry, planned)}${native}`
}

const INTERNAL_MESSAGE =
  'Internal error in js-officeparser; please report it at https://github.com/emrekaramese/js-officeparser/issues: '

type FailureError = ExtractFailure['error']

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

/** The state of one call that its failed result depends on. */
class Run {
  readonly #ctx: Ctx
  readonly #readers: Readers
  readonly #entry: EntryName
  /** The format detected last: the input's, then the converted file's. Undefined before the first detection. */
  #format: DetectedFormat | undefined = undefined
  /** The input's own kind, from the first detection; the converted file's detection does not change it. */
  #inputFormat: InputFormat | undefined = undefined
  /** Set once the converter returned a file or threw; every later result carries it (spec §6.1). */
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
        `PDF is not supported. ${this.#entry} reads ${listOf((['docx', 'xlsx', 'pptx'] as const).filter((f) => this.#readers[f] !== undefined).map(upper))} files.`,
      )
    return this.#fail(format, 'UNSUPPORTED_FORMAT', 'Unrecognized file format.')
  }

  /**
   * The failed result `err` becomes: a DocError keeps its code, message, part and limit (never its cause) and names
   * its own format, else the format detected last; anything else is a bug (or a failing inflateRaw hook) and becomes
   * INTERNAL with `err` as its hidden cause.
   */
  failed(err: unknown): ExtractFailure {
    if (err instanceof DocError) {
      const error: FailureError = { code: err.code, message: err.message }
      if (err.part !== undefined) error.part = err.part
      if (err.limit !== undefined) error.limit = err.limit
      return this.#result(err.format ?? this.#format ?? 'unknown', error)
    }
    return this.#result(
      this.#format ?? 'unknown',
      withCause({ code: 'INTERNAL', message: INTERNAL_MESSAGE + messageOf(err) }, err),
    )
  }

  /** Reads a file with `reader`: metadata first, then the content. */
  async #readWith(
    reader: DocumentReader,
    source: ByteSource,
    detection: Detection,
    format: OfficeFormat,
    ctx: Ctx,
  ): Promise<ExtractResult> {
    const input: ReadInput = { source, detection, ctx }
    // Metadata is read before the content: once the output stops (spec §9) no part is read.
    const metadata = await reader.metadata(input)
    const out = new ResultBuilder(format, ctx.opts)
    try {
      await reader.content(input, out)
    } catch (err) {
      ctx.scheduler.check()
      // The output budget is full: a normal end.
      if (!(err instanceof StopReading)) throw err
    }
    return out.handOver(metadata, this.#conversion, this.#inputFormat)
  }

  /**
   * Reads a convertible file (roadmap §5.1). With T the natural target and N the native reader of the file's own format:
   * the converter goes first when there is one and the entry point reads T; its `null` hands the file to N; without a
   * converter N reads it directly; otherwise the file is unsupported.
   */
  async #convert(source: ByteSource, detection: Detection, from: ConvertibleFormat): Promise<ExtractResult> {
    const to = NATURAL_TARGET[from]
    // A file of an old version of its format is never read natively (set from Plan 6 on).
    const nativeReader = detection.oldVersion === undefined ? this.#readers[from] : undefined
    // Read into a local: the hook is called as a plain function, never as a method of the options.
    const convert = this.#ctx.opts.convert
    const target = this.#readers[to]
    if (convert !== undefined && target !== undefined) {
      const result = await this.#viaConverter(convert, target, source, from, to, nativeReader !== undefined)
      if (result !== undefined) return result
      // The converter declined: without a native reader there is nothing left to try.
      if (nativeReader === undefined)
        return this.#fail(from, 'UNSUPPORTED_FORMAT', `The converter could not convert the ${upper(from)} file.`)
    } else if (nativeReader === undefined || convert !== undefined) {
      // The entry point cannot read the target (the converter is not called, even beside a native reader), or there is
      // neither a converter nor a native reader.
      if (target === undefined)
        return this.#fail(from, 'UNSUPPORTED_FORMAT', targetUnreadableMessage(from, this.#entry))
      // A subpath entry point whose format the root reads natively already says so (case a3).
      if (this.#entry !== ROOT && NATIVE_PLANNED[from] === undefined)
        return this.#fail(
          from,
          'UNSUPPORTED_FORMAT',
          `This entry point (${this.#entry}) reads ${upper(from)} files only through options.convert; the js-officeparser entry point reads them natively.`,
        )
      return this.#fail(
        from,
        'UNSUPPORTED_FORMAT',
        `This is a legacy or OpenDocument file (${upper(from)}). Pass options.convert to read it, for example with the LibreOffice converter from js-officeparser/libreoffice.${nativeHint(from, this.#entry)}`,
      )
    }
    // The native reader's result is the file's own, with no conversion field.
    return this.#readWith(nativeReader as DocumentReader, source, detection, to, this.#ctx)
  }

  /**
   * Hands the file to the converter, once, and reads what it returns with `target`. Undefined when the converter
   * returned null.
   */
  async #viaConverter(
    convert: Converter,
    target: DocumentReader,
    source: ByteSource,
    from: ConvertibleFormat,
    to: OfficeFormat,
    native: boolean,
  ): Promise<ExtractResult | undefined> {
    const { opts, limits, scheduler } = this.#ctx
    const file: Parameters<Converter>[0] = {
      bytes: await source.read(0, source.size),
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
      return this.#result(from, withCause({ code: 'CONVERSION_FAILED', message }, err))
    }
    // An abort while the converter ran rejects, whatever it returned.
    scheduler.check()
    this.#conversion = { from, to }
    if (output === null) {
      // `file.bytes` views the caller's buffer, which the native reader reads next: a converter that transferred it
      // leaves nothing to read. Without a native reader nothing reads it, so this is a plain null.
      if (!native || !isDetached(file.bytes.buffer)) {
        this.#conversion = undefined
        return undefined
      }
      const message = 'The converter transferred the buffer of its input.'
      const cause = new TypeError('The converter transferred the buffer of its input')
      return this.#result(from, withCause({ code: 'CONVERSION_FAILED', message }, cause))
    }
    if (!isUint8Array(output)) {
      const message = 'The converter returned neither a file nor null.'
      const cause = new TypeError(`The converter must return a Uint8Array or null, got ${typeName(output)}`)
      return this.#result(from, withCause({ code: 'CONVERSION_FAILED', message }, cause))
    }
    if (isDetached(output.buffer)) {
      const message = 'The converter returned a detached buffer.'
      const cause = new TypeError('The converter returned a Uint8Array whose buffer was transferred')
      return this.#result(from, withCause({ code: 'CONVERSION_FAILED', message }, cause))
    }
    // The converted file is untrusted input: the same limits, detection and part policy, with a fresh byte budget.
    const ctx = createCtx(opts)
    const converted = await toSource(output, limits.maxInputBytes, opts.signal)
    const detection = await detect(converted, ctx, true)
    this.#format = detection.format
    if (detection.format !== to)
      return this.#fail(
        from,
        'CONVERSION_FAILED',
        `The converter returned a file that is not ${upper(to)} (detected format: '${detection.format}').`,
      )
    return this.#readWith(target, converted, detection, to, ctx)
  }

  /** Why this entry point does not read a `format` file. */
  #unreadable(format: OfficeFormat): string {
    if (this.#entry !== ROOT)
      return `This entry point (${this.#entry}) reads only ${upper(entryFormat(this.#entry))} files; the input is ${upper(format)}.`
    const planned = PLANNED[format]
    return planned === undefined
      ? `This entry point cannot read ${upper(format)} files.`
      : `${upper(format)} support is not available yet in this version; it is planned for ${planned}.`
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
