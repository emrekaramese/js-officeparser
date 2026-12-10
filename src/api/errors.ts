import type { DetectedFormat, ErrorCode, ExtractFailure, Limits } from './types'

/** Any problem caused by the document itself. runExtract turns it into an ExtractFailure. */
export class DocError extends Error {
  override readonly name: 'DocError' = 'DocError'
  readonly code: ErrorCode
  // Declared without emitting a field, so an absent detail is an absent property rather than `undefined`.
  declare readonly part?: string
  declare readonly limit?: keyof Limits
  declare readonly format?: DetectedFormat

  constructor(
    code: ErrorCode,
    message: string,
    details?: { part?: string; limit?: keyof Limits; format?: DetectedFormat; cause?: unknown },
  ) {
    super(message, details !== undefined && 'cause' in details ? { cause: details.cause } : undefined)
    this.code = code
    if (details?.part !== undefined) this.part = details.part
    if (details?.limit !== undefined) this.limit = details.limit
    if (details?.format !== undefined) this.format = details.format
  }
}

/** An I/O failure while reading the input (not a document problem). runExtract rethrows `original`. */
export class InputReadError extends Error {
  override readonly name: 'InputReadError' = 'InputReadError'
  readonly original: unknown

  constructor(original: unknown) {
    super('Failed to read the input', { cause: original })
    this.original = original
  }
}

/** Thrown only by extractText; carries the same information as the failed result's `error`. */
export class ExtractError extends Error {
  override readonly name: 'ExtractError' = 'ExtractError'
  readonly code: ErrorCode
  readonly format: DetectedFormat
  // Declared without emitting a field, so an absent detail is an absent property rather than `undefined`.
  declare readonly part?: string
  declare readonly limit?: keyof Limits

  constructor(failure: ExtractFailure) {
    const { error } = failure
    // Error installs `cause` as a non-enumerable own property, so it stays out of JSON and Object.keys.
    super(error.message, 'cause' in error ? { cause: error.cause } : undefined)
    this.code = error.code
    this.format = failure.format
    if (error.part !== undefined) this.part = error.part
    if (error.limit !== undefined) this.limit = error.limit
  }
}
