import { DEFAULT_LIMITS } from './limits'
import type { Converter, InflateRaw, Input, Limits, ResolvedOptions, TableTextFormat } from './types'

type Include = ResolvedOptions['include']

const DEFAULT_INCLUDE: Readonly<Include> = Object.freeze({
  notes: true,
  footnotes: true,
  headersFooters: true,
  comments: false,
  hidden: false,
})

/** The table text format when the tableText option is absent (see ExtractOptions.tableText). */
export const DEFAULT_TABLE_TEXT: TableTextFormat = 'pipe'

const isRecord = (value: unknown): value is Record<string, unknown> =>
  typeof value === 'object' && value !== null && !Array.isArray(value)

const describe = (value: unknown): string =>
  value === null ? 'null' : Array.isArray(value) ? 'an array' : typeof value

const expectRecord = (value: unknown, label: string): Record<string, unknown> => {
  if (!isRecord(value)) throw new TypeError(`${label} must be an object, got ${describe(value)}`)
  return value
}

const expectFunction = (value: unknown, name: string): unknown => {
  if (typeof value !== 'function') throw new TypeError(`Option "${name}" must be a function, got ${describe(value)}`)
  return value
}

const isIncludeKey = (key: string): key is keyof Include => Object.hasOwn(DEFAULT_INCLUDE, key)
const isLimitKey = (key: string): key is keyof Limits => Object.hasOwn(DEFAULT_LIMITS, key)

/**
 * Validates user options and fills in the defaults. Only own enumerable keys are read, so a polluted
 * prototype cannot inject options; a key whose value is undefined counts as absent.
 * Throws TypeError for a wrong type or an unknown key, RangeError for a negative or NaN limit.
 */
export function resolveOptions(options: unknown): ResolvedOptions {
  const resolved: ResolvedOptions = {
    signal: undefined,
    include: { ...DEFAULT_INCLUDE },
    limits: { ...DEFAULT_LIMITS },
    onOutputLimit: 'truncate',
    convert: undefined,
    convertFirst: false,
    inflateRaw: undefined,
    tableText: DEFAULT_TABLE_TEXT,
  }
  if (options === undefined) return resolved
  const given = expectRecord(options, 'Options')
  for (const key of Object.keys(given)) {
    const value = given[key]
    if (value === undefined) continue
    switch (key) {
      case 'signal':
        resolved.signal = toSignal(value)
        break
      case 'include':
        readInclude(expectRecord(value, 'Option "include"'), resolved.include)
        break
      case 'limits':
        readLimits(expectRecord(value, 'Option "limits"'), resolved.limits)
        break
      case 'onOutputLimit':
        if (value !== 'truncate' && value !== 'error')
          throw new TypeError(`Option "onOutputLimit" must be 'truncate' or 'error', got ${describe(value)}`)
        resolved.onOutputLimit = value
        break
      case 'convert':
        resolved.convert = expectFunction(value, 'convert') as Converter
        break
      case 'convertFirst':
        if (typeof value !== 'boolean')
          throw new TypeError(`Option "convertFirst" must be a boolean, got ${describe(value)}`)
        resolved.convertFirst = value
        break
      case 'inflateRaw':
        resolved.inflateRaw = expectFunction(value, 'inflateRaw') as InflateRaw
        break
      case 'tableText':
        if (value !== 'tab' && value !== 'pipe' && value !== 'csv')
          throw new TypeError(`Option "tableText" must be 'tab', 'pipe' or 'csv', got ${describe(value)}`)
        resolved.tableText = value
        break
      default:
        throw new TypeError(`Unknown option "${key}"`)
    }
  }
  return resolved
}

function toSignal(value: unknown): AbortSignal {
  if (
    isRecord(value) &&
    typeof value.aborted === 'boolean' &&
    typeof value.addEventListener === 'function' &&
    typeof value.removeEventListener === 'function'
  )
    return value as unknown as AbortSignal
  throw new TypeError(`Option "signal" must be an AbortSignal, got ${describe(value)}`)
}

function readInclude(given: Record<string, unknown>, include: Include): void {
  for (const key of Object.keys(given)) {
    const value = given[key]
    if (value === undefined) continue
    if (!isIncludeKey(key)) throw new TypeError(`Unknown option "include.${key}"`)
    if (typeof value !== 'boolean')
      throw new TypeError(`Option "include.${key}" must be a boolean, got ${describe(value)}`)
    include[key] = value
  }
}

function readLimits(given: Record<string, unknown>, limits: Limits): void {
  for (const key of Object.keys(given)) {
    const value = given[key]
    if (value === undefined) continue
    if (!isLimitKey(key)) throw new TypeError(`Unknown option "limits.${key}"`)
    if (typeof value !== 'number')
      throw new TypeError(`Option "limits.${key}" must be a number, got ${describe(value)}`)
    if (Number.isNaN(value) || value < 0)
      throw new RangeError(`Option "limits.${key}" must be a non-negative number or Infinity, got ${value}`)
    limits[key] = value
  }
}

// The byte checks use the built-in brand rather than instanceof, so values from another realm (a vm context,
// an iframe, a Jest environment) are recognized too. Node Buffers are Uint8Arrays.

/** True for a Uint8Array (a Node Buffer too) from any realm. */
export function isUint8Array(x: unknown): x is Uint8Array {
  return ArrayBuffer.isView(x) && Object.prototype.toString.call(x) === '[object Uint8Array]'
}

/** True for an ArrayBuffer from any realm; a SharedArrayBuffer is not one. */
export function isArrayBuffer(x: unknown): x is ArrayBuffer {
  return Object.prototype.toString.call(x) === '[object ArrayBuffer]'
}

/** True for an object with the Blob members that reading uses: size, slice and arrayBuffer. */
export function isBlobLike(x: unknown): x is Blob {
  if (typeof x !== 'object' || x === null) return false
  const b = x as { arrayBuffer?: unknown; size?: unknown; slice?: unknown }
  return typeof b.arrayBuffer === 'function' && typeof b.size === 'number' && typeof b.slice === 'function'
}

/** The type of `x` for an error message: 'null', its typeof, or for an object its built-in tag ('Array', 'Map', …). */
export function typeName(x: unknown): string {
  if (x === null) return 'null'
  if (typeof x !== 'object') return typeof x
  return Object.prototype.toString.call(x).slice(8, -1)
}

/**
 * True for a detached ArrayBuffer: one that was transferred, so it holds no bytes any more. A SharedArrayBuffer cannot
 * be detached. Creating a view of a detached buffer throws a TypeError in every engine, while the ES2024 getter
 * `ArrayBuffer.prototype.detached` is not available everywhere.
 */
export function isDetached(buffer: ArrayBufferLike): boolean {
  if (!isArrayBuffer(buffer)) return false
  try {
    new Uint8Array(buffer, 0, 0)
    return false
  } catch {
    return true
  }
}

/**
 * Checks that the input is one of the accepted kinds: Uint8Array or ArrayBuffer (from any realm) that is not detached,
 * or an object that behaves like a Blob or a ReadableStream (checked by shape, so Blob and stream objects from any
 * runtime work).
 */
export function assertInput(input: unknown): asserts input is Input {
  // toSource classifies with the same predicates, in the same order.
  if (isUint8Array(input) || isArrayBuffer(input)) {
    // Checked here, before reading starts, so that it rejects as a wrong input rather than failing the reading.
    if (isDetached(isArrayBuffer(input) ? input : input.buffer))
      throw new TypeError('The input buffer is detached (it was transferred)')
    return
  }
  if (isBlobLike(input)) return
  if (typeof input === 'object' && input !== null && typeof (input as { getReader?: unknown }).getReader === 'function')
    return
  if (typeof input === 'string')
    throw new TypeError(
      'Input must be the file contents (Uint8Array, ArrayBuffer, Blob or ReadableStream); file paths are not accepted',
    )
  throw new TypeError(`Input must be a Uint8Array, ArrayBuffer, Blob or ReadableStream, got ${describe(input)}`)
}
