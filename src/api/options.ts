import { DEFAULT_LIMITS } from './limits'
import type { Converter, InflateRaw, Input, Limits, ResolvedOptions } from './types'

type Include = ResolvedOptions['include']

const DEFAULT_INCLUDE: Readonly<Include> = Object.freeze({
  notes: true,
  footnotes: true,
  headersFooters: true,
  comments: false,
  hidden: false,
})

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
    inflateRaw: undefined,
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
      case 'inflateRaw':
        resolved.inflateRaw = expectFunction(value, 'inflateRaw') as InflateRaw
        break
      default:
        throw new TypeError(`Unknown option "${key}"`)
    }
  }
  return resolved
}

function toSignal(value: unknown): AbortSignal {
  if (isRecord(value) && typeof value.aborted === 'boolean' && typeof value.addEventListener === 'function')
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

/**
 * Checks that the input is one of the accepted kinds: Uint8Array, ArrayBuffer, or an object that behaves
 * like a Blob or a ReadableStream (checked by shape, so Blob and stream objects from any runtime work).
 */
export function assertInput(input: unknown): asserts input is Input {
  if (input instanceof Uint8Array || input instanceof ArrayBuffer) return
  if (typeof input === 'object' && input !== null) {
    const x = input as { arrayBuffer?: unknown; size?: unknown; slice?: unknown; getReader?: unknown }
    const blobLike = typeof x.arrayBuffer === 'function' && typeof x.size === 'number' && typeof x.slice === 'function'
    if (blobLike || typeof x.getReader === 'function') return
  }
  if (typeof input === 'string')
    throw new TypeError(
      'Input must be the file contents (Uint8Array, ArrayBuffer, Blob or ReadableStream); file paths are not accepted',
    )
  throw new TypeError(`Input must be a Uint8Array, ArrayBuffer, Blob or ReadableStream, got ${describe(input)}`)
}
