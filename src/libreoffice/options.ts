import { isAbsolute, resolve } from 'node:path'
import type { ConvertibleFormat, OfficeFormat } from '../api/types'
import { INPUT_FILTERS, OUTPUT_FILTERS } from './profile'

export interface LibreOfficeOptions {
  /** soffice path; default: findLibreOffice() at the first conversion. */
  path?: string
  /** Per conversion; default 120_000. The whole process tree is killed after it. */
  timeoutMs?: number
  /** Conversions at once; default 1. */
  concurrency?: number
  /** Conversions waiting; default 16. One more rejects at once. */
  maxQueue?: number
  /** Parent of the per-conversion temporary folders; default os.tmpdir(). */
  tempDir?: string
  /**
   * 'always' (default): convert every file the hook is called with. 'fallback': return null when file.native is true.
   * The entry point calls the hook with native: true only with options.convertFirst, so the two modes differ only there.
   */
  mode?: 'always' | 'fallback'
}

/** Every option with its default filled in; the keys are always present, in this order. */
export interface ResolvedLibreOfficeOptions {
  path: string | undefined
  timeoutMs: number
  concurrency: number
  maxQueue: number
  tempDir: string | undefined
  mode: 'always' | 'fallback'
}

/**
 * The core's default input limit (DEFAULT_LIMITS.maxInputBytes). It is repeated here because this entry may import
 * only types from the core; a unit test pins the two values together.
 */
export const DEFAULT_MAX_BYTES = 104_857_600

const MAX_TIMER_MS = 2_147_483_647

const describe = (value: unknown): string =>
  value === null ? 'null' : Array.isArray(value) ? 'an array' : typeof value

/** A plain object (not null, not an array): the shape of options and of the hook's argument. */
export function isRecord(value: unknown): value is Record<string, unknown> {
  return typeof value === 'object' && value !== null && !Array.isArray(value)
}

/** The core's test for a signal (toSignal in src/api/options.ts): a boolean `aborted` and both listener methods. */
export function isSignal(value: unknown): value is AbortSignal {
  return (
    isRecord(value) &&
    typeof value.aborted === 'boolean' &&
    typeof value.addEventListener === 'function' &&
    typeof value.removeEventListener === 'function'
  )
}

/** One of the formats LibreOffice converts from; own keys only, so 'toString' or '__proto__' is none. */
export function isConvertibleFormat(value: unknown): value is ConvertibleFormat {
  return typeof value === 'string' && Object.hasOwn(INPUT_FILTERS, value)
}

/** One of the formats LibreOffice converts to; own keys only. */
export function isOfficeFormat(value: unknown): value is OfficeFormat {
  return typeof value === 'string' && Object.hasOwn(OUTPUT_FILTERS, value)
}

function readString(value: unknown, name: string): string {
  if (typeof value !== 'string') throw new TypeError(`options.${name} must be a string, got ${describe(value)}`)
  if (value === '') throw new TypeError(`options.${name} must not be empty`)
  return value
}

function readInteger(value: unknown, name: string, min: number, max: number, label: string): number {
  if (typeof value !== 'number') throw new TypeError(`options.${name} must be a number, got ${describe(value)}`)
  if (!Number.isInteger(value) || value < min || value > max)
    throw new RangeError(`options.${name} must be ${label}, got ${value}`)
  return value
}

/**
 * Validates the options of libreOffice() and fills in the defaults. Only own enumerable keys are read and a key whose
 * value is undefined counts as absent; unknown keys are ignored. Throws TypeError for a wrong type and RangeError for
 * a value out of range. A relative tempDir is made absolute, because soffice runs in the conversion folder.
 */
export function resolveLibreOfficeOptions(options: unknown): ResolvedLibreOfficeOptions {
  const resolved: ResolvedLibreOfficeOptions = {
    path: undefined,
    timeoutMs: 120_000,
    concurrency: 1,
    maxQueue: 16,
    tempDir: undefined,
    mode: 'always',
  }
  if (options === undefined) return resolved
  if (!isRecord(options)) throw new TypeError(`options must be an object, got ${describe(options)}`)
  const get = (key: string): unknown => (Object.hasOwn(options, key) ? options[key] : undefined)
  const path = get('path')
  if (path !== undefined) resolved.path = readString(path, 'path')
  const timeoutMs = get('timeoutMs')
  if (timeoutMs !== undefined)
    resolved.timeoutMs = readInteger(timeoutMs, 'timeoutMs', 1, MAX_TIMER_MS, 'a positive integer up to 2147483647')
  const concurrency = get('concurrency')
  if (concurrency !== undefined)
    resolved.concurrency = readInteger(concurrency, 'concurrency', 1, Number.MAX_SAFE_INTEGER, 'a positive integer')
  const maxQueue = get('maxQueue')
  if (maxQueue !== undefined)
    resolved.maxQueue = readInteger(maxQueue, 'maxQueue', 0, Number.MAX_SAFE_INTEGER, 'a non-negative integer')
  const tempDir = get('tempDir')
  if (tempDir !== undefined) resolved.tempDir = resolve(readString(tempDir, 'tempDir'))
  const mode = get('mode')
  if (mode !== undefined) {
    if (typeof mode !== 'string')
      throw new TypeError(`options.mode must be 'always' or 'fallback', got ${describe(mode)}`)
    if (mode !== 'always' && mode !== 'fallback')
      throw new RangeError(`options.mode must be 'always' or 'fallback', got '${mode}'`)
    resolved.mode = mode
  }
  return resolved
}

/** A soffice path with a separator is resolved against the working directory; a bare name (PATH lookup) and an absolute path stay. */
export function resolveSofficePath(path: string): string {
  return isAbsolute(path) || !/[\\/]/.test(path) ? path : resolve(path)
}

/** The input file name hint: undefined or 1 to 16 ASCII letters and digits, so it cannot reach outside the conversion folder. */
export function checkExtension(extension: unknown): string | undefined {
  if (extension === undefined) return undefined
  if (typeof extension !== 'string' || !/^[A-Za-z0-9]{1,16}$/.test(extension))
    throw new TypeError('options.extension must be 1 to 16 letters or digits')
  return extension
}

/**
 * The core's rule for limits (readLimits in src/api/options.ts): a non-negative number or Infinity, which means no
 * limit. `name` is the field the messages name: options.maxBytes for convertWithLibreOffice, file.maxBytes for the hook.
 */
export function checkMaxBytes(maxBytes: unknown, name = 'options.maxBytes'): number {
  if (typeof maxBytes !== 'number') throw new TypeError(`${name} must be a number, got ${describe(maxBytes)}`)
  if (Number.isNaN(maxBytes) || maxBytes < 0)
    throw new RangeError(`${name} must be a non-negative number or Infinity, got ${maxBytes}`)
  return maxBytes
}
