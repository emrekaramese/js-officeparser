// One LibreOffice conversion: a private folder and a fresh profile per file, the output checked before it is read,
// and the folder removed on every path.
import { constants, type Stats } from 'node:fs'
import { lstat, mkdir, mkdtemp, open, rm, writeFile } from 'node:fs/promises'
import { tmpdir } from 'node:os'
import { join, resolve } from 'node:path'
import { pathToFileURL } from 'node:url'
import type { OfficeFormat } from '../api/types'
import { findLibreOffice } from './find'
import { exited, noOutput, notFound, notRegular, stopped, timedOut, tooLarge } from './messages'
import {
  checkExtension,
  checkMaxBytes,
  DEFAULT_MAX_BYTES,
  type LibreOfficeOptions,
  resolveLibreOfficeOptions,
  resolveSofficePath,
} from './options'
import { runSoffice, type SofficeRun } from './process'
import { OUTPUT_FILTERS, registryModifications, sofficeArgs, sofficeEnv } from './profile'

/** A conversion that failed in LibreOffice itself: an unclean exit, the timeout, or no output file. */
export class LibreOfficeError extends Error {
  override readonly name: 'LibreOfficeError' = 'LibreOfficeError'
  readonly kind: 'exit' | 'timeout' | 'no-output'

  /** `stderrTail` (the last 2,048 characters of stderr at most) becomes the cause. */
  constructor(kind: 'exit' | 'timeout' | 'no-output', message: string, stderrTail: string) {
    super(message, { cause: stderrTail })
    this.kind = kind
  }
}

export interface ConvertJob {
  /** The soffice to run: absolute, or a bare name that PATH finds. */
  path: string
  to: OfficeFormat
  /** Input filters to try in order (undefined: none, LibreOffice detects the type); all share one timeoutMs. */
  inFilters: readonly (string | undefined)[]
  /** Extension of the input file name; undefined names it plain `input`. */
  extension: string | undefined
  /** Parent of the conversion folder; a relative path is resolved against the working directory. */
  tempDir: string
  timeoutMs: number
  /** The largest output accepted, in bytes; Infinity means no limit. */
  maxBytes: number
  signal: AbortSignal | undefined
}

const cleanExit = (run: SofficeRun): boolean => run.code === 0 && run.signal === null

function exitError(run: SofficeRun): LibreOfficeError {
  // Node gives an exit code whenever it gives no signal; both are null only after a timeout, which never gets here.
  const message = run.signal === null ? exited(run.code ?? -1) : stopped(run.signal)
  return new LibreOfficeError('exit', message, run.stderrTail)
}

async function lstatIfPresent(path: string): Promise<Stats | undefined> {
  try {
    return await lstat(path)
  } catch (e) {
    if ((e as NodeJS.ErrnoException).code === 'ENOENT') return undefined
    throw e
  }
}

// O_NOFOLLOW: a symbolic link put in place after the lstat fails to open (ELOOP) instead of being followed.
// O_NONBLOCK: a FIFO opens at once instead of waiting for a writer. Windows has neither; the lstat checks stand there.
const OPEN_FLAGS = constants.O_RDONLY | (constants.O_NOFOLLOW ?? 0) | (constants.O_NONBLOCK ?? 0)

/**
 * Reads the output through one handle, so that the checks hold for the file actually read: it must still be a regular
 * file of at most maxBytes, and no more than the size it had then is read.
 */
async function readOutput(path: string, maxBytes: number): Promise<Uint8Array> {
  const handle = await open(path, OPEN_FLAGS).catch((e: unknown) => {
    throw (e as NodeJS.ErrnoException).code === 'ELOOP' ? new Error(notRegular) : e
  })
  try {
    const stats = await handle.stat()
    if (!stats.isFile()) throw new Error(notRegular)
    if (stats.size > maxBytes) throw new Error(tooLarge(maxBytes))
    // Zeroed and sized from the handle, so nothing but the bytes read can reach the caller, not even through .buffer.
    const data = new Uint8Array(stats.size)
    let length = 0
    while (length < data.length) {
      const { bytesRead } = await handle.read(data, length, data.length - length, length)
      if (bytesRead === 0) break
      length += bytesRead
    }
    return length === data.length ? data : data.slice(0, length)
  } finally {
    await handle.close()
  }
}

/**
 * Converts `bytes` with soffice in a new folder under job.tempDir (mode 0700), which holds the hardened profile, the
 * input (in/, mode 0600) and the output (out/). Each input filter is tried until one leaves an output file. Success is
 * a clean exit and a regular output file of at most maxBytes. Rejects with signal.reason on abort, with
 * LibreOfficeError for an unclean exit, the timeout or no output, and with Error for an output that is too large or not
 * a regular file, or when soffice cannot be started. The folder is removed whatever happens; an error in removing it
 * is the outcome only after a success, never in place of the conversion's own error.
 */
export async function convertFile(bytes: Uint8Array, job: ConvertJob): Promise<Uint8Array> {
  const { signal } = job
  if (signal?.aborted) throw signal.reason
  // Absolute, because soffice runs inside the folder and its arguments must not depend on its working directory.
  const dir = await mkdtemp(join(resolve(job.tempDir), 'js-officeparser-'))
  let failed = false
  try {
    const profile = join(dir, 'profile')
    await mkdir(join(profile, 'user'), { recursive: true })
    await writeFile(join(profile, 'user', 'registrymodifications.xcu'), registryModifications(), {
      mode: 0o600,
      flag: 'wx',
    })
    await mkdir(join(dir, 'in'))
    await mkdir(join(dir, 'out'))
    // A fixed absolute name: sofficeArgs puts the input last, so it can never be read as an option.
    const input = join(dir, 'in', job.extension === undefined ? 'input' : `input.${job.extension}`)
    await writeFile(input, bytes, { mode: 0o600, flag: 'wx' })
    const output = join(dir, 'out', `input.${job.to}`)
    const args = {
      profileUrl: pathToFileURL(profile).href,
      convertTo: `${job.to}:${OUTPUT_FILTERS[job.to]}`,
      outDir: join(dir, 'out'),
      input,
    }
    const env = sofficeEnv(process.env, dir, process.platform)
    const deadline = Date.now() + job.timeoutMs
    let last: SofficeRun | undefined
    for (const inFilter of job.inFilters) {
      const left = deadline - Date.now()
      if (left <= 0) throw new LibreOfficeError('timeout', timedOut(job.timeoutMs), '')
      const run = await runSoffice({
        path: job.path,
        args: sofficeArgs({ ...args, inFilter }),
        env,
        cwd: dir,
        timeoutMs: left,
        signal,
      })
      if (run.timedOut) throw new LibreOfficeError('timeout', timedOut(job.timeoutMs), run.stderrTail)
      last = run
      const stats = await lstatIfPresent(output)
      // No output whatever the exit code: a wrong input filter ends that way, so the next one is tried.
      if (stats === undefined) continue
      // A file left by a crash is never read: a crash is not a filter mismatch, so no other filter is tried either.
      if (!cleanExit(run)) throw exitError(run)
      if (!stats.isFile()) throw new Error(notRegular)
      if (stats.size > job.maxBytes) throw new Error(tooLarge(job.maxBytes))
      // `return await`: the catch and finally below must see how the read ends.
      return await readOutput(output, job.maxBytes)
    }
    if (last !== undefined && !cleanExit(last)) throw exitError(last)
    throw new LibreOfficeError('no-output', noOutput, last?.stderrTail ?? '')
  } catch (e) {
    failed = true
    throw e
  } finally {
    const removed = rm(dir, { recursive: true, force: true, maxRetries: 5 })
    // After a failure its own error wins (signal.reason, a timeout): a folder that will not go then (EBUSY or EPERM,
    // most likely just after a kill) must not hide it.
    await (failed ? removed.catch(() => {}) : removed)
  }
}

const isRecord = (value: unknown): value is Record<string, unknown> =>
  typeof value === 'object' && value !== null && !Array.isArray(value)

const isOfficeFormat = (value: unknown): value is OfficeFormat =>
  typeof value === 'string' && Object.hasOwn(OUTPUT_FILTERS, value)

// The core's test for a signal (toSignal in src/api/options.ts).
const isSignal = (value: unknown): value is AbortSignal =>
  isRecord(value) && typeof value.aborted === 'boolean' && typeof value.addEventListener === 'function'

/** One conversion outside the hook, for files the hook never sees (Works, WordPerfect, Word 2.0, damaged files):
 *  rejects on failure. maxBytes default DEFAULT_LIMITS.maxInputBytes; extension: input file name hint. */
export async function convertWithLibreOffice(
  bytes: Uint8Array,
  options: Omit<LibreOfficeOptions, 'concurrency' | 'maxQueue' | 'mode'> & {
    to: OfficeFormat
    extension?: string
    signal?: AbortSignal
    maxBytes?: number
  },
): Promise<Uint8Array> {
  if (!(bytes instanceof Uint8Array)) throw new TypeError('bytes must be a Uint8Array')
  // Read as unknown: JavaScript callers can pass anything.
  const given: unknown = options
  if (!isRecord(given)) throw new TypeError('options must be an object')
  // Own keys only, as resolveLibreOfficeOptions reads them; concurrency, maxQueue and mode belong to the hook.
  const get = (key: string): unknown => (Object.hasOwn(given, key) ? given[key] : undefined)
  const to = get('to')
  if (!isOfficeFormat(to)) throw new TypeError("options.to must be 'docx', 'xlsx' or 'pptx'")
  const extension = checkExtension(get('extension'))
  const maxBytesOption = get('maxBytes')
  const maxBytes = maxBytesOption === undefined ? DEFAULT_MAX_BYTES : checkMaxBytes(maxBytesOption)
  const signal = get('signal')
  if (signal !== undefined && !isSignal(signal)) throw new TypeError('options.signal must be an AbortSignal')
  const { path, timeoutMs, tempDir } = resolveLibreOfficeOptions({
    path: get('path'),
    timeoutMs: get('timeoutMs'),
    tempDir: get('tempDir'),
  })
  // Before the search, so that an aborted call does no work at all.
  if (signal?.aborted) throw signal.reason
  const soffice = path === undefined ? await findLibreOffice() : resolveSofficePath(path)
  if (soffice === undefined) throw new Error(notFound)
  return convertFile(bytes, {
    path: soffice,
    to,
    inFilters: [undefined],
    extension,
    tempDir: tempDir ?? tmpdir(),
    timeoutMs,
    maxBytes,
    signal,
  })
}
