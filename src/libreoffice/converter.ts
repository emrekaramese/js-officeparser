// libreOffice(): the Converter hook. One queue per converter; the soffice it finds is kept, a failed lookup is not.
import { tmpdir } from 'node:os'
import type { Converter } from '../api/types'
import { convertFile, LibreOfficeError } from './convert'
import { findLibreOffice } from './find'
import { notFound } from './messages'
import {
  checkMaxBytes,
  isConvertibleFormat,
  isOfficeFormat,
  isRecord,
  isSignal,
  type LibreOfficeOptions,
  resolveLibreOfficeOptions,
  resolveSofficePath,
} from './options'
import { INPUT_FILTERS } from './profile'
import { createQueue } from './queue'

/**
 * The hook behind libreOffice(), with the lookup given (tests replace it). The options are checked here, at once, and
 * throw synchronously. Each call checks its argument (TypeError, RangeError), then: an aborted signal rejects with
 * signal.reason; mode 'fallback' returns null for a natively readable file without looking for LibreOffice; a missing
 * LibreOffice always throws; the conversion waits for a slot in the queue. A failure of LibreOffice itself (exit,
 * timeout, no output) becomes null for a natively readable file, so the entry point reads it natively; every other
 * failure (full queue, output too large or not a regular file, cannot start) throws, and an abort always rejects with
 * signal.reason.
 */
export function createLibreOffice(
  options: LibreOfficeOptions | undefined,
  find: () => Promise<string | undefined>,
): Converter {
  const { path, timeoutMs, concurrency, maxQueue, tempDir, mode } = resolveLibreOfficeOptions(options)
  const enqueue = createQueue(concurrency, maxQueue)
  // Resolved now, like tempDir: a later change of the working directory does not move it.
  const given = path === undefined ? undefined : resolveSofficePath(path)
  let found: string | undefined
  // Calls that start while a lookup runs share it; once it ends, a failed lookup is tried again by the next call.
  let lookup: Promise<string | undefined> | undefined

  const locate = async (): Promise<string | undefined> => {
    if (given !== undefined) return given
    if (found === undefined) {
      // Started a microtask later, so that a find() that throws at once rejects too, and `lookup` is set before the
      // finally clears it.
      lookup ??= Promise.resolve()
        .then(find)
        .finally(() => {
          lookup = undefined
        })
      const soffice = await lookup
      if (soffice !== undefined) found = soffice
    }
    return found
  }

  return async (file) => {
    // Read as unknown: JavaScript callers can pass anything.
    const arg: unknown = file
    if (!isRecord(arg)) throw new TypeError('file must be an object')
    const { bytes, from, to, maxBytes, signal, native } = arg
    if (!(bytes instanceof Uint8Array)) throw new TypeError('file.bytes must be a Uint8Array')
    if (!isConvertibleFormat(from)) {
      const got = typeof from === 'string' ? `'${from}'` : typeof from
      throw new TypeError(`file.from must be one of ${Object.keys(INPUT_FILTERS).join(', ')}, got ${got}`)
    }
    if (!isOfficeFormat(to)) throw new TypeError("file.to must be 'docx', 'xlsx' or 'pptx'")
    const limit = checkMaxBytes(maxBytes, 'file.maxBytes')
    if (signal !== undefined && !isSignal(signal)) throw new TypeError('file.signal must be an AbortSignal')
    // Before the lookup, so that an aborted call does no work and never reports a missing LibreOffice instead.
    if (signal?.aborted) throw signal.reason
    if (mode === 'fallback' && native === true) return null
    const soffice = await locate()
    if (signal?.aborted) throw signal.reason
    if (soffice === undefined) throw new Error(notFound)
    try {
      // `return await`: the catch below must see how the conversion ends. `from` is a checked key of INPUT_FILTERS,
      // letters only, so it is safe as the input file's extension.
      return await enqueue(
        () =>
          convertFile(bytes, {
            path: soffice,
            to,
            inFilters: INPUT_FILTERS[from],
            extension: from,
            tempDir: tempDir ?? tmpdir(),
            timeoutMs,
            maxBytes: limit,
            signal,
          }),
        signal,
      )
    } catch (e) {
      if (signal?.aborted) throw signal.reason
      if (native === true && e instanceof LibreOfficeError) return null
      throw e
    }
  }
}

/** The converter hook for extract (options.convert): runs LibreOffice for legacy and OpenDocument files. */
export function libreOffice(options?: LibreOfficeOptions): Converter {
  return createLibreOffice(options, findLibreOffice)
}
