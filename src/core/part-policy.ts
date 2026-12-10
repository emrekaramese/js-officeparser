import { DocError } from '../api/errors'

/**
 * Whether `err` only makes the part being read unreadable, so a part that may be skipped is skipped (spec §5.3): a
 * DocError CORRUPT or ENCRYPTED that is not a structural ZIP problem (`format: 'zip'`). Security limits
 * (LIMIT_EXCEEDED), structural ZIP problems, aborts, input read errors and every other error are never skipped.
 */
export function isSkippable(err: unknown): err is DocError {
  return err instanceof DocError && (err.code === 'CORRUPT' || err.code === 'ENCRYPTED') && err.format !== 'zip'
}
