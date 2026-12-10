/**
 * Strings shorter than this are copied when sliced, so they never keep a larger string alive (V8's minimum length of
 * a sliced string). Longer slices may be views into the string they were cut from.
 */
const MIN_VIEW_LENGTH = 13

/**
 * Returns a string equal to `s` that owns its memory: it does not keep a larger parent string alive, as a slice of a
 * decoded input chunk would (spec §5.2 memory model). Costs one copy of `s`; strings shorter than 13 characters are
 * returned unchanged, as engines copy those already.
 */
export function detach(s: string): string {
  // Slicing the concatenation flattens it into a new string of s.length + 1 characters; the result is a view of that.
  return s.length < MIN_VIEW_LENGTH ? s : ` ${s}`.slice(1)
}
