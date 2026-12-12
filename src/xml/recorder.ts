import type { OutputLimit } from '../core/result'
import { detach } from '../core/strings'
import type { WordprocSink } from '../formats/wordproc/builder'

// The shared recorder of the word-processing readers (roadmap §3.10, decision M2): what a story reader writes where it
// cannot write it yet (DOCX altChunks, read before their story; ODT stories that come later, Plan 10) is recorded here,
// bounded by the output limits, and replayed in place. It knows the WordprocSink calls, nothing of any format.

/** The calls a Recorder recorded, in order: each a sink method and its arguments as they were passed. */
export type Recording = readonly (readonly [method: keyof WordprocSink, ...args: unknown[]])[]

/** One per document, shared by all its recorders (DOCX: its altChunks; spec §5.2, §8.3, §9). */
export interface RecordBudget {
  /** The characters still to record: starts at limits.maxOutputChars. */
  chars: number
  /** The events still to record: starts at limits.maxBlocks + limits.maxCells. */
  events: number
  /**
   * The paragraphs with text still to record, in table cells too: starts at limits.maxBlocks. A paragraph with text
   * costs a recording about a hundred bytes more than its text, while the output joins those of a cell into the cell's
   * text: so they are bounded as the paragraphs of the story are (see Recorder).
   */
  blocks: number
  /**
   * The ZIP entries counted (DOCX altChunk): starts at the outer archive's (pkg.zip.entries.length), and each embedded
   * archive adds its own; 0 where unused (ODT).
   */
  entries: number
}

type Event = readonly [method: keyof WordprocSink, ...args: unknown[]]
type Paragraph = Parameters<WordprocSink['paragraph']>
type ParaKind = Paragraph[1]
type ParaFlags = NonNullable<Paragraph[2]>

/** The event that closes each kind of open container. */
type Closer = 'endCell' | 'endRow' | 'endTable' | 'endTextBox'

/** The events of the calls without arguments: one frozen tuple each, shared by every recording (see Recorder). */
const PLAIN: Readonly<Record<Exclude<keyof WordprocSink, 'paragraph' | 'skipCells'>, Event>> = Object.freeze({
  beginTable: Object.freeze(['beginTable'] as const),
  beginRow: Object.freeze(['beginRow'] as const),
  beginCell: Object.freeze(['beginCell'] as const),
  coveredCell: Object.freeze(['coveredCell'] as const),
  endCell: Object.freeze(['endCell'] as const),
  endRow: Object.freeze(['endRow'] as const),
  endTable: Object.freeze(['endTable'] as const),
  beginTextBox: Object.freeze(['beginTextBox'] as const),
  endTextBox: Object.freeze(['endTextBox'] as const),
})

/** Numbers below this (column counts, spans) get shared events and kinds (see Recorder). */
const SHARED_NUMBERS = 1024

/** The shared events of the calls with one number, by method and number, filled as they are first needed. */
const NUMBERED = new Map<keyof WordprocSink, Event[]>()

/** The shared paragraph flags, by NO_FLAG / false / true of `hidden` times three plus the same of `joinNext`. */
const FLAGS: ParaFlags[] = []

/** The shared paragraph kinds, by their value (see sharedKind). */
const KINDS = new Map<string, ParaKind>()

/** The shared events of paragraphs without text, by shared kind, then by shared flags (NO_FLAGS: called without). */
const EMPTY = new Map<ParaKind, Map<ParaFlags | typeof NO_FLAGS, Event>>()

/** The key of a paragraph called without flags in EMPTY. */
const NO_FLAGS = 'none'

/**
 * A WordprocSink that records every call, with its arguments as they were passed (`[method, ...args]`), in order, for
 * replay; the text of a paragraph is detached (decision 26), so a recording keeps no larger string alive.
 *
 * The budget is shared (RecordBudget): every event spends one of `budget.events`, a paragraph also its text's length of
 * `budget.chars`, and a paragraph with text (not '') one of `budget.blocks`. The event that brings any of them below
 * zero is recorded, and then the recorder is cut: `cut` is 'maxOutputChars' (chars) or 'maxBlocks' (events, blocks),
 * and the closing events of the containers still open (endCell, endRow, endTable, endTextBox; the innermost first) are
 * appended without spending the budget, so a recording is always balanced. Nothing is recorded once cut. A recorder
 * whose first call finds the budget spent already (by another recorder of the document) records nothing: it is cut
 * there, at the limit that is spent ('maxOutputChars' when the characters are).
 *
 * What a recording holds is compact (spec §5.2): an event that the output keeps little of costs about one reference
 * in it. The events of the calls without arguments are frozen tuples shared by all recordings, and so are those of
 * the calls with one number below SHARED_NUMBERS (a span, a column count) and of the paragraphs without text; the
 * kind and flags of a paragraph are shared values equal to those passed. The events are then equal to the calls, not
 * the same objects. So what all the recordings of a document hold together is bounded by the output limits: about one
 * reference per event (budget.events), and the texts and events of the paragraphs with text (budget.chars,
 * budget.blocks), however many empty cells or paragraphs a document piles up.
 *
 * Open to subclasses (roadmap §3.10; Plan 10's StoryRecorder): every call is recorded through `admit`, the one cut is
 * `cutAt`, and `events` is the `log` array itself.
 */
export class Recorder implements WordprocSink {
  /** The mutable list behind `events`. */
  protected readonly log: (readonly [method: keyof WordprocSink, ...args: unknown[]])[] = []
  /** The calls recorded so far: the `log` array itself, read-only. */
  readonly events: Recording = this.log
  readonly #budget: RecordBudget
  /** The closing events of the containers open in what is recorded, the innermost last. */
  readonly #open: Closer[] = []
  #cut: OutputLimit | undefined = undefined

  constructor(budget: RecordBudget) {
    this.#budget = budget
  }

  /** Where the recording was cut: 'maxOutputChars' or 'maxBlocks'; undefined while it is not. Only cutAt sets it. */
  get cut(): OutputLimit | undefined {
    return this.#cut
  }

  paragraph(...args: Paragraph): void {
    const [text, kind, flags] = args
    this.admit(text.length, () => {
      if (text !== '') this.#budget.blocks--
      this.log.push(paragraphEvent(text, kind, flags, args.length > 2))
    })
  }

  beginTable(...args: [columns?: number]): void {
    this.#begin(numbered('beginTable', args), 'endTable')
  }

  beginRow(): void {
    this.#begin(PLAIN.beginRow, 'endRow')
  }

  beginCell(...args: [columns?: number]): void {
    this.#begin(numbered('beginCell', args), 'endCell')
  }

  coveredCell(...args: [columns?: number]): void {
    const event = numbered('coveredCell', args)
    this.admit(0, () => this.log.push(event))
  }

  skipCells(...args: [columns: number]): void {
    const event = numbered('skipCells', args)
    this.admit(0, () => this.log.push(event))
  }

  endCell(): void {
    this.#end('endCell')
  }

  endRow(): void {
    this.#end('endRow')
  }

  endTable(): void {
    this.#end('endTable')
  }

  beginTextBox(): void {
    this.#begin(PLAIN.beginTextBox, 'endTextBox')
  }

  endTextBox(): void {
    this.#end('endTextBox')
  }

  /**
   * The one path of every recorded call: dropped once cut; when the budget is already spent, cuts (cutAt) without
   * recording; else spends one of budget.events and `chars` of budget.chars, calls `record` (which appends the event
   * to `log`, and may spend more), and cuts (cutAt) when any budget went below zero.
   */
  protected admit(chars: number, record: () => void): void {
    if (this.#cut !== undefined) return
    const spent = spentLimit(this.#budget)
    if (spent !== undefined) {
      this.cutAt(spent)
      return
    }
    this.#budget.events--
    this.#budget.chars -= chars
    record()
    const now = spentLimit(this.#budget)
    if (now !== undefined) this.cutAt(now)
  }

  /**
   * Cuts here: sets `cut` and appends the closing events of the open containers (innermost first) without spending
   * the budget. No-op once cut.
   */
  protected cutAt(limit: OutputLimit): void {
    if (this.#cut !== undefined) return
    this.#cut = limit
    for (let closer = this.#open.pop(); closer !== undefined; closer = this.#open.pop()) this.log.push(PLAIN[closer])
  }

  /** Records `event`, which opens a container that `closer` closes. */
  #begin(event: Event, closer: Closer): void {
    this.admit(0, () => {
      this.log.push(event)
      this.#open.push(closer)
    })
  }

  /** Records `closer`, which closes the innermost open container when that is one it closes. */
  #end(closer: Closer): void {
    this.admit(0, () => {
      this.log.push(PLAIN[closer])
      if (this.#open.at(-1) === closer) this.#open.pop()
    })
  }
}

/** The limit `budget` has spent (gone below zero): 'maxOutputChars' when its chars are, else 'maxBlocks'; or none. */
function spentLimit(budget: RecordBudget): OutputLimit | undefined {
  if (budget.chars < 0) return 'maxOutputChars'
  return budget.events < 0 || budget.blocks < 0 ? 'maxBlocks' : undefined
}

/**
 * The event of a call of `method` (one with an optional number) with `args`: the shared one without arguments, or
 * with a number below SHARED_NUMBERS; else a new one.
 */
function numbered(method: Exclude<keyof WordprocSink, 'paragraph'>, args: [columns?: number]): Event {
  if (args.length === 0 && method !== 'skipCells') return PLAIN[method]
  const n = args[0]
  if (args.length !== 1 || n === undefined || !isShared(n)) return [method, ...args]
  let events = NUMBERED.get(method)
  if (events === undefined) {
    events = []
    NUMBERED.set(method, events)
  }
  let event = events[n]
  if (event === undefined) {
    event = Object.freeze([method, n] as const)
    events[n] = event
  }
  return event
}

/** Whether `n` is a number that gets shared events and kinds: an integer from 0 to SHARED_NUMBERS - 1. */
function isShared(n: number): boolean {
  return Number.isInteger(n) && n >= 0 && n < SHARED_NUMBERS
}

/**
 * The event of a paragraph call with `text`, `kind` and (when `withFlags`: the call passed them) `flags`: a shared one
 * when the text is empty, the kind has a shared value and the flags are not undefined, else a new one with the text
 * detached; its kind and flags are the shared values equal to those passed, when they have one.
 */
function paragraphEvent(text: string, kind: ParaKind, flags: ParaFlags | undefined, withFlags: boolean): Event {
  const shared = sharedKind(kind)
  const k = shared ?? kind
  const f = flags === undefined ? undefined : sharedFlags(flags)
  const event = (): Event => (withFlags ? ['paragraph', detach(text), k, f] : ['paragraph', detach(text), k])
  if (text !== '' || shared === undefined || (withFlags && f === undefined)) return event()
  let byFlags = EMPTY.get(shared)
  if (byFlags === undefined) {
    byFlags = new Map()
    EMPTY.set(shared, byFlags)
  }
  // Here `f` is set exactly when the call passed flags.
  const key = f ?? NO_FLAGS
  let empty = byFlags.get(key)
  if (empty === undefined) {
    empty = Object.freeze(event())
    byFlags.set(key, empty)
  }
  return empty
}

/** The shared kind equal to `kind`; undefined when its level is not a shared number (see isShared). */
function sharedKind(kind: ParaKind): ParaKind | undefined {
  let key: string
  if (kind.kind === 'paragraph') key = 'p'
  else if (!isShared(kind.level)) return undefined
  else key = kind.kind === 'heading' ? `h${kind.level}` : `l${kind.level}${kind.ordered ? 'o' : 'u'}`
  let shared = KINDS.get(key)
  if (shared === undefined) {
    shared = Object.freeze(
      kind.kind === 'list-item'
        ? { kind: 'list-item', level: kind.level, ordered: kind.ordered }
        : kind.kind === 'heading'
          ? { kind: 'heading', level: kind.level }
          : { kind: 'paragraph' },
    )
    KINDS.set(key, shared)
  }
  return shared
}

/** The shared flags equal to `flags` (with the same properties set, to the same values). */
function sharedFlags(flags: ParaFlags): ParaFlags {
  const i = tri(flags.hidden) * 3 + tri(flags.joinNext)
  let shared = FLAGS[i]
  if (shared === undefined) {
    const value: { hidden?: boolean; joinNext?: boolean } = {}
    if (flags.hidden !== undefined) value.hidden = flags.hidden
    if (flags.joinNext !== undefined) value.joinNext = flags.joinNext
    shared = Object.freeze(value)
    FLAGS[i] = shared
  }
  return shared
}

/** 0 for a flag not set, 1 for false, 2 for true. */
function tri(flag: boolean | undefined): number {
  return flag === undefined ? 0 : flag ? 2 : 1
}

/** Calls the sink method of each event of `events` on `sink`, in order, with the event's arguments. */
export function replay(events: Recording, sink: WordprocSink): void {
  // A member call: `sink` is the `this` of each method.
  const methods = sink as unknown as Record<keyof WordprocSink, (...args: unknown[]) => void>
  for (const [method, ...args] of events) methods[method](...args)
}
