import type { OutputLimit } from '../core/result'
import { detach } from '../core/strings'
import type { ParaFlags, ParaKind, WordprocSink } from '../formats/wordproc/builder'

// The shared recorder of the word-processing readers (roadmap §3.10, decision M2): what a story reader writes where it
// cannot write it yet (DOCX altChunks, read before their story; ODT stories that come later, Plan 10) is recorded here,
// bounded by the output limits, and replayed in place. It knows the WordprocSink calls, nothing of any format.

/** The calls a Recorder recorded, in order: each a sink method and its arguments as they were passed. */
export type Recording = readonly (readonly [method: keyof WordprocSink, ...args: unknown[]])[]

/** One per document, shared by all its recorders (DOCX: its altChunks; spec §8.3, §9). */
export interface RecordBudget {
  /** The characters still to record: starts at limits.maxOutputChars. */
  chars: number
  /** The events still to record: starts at limits.maxBlocks + limits.maxCells. */
  events: number
  /**
   * The ZIP entries counted (DOCX altChunk): starts at the outer archive's (pkg.zip.entries.length), and each embedded
   * archive adds its own; 0 where unused (ODT).
   */
  entries: number
}

/** The event that closes each kind of open container. */
type Closer = 'endCell' | 'endRow' | 'endTable' | 'endTextBox'

/**
 * A WordprocSink that records every call, its arguments as they were passed (`[method, ...args]`), in order, for
 * replay; the text of a paragraph is detached (decision 26), so a recording keeps no larger string alive.
 *
 * The budget is shared (RecordBudget): every event spends one of `budget.events`, a paragraph also its text's length of
 * `budget.chars`. The event that brings either below zero is recorded, and then the recorder is cut: `cut` is
 * 'maxOutputChars' (chars) or 'maxBlocks' (events), and the closing events of the containers still open (endCell,
 * endRow, endTable, endTextBox; the innermost first) are appended without spending the budget, so a recording is
 * always balanced. Nothing is recorded once cut. A recorder whose first call finds the budget spent already (by
 * another recorder of the document) records nothing: it is cut there, at the limit that is spent ('maxOutputChars'
 * when both are). So what all the recordings of a document hold is bounded by the output limits, however many empty
 * cells or paragraphs a document piles up.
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

  paragraph(...args: [text: string, kind: ParaKind, flags?: ParaFlags]): void {
    const [text, ...rest] = args
    this.admit(text.length, () => this.log.push(['paragraph', detach(text), ...rest]))
  }

  beginTable(...args: [columns?: number]): void {
    this.#begin('beginTable', 'endTable', args)
  }

  beginRow(): void {
    this.#begin('beginRow', 'endRow', [])
  }

  beginCell(...args: [columns?: number]): void {
    this.#begin('beginCell', 'endCell', args)
  }

  coveredCell(...args: [columns?: number]): void {
    this.admit(0, () => this.log.push(['coveredCell', ...args]))
  }

  skipCells(...args: [columns: number]): void {
    this.admit(0, () => this.log.push(['skipCells', ...args]))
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
    this.#begin('beginTextBox', 'endTextBox', [])
  }

  endTextBox(): void {
    this.#end('endTextBox')
  }

  /**
   * The one path of every recorded call: dropped once cut; when the budget is already spent, cuts (cutAt) without
   * recording; else spends one of budget.events and `chars` of budget.chars, calls `record` (which appends the event
   * to `log`), and cuts (cutAt) when either budget went below zero.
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
    for (let closer = this.#open.pop(); closer !== undefined; closer = this.#open.pop()) this.log.push([closer])
  }

  /** Records `method` (with `args`), which opens a container that `closer` closes. */
  #begin(method: 'beginTable' | 'beginRow' | 'beginCell' | 'beginTextBox', closer: Closer, args: unknown[]): void {
    this.admit(0, () => {
      this.log.push([method, ...args])
      this.#open.push(closer)
    })
  }

  /** Records `closer`, which closes the innermost open container when that is one it closes. */
  #end(closer: Closer): void {
    this.admit(0, () => {
      this.log.push([closer])
      if (this.#open.at(-1) === closer) this.#open.pop()
    })
  }
}

/** The limit `budget` has spent (gone below zero): 'maxOutputChars' when its chars are, else 'maxBlocks'; or none. */
function spentLimit(budget: RecordBudget): OutputLimit | undefined {
  if (budget.chars < 0) return 'maxOutputChars'
  return budget.events < 0 ? 'maxBlocks' : undefined
}

/** Calls the sink method of each event of `events` on `sink`, in order, with the event's arguments. */
export function replay(events: Recording, sink: WordprocSink): void {
  // A member call: `sink` is the `this` of each method.
  const methods = sink as unknown as Record<keyof WordprocSink, (...args: unknown[]) => void>
  for (const [method, ...args] of events) methods[method](...args)
}
