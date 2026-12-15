import type { Limits, ResolvedOptions } from '../api/types'
import { ByteBudget, HeldBudget } from './budget'
import { DecodeLog } from './decoding'
import { createScheduler, type Scheduler } from './scheduler'

/** The state of one extraction, passed to every reader. */
export interface Ctx {
  readonly opts: ResolvedOptions
  /** Same object as `opts.limits`. */
  readonly limits: Limits
  readonly bytes: ByteBudget
  /** What the readers hold besides the output, against maxHeldBytes; shared by the contexts made from this one. */
  readonly held: HeldBudget
  readonly scheduler: Scheduler
  /** What the XML decoders could not decode, part by part; the result warns of each (UNSUPPORTED_ENCODING). */
  readonly decoding: DecodeLog
}

/**
 * Creates the context of one extraction: fresh byte and held budgets, a scheduler bound to `opts.signal` and an empty
 * decoding log.
 */
export function createCtx(opts: ResolvedOptions): Ctx {
  return {
    opts,
    limits: opts.limits,
    bytes: new ByteBudget(opts.limits),
    held: new HeldBudget(opts.limits),
    scheduler: createScheduler(opts.signal),
    decoding: new DecodeLog(),
  }
}
