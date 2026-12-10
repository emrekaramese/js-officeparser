import type { Limits, ResolvedOptions } from '../api/types'
import { ByteBudget } from './budget'
import { createScheduler, type Scheduler } from './scheduler'

/** The state of one extraction, passed to every reader. */
export interface Ctx {
  readonly opts: ResolvedOptions
  /** Same object as `opts.limits`. */
  readonly limits: Limits
  readonly bytes: ByteBudget
  readonly scheduler: Scheduler
}

/** Creates the context of one extraction: a fresh byte budget and a scheduler bound to `opts.signal`. */
export function createCtx(opts: ResolvedOptions): Ctx {
  return {
    opts,
    limits: opts.limits,
    bytes: new ByteBudget(opts.limits),
    scheduler: createScheduler(opts.signal),
  }
}
