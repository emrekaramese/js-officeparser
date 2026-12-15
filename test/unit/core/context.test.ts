import { resolveOptions } from '../../../src/api/options.ts'
import { createCtx } from '../../../src/core/context.ts'

it('createCtx carries the options and limits and starts a fresh byte budget', () => {
  const opts = resolveOptions({ limits: { maxTotalBytes: 5 } })
  const ctx = createCtx(opts)
  expect(ctx.opts).toBe(opts)
  expect(ctx.limits).toBe(opts.limits)
  expect(ctx.bytes.totalBytes).toBe(0)
  expect(() => ctx.bytes.charge('a', 6, 6)).toThrow(expect.objectContaining({ limit: 'maxTotalBytes' }))
  expect(createCtx(opts).bytes.totalBytes).toBe(0) // each context counts on its own
  expect(ctx.held.bytes).toBe(0)
  expect(createCtx(opts).held).not.toBe(ctx.held)
})

it('createCtx wires the signal into the scheduler', () => {
  const c = new AbortController()
  const ctx = createCtx(resolveOptions({ signal: c.signal }))
  expect(() => ctx.scheduler.check()).not.toThrow()
  const reason = new Error('stop')
  c.abort(reason)
  let err: unknown
  try {
    ctx.scheduler.check()
  } catch (e) {
    err = e
  }
  expect(err).toBe(reason)
  expect(() => createCtx(resolveOptions({})).scheduler.check()).not.toThrow()
})
