// The converter's queue: at most `concurrency` tasks at once, at most `maxQueue` waiting, an abort drops a waiting task.
import { createQueue } from '../../../src/libreoffice/queue.ts'

const deferred = <T>() => {
  let resolve!: (v: T) => void
  let reject!: (e: unknown) => void
  const promise = new Promise<T>((a, b) => {
    resolve = a
    reject = b
  })
  return { promise, resolve, reject }
}

it('runs at most `concurrency` tasks at once, in arrival order', async () => {
  const enqueue = createQueue(2, 16)
  const started: number[] = []
  const gates = [deferred<string>(), deferred<string>(), deferred<string>()]
  const results = gates.map((g, i) =>
    enqueue(() => {
      started.push(i)
      return g.promise
    }, undefined),
  )
  await vi.waitFor(() => expect(started).toEqual([0, 1]))
  gates[0]?.resolve('a')
  await vi.waitFor(() => expect(started).toEqual([0, 1, 2]))
  gates[1]?.resolve('b')
  gates[2]?.resolve('c')
  expect(await Promise.all(results)).toEqual(['a', 'b', 'c'])
})

it('rejects at once when maxQueue tasks are already waiting', async () => {
  const enqueue = createQueue(1, 1)
  const g = deferred<string>()
  const running = enqueue(() => g.promise, undefined)
  const waiting = enqueue(async () => 'w', undefined)
  await expect(enqueue(async () => 'x', undefined)).rejects.toThrow('The LibreOffice queue is full (maxQueue 1).')
  g.resolve('r')
  expect([await running, await waiting]).toEqual(['r', 'w'])
})

it('with maxQueue 0, accepts only what can run at once', async () => {
  const enqueue = createQueue(1, 0)
  const g = deferred<string>()
  const running = enqueue(() => g.promise, undefined)
  await expect(enqueue(async () => 'x', undefined)).rejects.toThrow('The LibreOffice queue is full (maxQueue 0).')
  g.resolve('r')
  expect(await running).toBe('r')
})

it('drops a waiting task whose signal aborts, with signal.reason, and never runs it', async () => {
  const enqueue = createQueue(1, 16)
  const g = deferred<string>()
  const task = vi.fn(async () => 'never')
  const c = new AbortController()
  const reason = new Error('stop')
  const running = enqueue(() => g.promise, undefined)
  const waiting = enqueue(task, c.signal)
  c.abort(reason)
  await expect(waiting).rejects.toBe(reason)
  const third = enqueue(async () => 'third', undefined)
  g.resolve('r')
  expect([await running, await third]).toEqual(['r', 'third'])
  expect(task).not.toHaveBeenCalled()
})

it('rejects an aborted signal without queueing, and frees the slot of a failed task', async () => {
  const enqueue = createQueue(1, 16)
  const reason = new Error('before')
  await expect(enqueue(async () => 'x', AbortSignal.abort(reason))).rejects.toBe(reason)
  await expect(
    enqueue(async () => {
      throw new Error('boom')
    }, undefined),
  ).rejects.toThrow('boom')
  expect(await enqueue(async () => 'next', undefined)).toBe('next')
})

it('frees the place of an aborted waiting task, so a full queue takes a new one', async () => {
  const enqueue = createQueue(1, 1)
  const g = deferred<string>()
  const c = new AbortController()
  const running = enqueue(() => g.promise, undefined)
  const dropped = enqueue(async () => 'dropped', c.signal)
  c.abort(new Error('stop'))
  await expect(dropped).rejects.toThrow('stop')
  const next = enqueue(async () => 'next', undefined)
  g.resolve('r')
  expect([await running, await next]).toEqual(['r', 'next'])
})

it('frees the slot of a task that throws before it returns a promise', async () => {
  const enqueue = createQueue(1, 16)
  const sync = (): Promise<string> => {
    throw new Error('sync')
  }
  await expect(enqueue(sync, undefined)).rejects.toThrow('sync')
  expect(await enqueue(async () => 'next', undefined)).toBe('next')
})

it('leaves no abort listener on the signal of a task once it has started or been dropped', async () => {
  const enqueue = createQueue(1, 16)
  const g = deferred<string>()
  // A long-lived signal, as a server might pass to every call: each task must take its listener away.
  const c = new AbortController()
  const add = vi.spyOn(c.signal, 'addEventListener')
  const remove = vi.spyOn(c.signal, 'removeEventListener')
  const running = enqueue(() => g.promise, undefined)
  const waiting = [1, 2, 3].map((n) => enqueue(async () => n, c.signal))
  expect(add).toHaveBeenCalledTimes(3)
  g.resolve('r')
  expect([await running, ...(await Promise.all(waiting))]).toEqual(['r', 1, 2, 3])
  expect(remove.mock.calls.map(([type, listener]) => [type, listener])).toEqual(
    add.mock.calls.map(([type, listener]) => [type, listener]),
  )
})

it('starts a waiting task when a running one fails, keeping the arrival order', async () => {
  const enqueue = createQueue(1, 16)
  const g = deferred<string>()
  const order: string[] = []
  const failing = enqueue(() => g.promise, undefined)
  const rest = ['b', 'c'].map((n) =>
    enqueue(async () => {
      order.push(n)
      return n
    }, undefined),
  )
  g.reject(new Error('fail'))
  await expect(failing).rejects.toThrow('fail')
  expect(await Promise.all(rest)).toEqual(['b', 'c'])
  expect(order).toEqual(['b', 'c'])
})
