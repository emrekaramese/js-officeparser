import { DocError } from '../../../src/api/errors.ts'
import { DEFAULT_LIMITS } from '../../../src/api/limits.ts'
import { ByteBudget } from '../../../src/core/budget.ts'

it('budget enforces entry and total limits', () => {
  const b = new ByteBudget({ ...DEFAULT_LIMITS, maxEntryBytes: 10, maxTotalBytes: 15 })
  b.charge('a.xml', 8, 8)
  expect(() => b.charge('a.xml', 11, 3)).toThrow(
    expect.objectContaining({ code: 'LIMIT_EXCEEDED', limit: 'maxEntryBytes', part: 'a.xml' }),
  )
  const c = new ByteBudget({ ...DEFAULT_LIMITS, maxTotalBytes: 15 })
  c.charge('a', 10, 10)
  expect(() => c.charge('b', 6, 6)).toThrow(expect.objectContaining({ limit: 'maxTotalBytes', part: 'b' }))
})

it('counts the total across parts and accepts exactly the limits', () => {
  const b = new ByteBudget({ ...DEFAULT_LIMITS, maxEntryBytes: 10, maxTotalBytes: 15 })
  expect(b.totalBytes).toBe(0)
  b.charge('a', 4, 4)
  b.charge('a', 10, 6)
  b.charge('b', 5, 5)
  expect(b.totalBytes).toBe(15)
  expect(() => b.charge('b', 6, 1)).toThrow(
    expect.objectContaining({ code: 'LIMIT_EXCEEDED', limit: 'maxTotalBytes', part: 'b' }),
  )
})

it('throws a DocError that names the limit and the part, the entry limit first', () => {
  const b = new ByteBudget({ ...DEFAULT_LIMITS, maxEntryBytes: 10, maxTotalBytes: 15 })
  let err: unknown
  try {
    b.charge('ppt/slides/slide1.xml', 20, 20) // over both limits
  } catch (e) {
    err = e
  }
  expect(err).toBeInstanceOf(DocError)
  expect(err).toMatchObject({ name: 'DocError', code: 'LIMIT_EXCEEDED', limit: 'maxEntryBytes' })
  expect((err as DocError).message).toContain('maxEntryBytes (10 bytes)')
  expect((err as DocError).message).toContain('ppt/slides/slide1.xml')
  const c = new ByteBudget({ ...DEFAULT_LIMITS, maxTotalBytes: 15 })
  expect(() => c.charge('b', 16, 16)).toThrow('maxTotalBytes (15 bytes)')
})

it('treats Infinity limits as unlimited', () => {
  const b = new ByteBudget({ ...DEFAULT_LIMITS, maxEntryBytes: Infinity, maxTotalBytes: Infinity })
  b.charge('a', 2 ** 53, 2 ** 53)
  b.charge('b', 2 ** 53, 2 ** 53)
  expect(b.totalBytes).toBe(2 ** 54)
})
