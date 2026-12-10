import { DocError, ExtractError, InputReadError } from '../../../src/api/errors.ts'

it('ExtractError mirrors the failure and keeps cause out of JSON', () => {
  const cause = new Error('boom')
  const error = { code: 'INTERNAL' as const, message: 'x', part: 'ppt/slides/slide1.xml' }
  Object.defineProperty(error, 'cause', { value: cause, enumerable: false })
  const e = new ExtractError({
    status: 'error',
    format: 'pptx',
    error,
    text: '',
    blocks: [],
    metadata: {},
    warnings: [],
    version: 1,
  })
  expect(e).toBeInstanceOf(Error)
  expect([e.name, e.code, e.format, e.part, e.message]).toEqual([
    'ExtractError',
    'INTERNAL',
    'pptx',
    'ppt/slides/slide1.xml',
    'x',
  ])
  expect(e.cause).toBe(cause)
  expect(Object.getOwnPropertyDescriptor(e, 'cause')?.enumerable).toBe(false)
  expect(Object.keys(e)).not.toContain('cause')
})

it('ExtractError carries limit and leaves absent fields absent', () => {
  const failure = {
    status: 'error' as const,
    format: 'unknown' as const,
    error: { code: 'LIMIT_EXCEEDED' as const, message: 'too big', limit: 'maxInputBytes' as const },
    text: '' as const,
    blocks: [] as [],
    metadata: {},
    warnings: [],
    version: 1,
  }
  const e = new ExtractError(failure)
  expect(e.limit).toBe('maxInputBytes')
  expect('part' in e).toBe(false)
  expect('cause' in e).toBe(false)
  expect(JSON.parse(JSON.stringify(e))).toEqual({
    name: 'ExtractError',
    code: 'LIMIT_EXCEEDED',
    format: 'unknown',
    limit: 'maxInputBytes',
  })
  expect(String(e.stack)).toMatch(/^ExtractError: too big/)
})

it('DocError keeps the given details only', () => {
  const cause = new Error('inner')
  const e = new DocError('CORRUPT', 'bad xml', { part: 'a.xml', format: 'zip', cause })
  expect(e).toBeInstanceOf(Error)
  expect(e).toMatchObject({ name: 'DocError', code: 'CORRUPT', message: 'bad xml', part: 'a.xml', format: 'zip' })
  expect(e.cause).toBe(cause)
  const bare = new DocError('LIMIT_EXCEEDED', 'deep', { limit: 'maxXmlDepth' })
  expect(bare.limit).toBe('maxXmlDepth')
  expect(['part', 'format', 'cause'].filter((k) => k in bare)).toEqual([])
})

it('InputReadError wraps the original I/O failure', () => {
  const original = new Error('connection reset')
  const e = new InputReadError(original)
  expect(e).toBeInstanceOf(Error)
  expect(e.name).toBe('InputReadError')
  expect(e.original).toBe(original)
  expect(e.cause).toBe(original)
})
