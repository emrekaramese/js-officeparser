import { join } from 'node:path'
import { DEFAULT_LIMITS } from '../../../src/api/limits.ts'
import {
  checkExtension,
  checkMaxBytes,
  DEFAULT_MAX_BYTES,
  isConvertibleFormat,
  isOfficeFormat,
  isRecord,
  isSignal,
  resolveLibreOfficeOptions,
  resolveSofficePath,
} from '../../../src/libreoffice/options.ts'

it('fills the defaults of roadmap §4.4', () => {
  expect(resolveLibreOfficeOptions(undefined)).toEqual({
    path: undefined,
    timeoutMs: 120_000,
    concurrency: 1,
    maxQueue: 16,
    tempDir: undefined,
    mode: 'always',
  })
  const given = { path: '/x/soffice', timeoutMs: 5, concurrency: 2, maxQueue: 0, tempDir: '/t', mode: 'fallback' }
  expect(resolveLibreOfficeOptions(given)).toEqual(given)
  // Every key is present, in this order, even when undefined: the README test of Task 15 reads them.
  expect(Object.keys(resolveLibreOfficeOptions(undefined))).toEqual([
    'path',
    'timeoutMs',
    'concurrency',
    'maxQueue',
    'tempDir',
    'mode',
  ])
})
it('makes a relative tempDir absolute, since soffice runs in the conversion folder', () => {
  expect(resolveLibreOfficeOptions({ tempDir: 'tmp' }).tempDir).toBe(join(process.cwd(), 'tmp'))
})
it.each([[null], [42], ['soffice'], [[]]])('rejects %j as options with a TypeError', (o) => {
  expect(() => resolveLibreOfficeOptions(o)).toThrow(TypeError)
})
it.each([
  [{ path: '' }, TypeError],
  [{ path: 1 }, TypeError],
  [{ tempDir: '' }, TypeError],
  [{ timeoutMs: '5' }, TypeError],
  [{ timeoutMs: 0 }, RangeError],
  [{ timeoutMs: 1.5 }, RangeError],
  [{ timeoutMs: 2 ** 31 }, RangeError],
  [{ concurrency: 0 }, RangeError],
  [{ concurrency: Infinity }, RangeError],
  [{ maxQueue: -1 }, RangeError],
  [{ mode: 'sometimes' }, RangeError],
  [{ mode: 1 }, TypeError],
])('rejects %j', (o, E) => {
  expect(() => resolveLibreOfficeOptions(o)).toThrow(E)
})
it('defaults maxBytes to DEFAULT_LIMITS.maxInputBytes without importing the core at run time', () => {
  expect(DEFAULT_MAX_BYTES).toBe(DEFAULT_LIMITS.maxInputBytes)
})
it('resolves a relative soffice path against the working directory, keeps bare names and absolute paths', () => {
  expect(resolveSofficePath('bin/soffice')).toBe(join(process.cwd(), 'bin/soffice'))
  expect(resolveSofficePath('soffice')).toBe('soffice')
  expect(resolveSofficePath('/opt/x/soffice')).toBe('/opt/x/soffice')
})
it('accepts short alphanumeric extensions, and maxBytes under the core rule for limits', () => {
  expect([checkExtension(undefined), checkExtension('wps'), checkExtension('Doc2')]).toEqual([undefined, 'wps', 'Doc2'])
  for (const bad of ['', '../x', 'a.b', 'x'.repeat(17), 7]) expect(() => checkExtension(bad)).toThrow(TypeError)
  // The hook gets limits.maxInputBytes as maxBytes, and the core accepts any non-negative number or Infinity.
  expect([checkMaxBytes(0), checkMaxBytes(1), checkMaxBytes(1.5), checkMaxBytes(Infinity)]).toEqual([
    0,
    1,
    1.5,
    Infinity,
  ])
  for (const bad of [-1, Number.NaN]) expect(() => checkMaxBytes(bad)).toThrow(RangeError)
  expect(() => checkMaxBytes('1')).toThrow(TypeError)
  // The messages name the field: options.maxBytes by default, file.maxBytes for the hook's argument.
  expect(() => checkMaxBytes(-1)).toThrow('options.maxBytes must be a non-negative number or Infinity, got -1')
  expect(() => checkMaxBytes('1', 'file.maxBytes')).toThrow('file.maxBytes must be a number, got string')
})

it('tells plain objects, signals and the formats apart, reading own keys only', () => {
  expect([isRecord({}), isRecord(null), isRecord([]), isRecord('x')]).toEqual([true, false, false, false])
  expect([
    isSignal(new AbortController().signal),
    isSignal({}),
    isSignal({ aborted: 'no', addEventListener() {}, removeEventListener() {} }),
    isSignal({ aborted: false, addEventListener() {} }),
  ]).toEqual([true, false, false, false])
  expect(['doc', 'xls', 'ppt', 'xlsb', 'odt', 'ods', 'odp', 'rtf'].every(isConvertibleFormat)).toBe(true)
  expect(['docx', 'xlsx', 'pptx'].every(isOfficeFormat)).toBe(true)
  for (const bad of ['docx', 'pdf', 'toString', '__proto__', 'constructor', 1, undefined])
    expect(isConvertibleFormat(bad)).toBe(false)
  for (const bad of ['doc', 'toString', '__proto__', 'hasOwnProperty', null]) expect(isOfficeFormat(bad)).toBe(false)
})
