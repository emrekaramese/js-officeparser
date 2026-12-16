import { runInNewContext } from 'node:vm'
import { DEFAULT_LIMITS, EDGE_LIMITS, OUTPUT_LIMIT_KEYS, SECURITY_LIMIT_KEYS } from '../../../src/api/limits.ts'
import {
  assertInput,
  DEFAULT_TABLE_TEXT,
  isArrayBuffer,
  isUint8Array,
  resolveOptions,
  typeName,
} from '../../../src/api/options.ts'

it('applies defaults', () => {
  const o = resolveOptions(undefined)
  expect(o.include).toEqual({ notes: true, footnotes: true, headersFooters: true, comments: false, hidden: false })
  expect(o.limits).toEqual(DEFAULT_LIMITS)
  expect(o.onOutputLimit).toBe('truncate')
  expect(o.convertFirst).toBe(false)
})
it('the default table text is tab-separated', () => {
  expect(DEFAULT_TABLE_TEXT).toBe('tab')
})
it('tableText is tab, pipe or csv; absent, it is DEFAULT_TABLE_TEXT', () => {
  expect(resolveOptions(undefined).tableText).toBe(DEFAULT_TABLE_TEXT)
  expect(resolveOptions({ tableText: undefined }).tableText).toBe(DEFAULT_TABLE_TEXT)
  for (const value of ['tab', 'pipe', 'csv'] as const)
    expect(resolveOptions({ tableText: value }).tableText).toBe(value)
  for (const [value, got] of [
    ['tsv', 'string'],
    ['TAB', 'string'],
    ['', 'string'],
    [1, 'number'],
    [null, 'null'],
  ] as const)
    expect(() => resolveOptions({ tableText: value })).toThrow(
      new TypeError(`Option "tableText" must be 'tab', 'pipe' or 'csv', got ${got}`),
    )
})
it('merges partial limits; Infinity means off', () => {
  const o = resolveOptions({ limits: { maxBlocks: Infinity, maxCells: 10 } })
  expect(o.limits.maxBlocks).toBe(Infinity)
  expect(o.limits.maxCells).toBe(10)
  expect(o.limits.maxEntries).toBe(10_000)
})
it.each([
  [{ limits: { maxBlocks: -1 } }, RangeError],
  [{ limits: { maxBlocks: Number.NaN } }, RangeError],
  [{ limits: { nope: 1 } }, TypeError],
  [{ include: { slides: true } }, TypeError],
  [{ include: { hidden: 'yes' } }, TypeError],
  [{ onOutputLimit: 'drop' }, TypeError],
  [{ convert: 'x' }, TypeError],
  [{ convertFirst: 1 }, TypeError],
  [{ inflateRaw: 1 }, TypeError],
  [{ signal: {} }, TypeError],
  [{ signal: { aborted: false, addEventListener() {} } }, TypeError],
  ['opts', TypeError],
])('rejects %j', (o, E) => expect(() => resolveOptions(o)).toThrow(E))
it('pins limit constants', () => {
  expect(DEFAULT_LIMITS).toEqual({
    maxInputBytes: 104857600,
    maxEntries: 10000,
    maxEntryBytes: 134217728,
    maxTotalBytes: 268435456,
    maxOutputChars: 20000000,
    maxBlocks: 1000000,
    maxCells: 5000000,
    maxXmlDepth: 512,
    maxHeldBytes: 67108864,
    maxRows: 2000000,
  })
  expect(EDGE_LIMITS).toEqual({
    maxInputBytes: 16777216,
    maxEntries: 10000,
    maxEntryBytes: 16777216,
    maxTotalBytes: 67108864,
    maxOutputChars: 2000000,
    maxBlocks: 100000,
    maxCells: 500000,
    maxXmlDepth: 512,
    maxHeldBytes: 8388608,
    maxRows: 200000,
  })
  expect(Object.isFrozen(DEFAULT_LIMITS) && Object.isFrozen(EDGE_LIMITS)).toBe(true)
})
it('the README recipe turns every limit off, maxHeldBytes included', () => {
  const unlimited = Object.fromEntries(Object.keys(DEFAULT_LIMITS).map((key) => [key, Infinity]))
  expect(Object.keys(unlimited)).toContain('maxHeldBytes')
  expect(Object.values(resolveOptions({ limits: unlimited }).limits).every((v) => v === Infinity)).toBe(true)
})
it.each([[null], [42], ['path/to/file.pptx'], [new DataView(new ArrayBuffer(1))], [{}]])(
  'assertInput rejects %j',
  (x) => expect(() => assertInput(x)).toThrow(TypeError),
)

it('splits every limit into exactly one of the security and output groups', () => {
  expect([...SECURITY_LIMIT_KEYS, ...OUTPUT_LIMIT_KEYS].sort()).toEqual(Object.keys(DEFAULT_LIMITS).sort())
})

it('treats undefined values as absent at every level', () => {
  const o = resolveOptions({
    signal: undefined,
    include: { notes: undefined, hidden: undefined },
    limits: { maxBlocks: undefined },
    onOutputLimit: undefined,
    convert: undefined,
    convertFirst: undefined,
    inflateRaw: undefined,
    nope: undefined,
  })
  expect(o).toEqual(resolveOptions(undefined))
  expect(resolveOptions({ include: undefined, limits: undefined })).toEqual(resolveOptions(undefined))
})

it('keeps the given values', () => {
  const signal = new AbortController().signal
  const convert = async () => null
  const inflateRaw = (b: Uint8Array) => b
  const o = resolveOptions({
    signal,
    include: { notes: false, comments: true, hidden: true },
    limits: { maxXmlDepth: 0 },
    onOutputLimit: 'error',
    convert,
    convertFirst: true,
    inflateRaw,
  })
  expect(o).toEqual({
    signal,
    include: { notes: false, footnotes: true, headersFooters: true, comments: true, hidden: true },
    limits: { ...DEFAULT_LIMITS, maxXmlDepth: 0 },
    onOutputLimit: 'error',
    convert,
    convertFirst: true,
    inflateRaw,
    tableText: DEFAULT_TABLE_TEXT,
  })
  expect(o.signal).toBe(signal)
})

it('returns fresh objects, never the shared defaults', () => {
  const a = resolveOptions({})
  a.limits.maxBlocks = 1
  a.include.hidden = true
  expect(resolveOptions({}).limits.maxBlocks).toBe(DEFAULT_LIMITS.maxBlocks)
  expect(resolveOptions({}).include.hidden).toBe(false)
})

it.each([[null], [[]], [{ include: null }], [{ limits: [] }], [{ limits: { maxBlocks: '5' } }], [{ signal: null }]])(
  'rejects malformed option objects %j',
  (o) => expect(() => resolveOptions(o)).toThrow(TypeError),
)

it('reads only own properties, so a polluted prototype cannot inject options', () => {
  const inherited = Object.create({ inflateRaw: () => new Uint8Array(), limits: { maxBlocks: 1 } })
  const o = resolveOptions(inherited)
  expect(o.inflateRaw).toBeUndefined()
  expect(o.limits).toEqual(DEFAULT_LIMITS)
})

it.each([
  '{"limits":{"__proto__":1}}',
  '{"limits":{"constructor":1}}',
  '{"include":{"__proto__":true}}',
  '{"include":{"toString":true}}',
])('rejects inherited Object member names used as keys: %s', (json) => {
  expect(() => resolveOptions(JSON.parse(json))).toThrow(TypeError)
})

it('accepts every input kind', () => {
  const bytes = new Uint8Array([1, 2, 3])
  for (const x of [bytes, Buffer.from(bytes), bytes.buffer, new Blob([bytes]), new Blob([bytes]).stream()])
    expect(() => assertInput(x)).not.toThrow()
})

it('needs the Blob members that reading uses', () => {
  expect(() => assertInput({ arrayBuffer: async () => new ArrayBuffer(0), size: 0 })).toThrow(TypeError)
  expect(() => assertInput({ arrayBuffer: async () => new ArrayBuffer(0), size: 0, slice: () => null })).not.toThrow()
  expect(() => assertInput({ getReader: () => null })).not.toThrow()
})

it('rejects a detached (transferred) buffer, or a view of one, with a TypeError', () => {
  const buffer = new ArrayBuffer(8)
  const foreign = runInNewContext('new ArrayBuffer(8)')
  const inputs = [new Uint8Array(8).subarray(2), buffer, Buffer.from(buffer), foreign, new Uint8Array(foreign)]
  const views = inputs.filter((x) => ArrayBuffer.isView(x)).map((x) => x.buffer)
  structuredClone(null, { transfer: [...new Set([buffer, foreign, ...views])] })
  for (const x of inputs)
    expect(() => assertInput(x)).toThrow(new TypeError('The input buffer is detached (it was transferred)'))
  // Empty inputs and shared memory, which cannot be detached, are still accepted.
  for (const x of [new Uint8Array(0), new ArrayBuffer(0), new Uint8Array(new SharedArrayBuffer(4))])
    expect(() => assertInput(x)).not.toThrow()
})

it('explains that file paths are not accepted', () => {
  expect(() => assertInput('report.pptx')).toThrow(/file path/)
})

it('recognizes Uint8Array and ArrayBuffer by brand, from any realm', () => {
  expect(isUint8Array(new Uint8Array(1))).toBe(true)
  expect(isUint8Array(Buffer.alloc(1))).toBe(true)
  expect(isUint8Array(runInNewContext('new Uint8Array(1)'))).toBe(true)
  for (const x of [
    new Uint8ClampedArray(1),
    new Int8Array(1),
    new DataView(new ArrayBuffer(1)),
    [1],
    new ArrayBuffer(1),
  ])
    expect(isUint8Array(x)).toBe(false)
  expect(isArrayBuffer(new ArrayBuffer(1))).toBe(true)
  expect(isArrayBuffer(runInNewContext('new ArrayBuffer(1)'))).toBe(true)
  for (const x of [new SharedArrayBuffer(1), new Uint8Array(1), {}]) expect(isArrayBuffer(x)).toBe(false)
})
it('names the type of a value for error messages', () => {
  const values = [null, undefined, 1, 'x', 1n, () => {}, {}, [], new Map(), new Uint16Array(1), runInNewContext('[]')]
  expect(values.map(typeName)).toEqual([
    'null',
    'undefined',
    'number',
    'string',
    'bigint',
    'function',
    'Object',
    'Array',
    'Map',
    'Uint16Array',
    'Array',
  ])
})
