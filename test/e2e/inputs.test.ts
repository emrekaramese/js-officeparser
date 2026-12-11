// Every accepted input kind through the public entry points (spec §6 Input): a Uint8Array over shared memory reads
// like any other; a transferred (detached) buffer is a wrong input.
import { detectFormat, extract, extractText } from '../../src/index.ts'
import { extract as extractPptx, extractText as extractPptxText } from '../../src/pptx.ts'
import { buildPptx, shape } from '../helpers/pptx.ts'

it.each([
  ['deflated', 6],
  ['stored', 0],
] as const)('a Uint8Array over a SharedArrayBuffer reads like the same bytes (%s deck)', async (_, level) => {
  const bytes = buildPptx({ slides: [{ shapes: shape.title('Hello SAB') + shape.body(['shared']) }], level })
  const shared = new Uint8Array(new SharedArrayBuffer(bytes.length + 10)).subarray(5, 5 + bytes.length)
  shared.set(bytes)
  const plain = await extract(bytes)
  expect([plain.status, plain.text]).toEqual(['ok', 'Hello SAB\n\nshared'])
  expect(await extract(shared)).toEqual(plain)
  expect(await extractPptx(shared)).toEqual(plain)
  expect(await extractText(shared)).toBe(plain.text)
  expect(await detectFormat(shared)).toBe('pptx')
  expect(shared).toEqual(bytes) // never modified
})

describe('a detached (transferred) buffer is a wrong input: a TypeError, never a result', () => {
  /** A deck whose buffer was transferred, as postMessage(bytes, [bytes.buffer]) does. */
  const detached = () => {
    const bytes = buildPptx({ slides: [{ shapes: shape.title('gone') }] })
    const buffer = bytes.buffer as ArrayBuffer
    structuredClone(buffer, { transfer: [buffer] })
    return { bytes, buffer }
  }
  it.each([
    ['Uint8Array', () => detached().bytes],
    ['ArrayBuffer', () => detached().buffer],
  ])('%s', async (_, make) => {
    const message = 'The input buffer is detached (it was transferred)'
    for (const call of [extract, extractText, extractPptx, extractPptxText, detectFormat])
      await expect(call(make())).rejects.toThrow(new TypeError(message))
  })
})
