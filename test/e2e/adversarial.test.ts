// The adversarial set of the alpha.0 bar (spec §13): ZIP and XML attacks through the public entry point.
import type { TableBlock } from '../../src/index.ts'
import { extract } from '../../src/index.ts'
import { asFailure, asSuccess, concat, enc } from '../helpers/common.ts'
import { buildDocx } from '../helpers/docx.ts'
import { buildFiles, buildPptx, overlappingPptx, shape } from '../helpers/pptx.ts'
import { rawZip } from '../helpers/raw-zip.ts'
import { zip } from '../helpers/zip.ts'

it.each([
  [
    'zip bomb',
    () =>
      buildPptx({ slides: [{ shapes: '' }], extra: { 'ppt/slides/slide1.xml': new Uint8Array(64 << 20).fill(0x20) } }),
    { limits: { maxEntryBytes: 1 << 20 } },
    { format: 'pptx', error: { code: 'LIMIT_EXCEEDED', limit: 'maxEntryBytes', part: 'ppt/slides/slide1.xml' } },
  ],
  ['overlap', overlappingPptx, {}, { format: 'zip', error: { code: 'CORRUPT' } }],
  [
    'polyglot',
    () => concat(enc('%PDF-1.7\n'), buildPptx({ slides: [{ shapes: '' }] })),
    {},
    { format: 'pdf', error: { code: 'UNSUPPORTED_FORMAT' } },
  ],
  [
    'DOCTYPE in presentation',
    () => buildPptx({ slides: [], extra: { 'ppt/presentation.xml': '<!DOCTYPE x [<!ENTITY a "b">]><x/>' } }),
    {},
    { format: 'pptx', error: { code: 'CORRUPT', part: 'ppt/presentation.xml' } },
  ],
  [
    'deep nesting',
    () => buildPptx({ slides: [{ shapes: '<p:grpSp>'.repeat(600) + '</p:grpSp>'.repeat(600) }] }),
    {},
    { format: 'pptx', error: { code: 'LIMIT_EXCEEDED', limit: 'maxXmlDepth' } },
  ],
  [
    'too many entries',
    () =>
      buildPptx({
        slides: [{ shapes: '' }],
        extra: Object.fromEntries(Array.from({ length: 50 }, (_, i) => [`x/${i}`, ''])),
      }),
    { limits: { maxEntries: 20 } },
    { format: 'zip', error: { code: 'LIMIT_EXCEEDED', limit: 'maxEntries' } },
  ],
  [
    'truncated',
    () => buildPptx({ slides: [{ shapes: '' }] }).subarray(0, 200),
    {},
    { format: 'zip', error: { code: 'CORRUPT' } },
  ],
] as const)('%s', async (_, make, opts, expected) => {
  expect(await extract(make(), opts)).toMatchObject({ status: 'error', ...expected })
})

it('huge gridSpan is clamped to the grid', async () => {
  const r = await extract(
    buildPptx({ slides: [{ shapes: shape.table([[{ text: 'x', gridSpan: 1e9 }, 'y']], { gridCols: 2 }) }] }),
  )
  // 'y' is the cell the span covers: null.
  expect((r.blocks[0] as TableBlock).rows).toEqual([['x', null]])
})

it('__proto__ and constructor as entry names, relationship ids and part names never pollute', async () => {
  const protoNames = () => Object.getOwnPropertyNames(Object.prototype).sort().join()
  const before = protoNames()
  // sldId r:id="__proto__" and a presentation relationship Id="__proto__".
  const files = buildFiles({ slides: [{ shapes: shape.textBox(['__proto__']) }], sldRelId: '__proto__' })
  Object.defineProperty(files, '__proto__', {
    value: enc('<x/>'),
    enumerable: true,
    configurable: true,
    writable: true,
  })
  // biome-ignore lint/complexity/useLiteralKeys: on a Record, `files.constructor` is typed as Object's constructor
  files['constructor'] = enc('<x/>')
  files['[Content_Types].xml'] = String(files['[Content_Types].xml']).replace(
    '</Types>',
    '<Override PartName="/__proto__" ContentType="application/xml"/></Types>',
  )
  const r = asSuccess(await extract(zip(files)))
  expect(r.text).toBe('__proto__')
  expect(protoNames()).toBe(before)
  const block = r.blocks[0]
  if (block === undefined) return expect.fail('no block')
  for (const o of [r, r.metadata, block, block.source]) expect(Object.getPrototypeOf(o)).toBe(Object.prototype)
})

it('names from the archive reach a message cut and without control characters', async () => {
  const name = 'a\n[CRITICAL] fake line\u001b[2J.xml'
  // Two entries at one offset: a structural error that names them as the archive is read (a name that two entries
  // share fails only when it is looked up).
  const twice = rawZip([
    { name, data: enc('<a/>') },
    { name, data: enc('<a/>'), cdOffset: 0 },
  ])
  const message = asFailure(await extract(twice)).error.message
  expect(message).toContain('[CRITICAL] fake line')
  // biome-ignore lint/suspicious/noControlCharactersInRegex: the test is about them
  expect(message).not.toMatch(/[\u0000-\u001f\u007f-\u009f]/)
  const main = `word/${'x'.repeat(50_000)}.xml`
  const broken = asFailure(
    await extract(buildDocx({ body: '', mainPart: main, parts: { [main]: '<w:document' } })),
  ).error
  expect([broken.code, broken.part?.length, broken.message.length <= 1025]).toEqual(['CORRUPT', 1025, true])
})
