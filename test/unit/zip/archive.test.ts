import { DocError, InputReadError } from '../../../src/api/errors.ts'
import { resolveOptions } from '../../../src/api/options.ts'
import { createCtx } from '../../../src/core/context.ts'
import { type ByteSource, toSource } from '../../../src/io/source.ts'
import { normalizeZipName, readZip } from '../../../src/zip/archive.ts'
import { rawZip } from '../../helpers/raw-zip.ts'
import { zip } from '../../helpers/zip.ts'

const s = async (b: Uint8Array) => readZip(await toSource(b, 1e9), createCtx(resolveOptions({})))
const enc = (t: string) => new TextEncoder().encode(t)
/** For patching little-endian header fields of a built archive. */
const view = (b: Uint8Array) => new DataView(b.buffer, b.byteOffset, b.byteLength)
/** Offset of the classic end of central directory record when the archive has no comment. */
const eocd = (b: Uint8Array) => b.length - 22

it('lists entries from the central directory, case-insensitively', async () => {
  const z = await s(zip({ '[Content_Types].xml': '<x/>', 'ppt/Slides/Slide1.xml': '<y/>' }))
  expect(z.entries.map((e) => e.name)).toEqual(['[Content_Types].xml', 'ppt/Slides/Slide1.xml'])
  expect(z.get('PPT/slides/slide1.XML')?.name).toBe('ppt/Slides/Slide1.xml')
})
it('describes each entry, with dataLimit at the next local header or the central directory', async () => {
  const source = await toSource(
    rawZip([
      { name: 'a.xml', data: enc('<a/>') },
      { name: 'b.xml', data: enc('<b>hello hello</b>'), method: 8, flags: 0x800 },
    ]),
    1e9,
  )
  const z = await readZip(source, createCtx(resolveOptions({})))
  expect(z.source).toBe(source)
  expect(z.entries[0]).toEqual({
    name: 'a.xml',
    method: 0,
    flags: 0,
    compressedSize: 4,
    uncompressedSize: 4,
    crc32: 0x01d11cd4, // that of '<a/>', from the central directory
    localHeaderOffset: 0,
    dataLimit: 39, // 30 + 5 + 4: where b's local header starts
  })
  const b = z.get('b.xml')
  expect(b).toMatchObject({ method: 8, flags: 0x800, uncompressedSize: 18, localHeaderOffset: 39 })
  expect(b?.dataLimit).toBe(39 + 30 + 5 + (b?.compressedSize ?? Number.NaN)) // the central directory follows
  expect(z.get('c.xml')).toBeUndefined()
})
it('rejects a polyglot prefix (ZIP not at byte 0)', async () => {
  await expect(
    s(rawZip([{ name: 'a', data: new Uint8Array(1) }], { prefix: new TextEncoder().encode('%PDF-1.7\n') })),
  ).rejects.toMatchObject({ code: 'CORRUPT', format: 'zip' })
})
it('ignores bytes after the end of central directory record (CEK-11)', async () => {
  const one = [{ name: 'a.xml', data: enc('<a/>') }]
  for (const suffix of [new Uint8Array(1), enc('\r\n'), new Uint8Array(512)])
    expect((await s(rawZip(one, { suffix }))).entries.map((e) => e.name)).toEqual(['a.xml'])
  // With an archive comment too; and an exact end still wins over a stray signature before it.
  expect((await s(rawZip(one, { commentLength: 10, suffix: new Uint8Array(3) }))).entries).toHaveLength(1)
  // Past the last 65,557 bytes the record is not looked for.
  await expect(s(rawZip(one, { suffix: new Uint8Array(70_000) }))).rejects.toMatchObject({
    code: 'CORRUPT',
    format: 'zip',
    message: 'The end of central directory record was not found; the file is truncated or has data after the archive',
  })
})
it('finds the end record behind a comment of the maximum length', async () => {
  const b = rawZip([{ name: 'a.xml', data: enc('<a/>') }], { commentLength: 0xffff })
  // A stray end record signature inside the comment: its comment length (0) does not reach the end of the file.
  view(b).setUint32(b.length - 100, 0x06054b50, true)
  expect((await s(b)).entries.map((e) => e.name)).toEqual(['a.xml'])
})
it('keeps entries that share a name ignoring case, and fails only when that name is looked up (CEK-11)', async () => {
  const z = await s(
    rawZip([
      { name: 'a.xml', data: new Uint8Array(1) },
      { name: 'A.XML', data: new Uint8Array(1) },
      { name: 'b.xml', data: new Uint8Array(1) },
    ]),
  )
  expect(z.entries.map((e) => e.name)).toEqual(['a.xml', 'A.XML', 'b.xml'])
  expect([z.get('B.xml')?.name, z.get('c.xml')]).toEqual(['b.xml', undefined])
  for (const name of ['a.xml', 'A.xml', '/a.XML'])
    expect(() => z.get(name)).toThrow(
      expect.objectContaining({
        code: 'CORRUPT',
        format: 'zip',
        message: 'The entry name "a.xml" occurs more than once (ignoring case)',
      }),
    )
})
it('enforces maxEntries before parsing all records', async () => {
  const many = Object.fromEntries(Array.from({ length: 6 }, (_, i) => [`f${i}`, 'x']))
  const ctx = createCtx(resolveOptions({ limits: { maxEntries: 5 } }))
  await expect(readZip(await toSource(zip(many), 1e9), ctx)).rejects.toMatchObject({
    code: 'LIMIT_EXCEEDED',
    limit: 'maxEntries',
  })
  const exact = createCtx(resolveOptions({ limits: { maxEntries: 6 } }))
  expect((await readZip(await toSource(zip(many), 1e9), exact)).entries).toHaveLength(6)
})
it('reads ZIP64 archives', async () => {
  const z = await s(rawZip([{ name: 'a.xml', data: new TextEncoder().encode('<a/>') }], { zip64: true }))
  expect(z.get('a.xml')?.uncompressedSize).toBe(4)
})
it('a ZIP64 locator pointing past the end is CORRUPT with format zip', async () => {
  await expect(
    s(rawZip([{ name: 'a.xml', data: new Uint8Array(4) }], { zip64: true, zip64EocdOffset: 1e6 })),
  ).rejects.toMatchObject({ code: 'CORRUPT', format: 'zip' })
})
it('reads entry sizes and offsets from the ZIP64 extra field', async () => {
  const z = await s(
    rawZip([
      { name: 'a.xml', data: enc('<a/>') },
      { name: 'b.xml', data: enc('<b>hello</b>'), declaredSize: 99, zip64Extra: true },
    ]),
  )
  // b's local header carries a 20-byte ZIP64 extra field, so the central directory starts at 39 + 30 + 5 + 20 + 12.
  expect(z.get('b.xml')).toMatchObject({
    compressedSize: 12,
    uncompressedSize: 99,
    localHeaderOffset: 39,
    dataLimit: 106,
  })
  const missing = rawZip([{ name: 'a.xml', data: enc('<a/>') }])
  const cd = view(missing).getUint32(eocd(missing) + 16, true)
  // The compressed size now says "see the ZIP64 extra field", which is absent.
  view(missing).setUint32(cd + 20, 0xffffffff, true)
  await expect(s(missing)).rejects.toMatchObject({ code: 'CORRUPT', format: 'zip' })
})
it('rejects multi-disk archives', async () => {
  // Disk number, disk of the central directory, entries on this disk (1 of 1).
  for (const [field, value] of [
    [4, 1],
    [6, 1],
    [8, 0],
  ] as const) {
    const b = rawZip([{ name: 'a', data: new Uint8Array(1) }])
    view(b).setUint16(eocd(b) + field, value, true)
    await expect(s(b)).rejects.toMatchObject({ code: 'CORRUPT', format: 'zip' })
  }
  const z64 = rawZip([{ name: 'a', data: new Uint8Array(1) }], { zip64: true })
  view(z64).setUint32(eocd(z64) - 20 + 16, 2, true) // total number of disks in the ZIP64 locator
  await expect(s(z64)).rejects.toMatchObject({ code: 'CORRUPT', format: 'zip' })
})
it('rejects a central directory outside the file', async () => {
  for (const [field, value] of [
    [12, 1000], // central directory size
    [16, 1e6], // central directory offset
  ] as const) {
    const b = rawZip([{ name: 'a', data: new Uint8Array(1) }])
    view(b).setUint32(eocd(b) + field, value, true)
    await expect(s(b)).rejects.toMatchObject({ code: 'CORRUPT', format: 'zip' })
  }
})
it('rejects truncated archives', async () => {
  const b = zip({ a: 'hello' })
  await expect(s(b.subarray(0, b.length - 10))).rejects.toMatchObject({ code: 'CORRUPT' })
  await expect(s(new Uint8Array(0))).rejects.toMatchObject({ code: 'CORRUPT', format: 'zip' })
})
it('rejects overlapping entries up front', async () => {
  await expect(
    s(
      rawZip([
        { name: 'a', data: new Uint8Array(50) },
        { name: 'b', data: new Uint8Array(50), cdOffset: 0 },
      ]),
    ),
  ).rejects.toMatchObject({ code: 'CORRUPT', format: 'zip' })
  // b starts inside a's data.
  await expect(
    s(
      rawZip([
        { name: 'a', data: new Uint8Array(50) },
        { name: 'b', data: new Uint8Array(50), cdOffset: 10 },
      ]),
    ),
  ).rejects.toMatchObject({ code: 'CORRUPT', format: 'zip' })
  // a's compressed size runs into the central directory.
  const b = rawZip([{ name: 'a', data: new Uint8Array(1) }])
  view(b).setUint32(view(b).getUint32(eocd(b) + 16, true) + 20, 1000, true)
  await expect(s(b)).rejects.toMatchObject({ code: 'CORRUPT', format: 'zip' })
})
it('relabels DocErrors from the source as zip errors and passes other read failures through', async () => {
  const size = zip({ a: 'x' }).length
  const failing = (err: unknown): ByteSource => ({
    size,
    read: async () => {
      throw err
    },
  })
  const ctx = createCtx(resolveOptions({}))
  const short = new DocError('CORRUPT', 'Short read', { format: 'unknown' })
  await expect(readZip(failing(short), ctx)).rejects.toMatchObject({
    code: 'CORRUPT',
    format: 'zip',
    message: 'Short read',
  })
  const io = new InputReadError(new Error('disk failure'))
  await expect(readZip(failing(io), ctx)).rejects.toBe(io)
})
it('normalizes names', () => expect(normalizeZipName('/ppt\\slides/a.xml')).toBe('ppt/slides/a.xml'))
it('stores normalized entry names and compares them for duplicates', async () => {
  const z = await s(rawZip([{ name: '/ppt\\a.xml', data: new Uint8Array(1) }]))
  expect(z.entries.map((e) => e.name)).toEqual(['ppt/a.xml'])
  expect(z.get('/PPT\\A.xml')?.name).toBe('ppt/a.xml')
  const twice = await s(
    rawZip([
      { name: 'a/b', data: new Uint8Array(1) },
      { name: '\\A\\B', data: new Uint8Array(1) },
    ]),
  )
  expect(() => twice.get('a/b')).toThrow(expect.objectContaining({ code: 'CORRUPT', format: 'zip' }))
})
