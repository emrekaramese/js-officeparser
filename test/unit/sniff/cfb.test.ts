import { DocError, InputReadError } from '../../../src/api/errors.ts'
import { resolveOptions } from '../../../src/api/options.ts'
import type { ExtractOptions } from '../../../src/api/types.ts'
import { createCtx } from '../../../src/core/context.ts'
import { type ByteSource, toSource } from '../../../src/io/source.ts'
import { classifyCfb, openCfb } from '../../../src/sniff/cfb.ts'
import {
  cfb,
  classify2,
  corruptDirChainIntoCycle,
  corruptFatIntoCycle,
  currentUser,
  dirEntryOffset,
  ENDOFCHAIN,
  FREESECT,
  fatGet,
  fatSet,
  fib,
  findDirEntry,
  xlsWb,
} from '../../helpers/cfb.ts'

const classify = async (streams: Record<string, Uint8Array>) =>
  classifyCfb(await openCfb(await toSource(cfb(streams), 1e9), createCtx(resolveOptions({}))), true)
const open = async (b: Uint8Array, opts: ExtractOptions = {}) =>
  openCfb(await toSource(b, 1e9), createCtx(resolveOptions(opts)))
const le = (b: Uint8Array) => new DataView(b.buffer, b.byteOffset, b.byteLength)
const CORRUPT = { code: 'CORRUPT', format: 'cfb' }
/** Start sector of the directory entry named `name`. */
const startOf = (b: Uint8Array, name: string) => le(b).getUint32(findDirEntry(b, name) + 0x74, true)
const two = () => cfb({ a: new Uint8Array(3), b: new Uint8Array(3) })
/** two(), with `f` applied to directory entry `id` (0 root, 1 'a', 2 'b', 3 unused). */
const entry = (id: number, f: (v: DataView, at: number) => void) => () => {
  const b = two()
  f(le(b), dirEntryOffset(b, id))
  return b
}

it.each([
  [
    { EncryptionInfo: new Uint8Array(10), EncryptedPackage: new Uint8Array(10) },
    { format: 'encrypted-ooxml', encrypted: true },
  ],
  [{ WordDocument: fib(false) }, { format: 'doc', encrypted: false }],
  [{ WordDocument: fib(true) }, { format: 'doc', encrypted: true }],
  [{ Workbook: xlsWb(false) }, { format: 'xls', encrypted: false }],
  [{ Book: xlsWb(true) }, { format: 'xls', encrypted: true }],
  [
    { 'PowerPoint Document': new Uint8Array(10), 'Current User': currentUser(0xe391c05f) },
    { format: 'ppt', encrypted: false },
  ],
  [
    { 'PowerPoint Document': new Uint8Array(10), 'Current User': currentUser(0xf3d1c4df) },
    { format: 'ppt', encrypted: true },
  ],
  [{ Other: new Uint8Array(3) }, { format: 'cfb', encrypted: false }],
])('classifies %#', async (streams, expected) => expect(await classify(streams)).toEqual(expected))
it('reads mini-stream and regular streams', async () => {
  const f = await openCfb(
    await toSource(cfb({ small: new Uint8Array([1, 2, 3]), big: new Uint8Array(5000).fill(7) }), 1e9),
    createCtx(resolveOptions({})),
  )
  expect([...((await f.readStream('SMALL', 10)) ?? [])]).toEqual([1, 2, 3])
  expect((await f.readStream('big', 100))?.every((x) => x === 7)).toBe(true)
})
it('rejects FAT cycles as CORRUPT when the stream is read', async () => {
  const b = cfb({ big: new Uint8Array(5000) })
  corruptFatIntoCycle(b)
  const f = await openCfb(await toSource(b, 1e9), createCtx(resolveOptions({})))
  await expect(f.readStream('big', 5000)).rejects.toMatchObject({ code: 'CORRUPT', format: 'cfb' })
})
it('rejects a directory chain that loops back on itself', async () => {
  const b = cfb({ a: new Uint8Array(3) })
  corruptDirChainIntoCycle(b)
  await expect(classify2(b)).rejects.toMatchObject({ code: 'CORRUPT', format: 'cfb' })
})
it('without checkEncryption only directory names are used', async () => {
  const f = await openCfb(await toSource(cfb({ WordDocument: fib(true) }), 1e9), createCtx(resolveOptions({})))
  expect(await classifyCfb(f, false)).toEqual({ format: 'doc', encrypted: false })
})

describe('classification details', () => {
  it.each([
    ['names match case-insensitively', { worddocument: fib(true) }, { format: 'doc', encrypted: true }],
    [
      'a FIB too short for the flag',
      { WordDocument: new Uint8Array(11).fill(0xff) },
      { format: 'doc', encrypted: false },
    ],
    ['a Workbook not starting with BOF', { Workbook: xlsWb(true).subarray(4) }, { format: 'xls', encrypted: false }],
    ['a Workbook ending after BOF', { Workbook: xlsWb(true).subarray(0, 21) }, { format: 'xls', encrypted: false }],
    ['Workbook wins over Book', { Book: xlsWb(true), Workbook: xlsWb(false) }, { format: 'xls', encrypted: false }],
    [
      'BOF, WRITEPROT, FILEPASS (passwords to open and to modify)',
      { Workbook: xlsWb(true, 'before') },
      { format: 'xls', encrypted: true },
    ],
    ['BOF, FILEPASS, WRITEPROT', { Workbook: xlsWb(true, 'after') }, { format: 'xls', encrypted: true }],
    [
      'BOF, WRITEPROT and no FILEPASS (a password to modify only)',
      { Workbook: xlsWb(false, 'before') },
      { format: 'xls', encrypted: false },
    ],
    [
      'a Workbook ending after WRITEPROT',
      { Workbook: xlsWb(true, 'before').subarray(0, 25) },
      { format: 'xls', encrypted: false },
    ],
    [
      'an EncryptedSummary stream',
      { 'PowerPoint Document': new Uint8Array(10), EncryptedSummary: new Uint8Array(4) },
      { format: 'ppt', encrypted: true },
    ],
    ['a ppt without Current User', { 'PowerPoint Document': new Uint8Array(10) }, { format: 'ppt', encrypted: false }],
    [
      'a Current User too short for the token',
      { 'PowerPoint Document': new Uint8Array(10), 'Current User': currentUser(0xf3d1c4df).subarray(0, 15) },
      { format: 'ppt', encrypted: false },
    ],
    [
      'the Current User stream named without its space, as spec §8.5 spells it',
      { 'PowerPoint Document': new Uint8Array(10), CurrentUser: currentUser(0xf3d1c4df) },
      { format: 'ppt', encrypted: true },
    ],
    [
      'the Current User stream name, matched case-insensitively',
      { 'PowerPoint Document': new Uint8Array(10), 'CURRENT USER': currentUser(0xf3d1c4df) },
      { format: 'ppt', encrypted: true },
    ],
    [
      'EncryptedPackage before every other name',
      { WordDocument: fib(false), EncryptedPackage: new Uint8Array(1) },
      { format: 'encrypted-ooxml', encrypted: true },
    ],
  ])('%s', async (_, streams, expected) => expect(await classify(streams)).toEqual(expected))

  it.each([
    [
      { EncryptedPackage: new Uint8Array(10), Workbook: xlsWb(true) },
      { format: 'encrypted-ooxml', encrypted: true },
    ],
    [{ Workbook: xlsWb(true) }, { format: 'xls', encrypted: false }],
    [
      { 'PowerPoint Document': new Uint8Array(10), EncryptedSummary: new Uint8Array(4) },
      { format: 'ppt', encrypted: false },
    ],
  ])('reads no stream without checkEncryption %#', async (streams, expected) => {
    const f = await open(cfb(streams))
    const readStream = vi.spyOn(f, 'readStream')
    expect(await classifyCfb(f, false)).toEqual(expected)
    expect(readStream).not.toHaveBeenCalled()
  })
})

describe('streams', () => {
  it('lists the root entries in tree order and returns copies of at most maxBytes', async () => {
    const b = cfb({ small: new Uint8Array([1, 2, 3]), big: new Uint8Array(5000).fill(7), empty: new Uint8Array(0) })
    const f = await open(b)
    expect(f.names).toEqual(['small', 'big', 'empty'])
    const big = await f.readStream('big', 600)
    expect(big).toEqual(new Uint8Array(600).fill(7))
    big?.fill(0)
    expect(await f.readStream('big', 600)).toEqual(new Uint8Array(600).fill(7))
    expect(await f.readStream('big', 1e9)).toEqual(new Uint8Array(5000).fill(7))
    expect(await f.readStream('empty', 10)).toEqual(new Uint8Array(0))
    expect(await f.readStream('small', 0)).toEqual(new Uint8Array(0))
    expect(await f.readStream('missing', 10)).toBeUndefined()
  })
  it('lists a storage but does not read it as a stream', async () => {
    const b = cfb({ big: new Uint8Array(5000), a: new Uint8Array(3) })
    b[findDirEntry(b, 'big') + 0x42] = 1 // storage
    const f = await open(b)
    expect(f.names).toEqual(['big', 'a'])
    expect(await f.readStream('big', 10)).toBeUndefined()
  })
  it('reads version 4 files (4096-byte sectors)', async () => {
    const small = Uint8Array.from({ length: 300 }, (_, i) => i & 0xff)
    const big = Uint8Array.from({ length: 9000 }, (_, i) => (i * 7) & 0xff)
    const f = await open(cfb({ small, big }, { version: 4 }))
    expect(await f.readStream('small', 1e9)).toEqual(small)
    expect(await f.readStream('big', 1e9)).toEqual(big)
  })
  it('reads a mini stream that spans several sectors and streams in a different order', async () => {
    const parts = Array.from({ length: 12 }, (_, i) => new Uint8Array(100 + i * 37).fill(i + 1))
    const f = await open(cfb(Object.fromEntries(parts.map((p, i) => [`s${i}`, p]))))
    for (let i = parts.length - 1; i >= 0; i--) expect(await f.readStream(`S${i}`, 1e9)).toEqual(parts[i])
  })
  it('reads FAT sectors listed in DIFAT sectors', async () => {
    // 7.2 MB needs more than the 109 FAT sectors the header can list. Each sector holds its own index, so a
    // misread FAT entry shows up as wrong bytes.
    const big = Uint8Array.from({ length: 7_200_000 }, (_, i) => (i >> 9) & 0xff)
    const b = cfb({ big })
    expect(le(b).getUint32(0x48, true)).toBe(1)
    const read = await (await open(b)).readStream('big', 1e9)
    expect(read && Buffer.compare(read, big)).toBe(0)
  })
  it('returns a prefix even when the rest of the chain is broken', async () => {
    const b = cfb({ big: new Uint8Array(5000).fill(3) })
    fatSet(b, startOf(b, 'big'), ENDOFCHAIN)
    const f = await open(b)
    expect(await f.readStream('big', 512)).toEqual(new Uint8Array(512).fill(3))
    await expect(f.readStream('big', 513)).rejects.toMatchObject(CORRUPT)
  })
})

describe('malformed files are CORRUPT with format cfb', () => {
  /** two(), with `f` applied to its header. */
  const header = (f: (v: DataView) => void) => () => {
    const b = two()
    f(le(b))
    return b
  }
  it.each<[string, () => Uint8Array]>([
    ['empty input', () => new Uint8Array(0)],
    ['shorter than the header', () => two().subarray(0, 511)],
    ['wrong signature', header((v) => v.setUint8(7, 0))],
    ['truncated after the header', () => cfb({ WordDocument: fib(false) }).subarray(0, 600)],
    ['sector shift 10', header((v) => v.setUint16(0x1e, 10, true))],
    ['sector shift 0xffff', header((v) => v.setUint16(0x1e, 0xffff, true))],
    ['mini sector shift 7', header((v) => v.setUint16(0x20, 7, true))],
    ['too many FAT sectors', header((v) => v.setUint32(0x2c, 0xffffffff, true))],
    ['too many directory sectors', header((v) => v.setUint32(0x28, 0x7fffffff, true))],
    ['too many MiniFAT sectors', header((v) => v.setUint32(0x40, 100, true))],
    ['too many DIFAT sectors', header((v) => v.setUint32(0x48, 100, true))],
    ['a FAT sector outside the file', header((v) => v.setUint32(0x4c, 1000, true))],
    ['a FAT sector that is a special value', header((v) => v.setUint32(0x4c, FREESECT, true))],
    [
      'a FAT sector listed twice',
      () => {
        const b = cfb({ a: new Uint8Array(3) }, { fatSectors: 2 })
        le(b).setUint32(0x50, 0, true)
        return b
      },
    ],
    ['no FAT sector', header((v) => v.setUint32(0x2c, 0, true))],
    ['a directory outside the file', header((v) => v.setUint32(0x30, 1000, true))],
    ['a directory starting at ENDOFCHAIN', header((v) => v.setUint32(0x30, ENDOFCHAIN, true))],
    [
      'a directory chain into a free sector',
      () => {
        const b = two()
        fatSet(b, le(b).getUint32(0x30, true), FREESECT)
        return b
      },
    ],
    ['a first entry that is not the root', entry(0, (v, at) => v.setUint8(at + 0x42, 1))],
    ['a sibling outside the directory', entry(2, (v, at) => v.setUint32(at + 0x48, 4, true))],
    [
      'a skipped entry whose sibling is outside the directory',
      entry(2, (v, at) => {
        v.setUint8(at + 0x42, 0)
        v.setUint32(at + 0x44, 0x7fff, true)
      }),
    ],
  ])('%s', async (_, build) => {
    const err = await open(build()).catch((e: unknown) => e)
    expect(err).toBeInstanceOf(DocError)
    expect(err).toMatchObject(CORRUPT)
  })

  describe('DIFAT chain', () => {
    // 300 FAT sectors: 109 listed in the header, 127 in the first DIFAT sector and 64 in the second.
    const padded = () => cfb({ a: new Uint8Array(3) }, { fatSectors: 300 })
    const firstDifat = (b: Uint8Array) => le(b).getUint32(0x44, true)
    const nextOf = (b: Uint8Array) => (firstDifat(b) + 1) * 512 + 127 * 4
    it('opens a file whose FAT is listed in two DIFAT sectors', async () => {
      const b = padded()
      expect(le(b).getUint32(0x48, true)).toBe(2)
      expect((await open(b)).names).toEqual(['a'])
    })
    it.each<[string, (b: Uint8Array) => void]>([
      ['loops', (b) => le(b).setUint32(nextOf(b), firstDifat(b), true)],
      ['ends early', (b) => le(b).setUint32(nextOf(b), ENDOFCHAIN, true)],
      ['points outside the file', (b) => le(b).setUint32(nextOf(b), 100_000, true)],
      ['starts at ENDOFCHAIN', (b) => le(b).setUint32(0x44, ENDOFCHAIN, true)],
    ])('rejects a chain that %s', async (_, corrupt) => {
      const b = padded()
      corrupt(b)
      await expect(open(b)).rejects.toMatchObject(CORRUPT)
    })
  })

  describe('when a stream is read', () => {
    const regular = async (corrupt: (b: Uint8Array) => void) => {
      const b = cfb({ big: new Uint8Array(5000) })
      corrupt(b)
      return (await open(b)).readStream('big', 5000)
    }
    it.each<[string, (b: Uint8Array) => void]>([
      ['into a free sector', (b) => fatSet(b, startOf(b, 'big'), FREESECT)],
      ['outside the file', (b) => fatSet(b, startOf(b, 'big'), 100_000)],
      ['that ends early', (b) => fatSet(b, fatGet(b, startOf(b, 'big')), ENDOFCHAIN)],
      ['starting at ENDOFCHAIN', (b) => le(b).setUint32(findDirEntry(b, 'big') + 0x74, ENDOFCHAIN, true)],
      ['that loops on its first sector', (b) => fatSet(b, startOf(b, 'big'), startOf(b, 'big'))],
    ])('rejects a regular chain %s', async (_, corrupt) => {
      await expect(regular(corrupt)).rejects.toMatchObject(CORRUPT)
    })

    // 'small' (1000 bytes) takes mini sectors 0-15, so the mini stream spans two regular sectors.
    const mini = async (corrupt: (b: Uint8Array) => void) => {
      const b = cfb({ small: new Uint8Array(1000) })
      corrupt(b)
      return (await open(b)).readStream('small', 1000)
    }
    const miniFatEntry = (b: Uint8Array, m: number) => (le(b).getUint32(0x3c, true) + 1) * 512 + m * 4
    const root = (b: Uint8Array) => dirEntryOffset(b, 0)
    it.each<[string, (b: Uint8Array) => void]>([
      ['a mini chain that loops', (b) => le(b).setUint32(miniFatEntry(b, 3), 1, true)],
      ['a mini chain into a free mini sector', (b) => le(b).setUint32(miniFatEntry(b, 3), FREESECT, true)],
      ['a mini chain that ends early', (b) => le(b).setUint32(miniFatEntry(b, 3), ENDOFCHAIN, true)],
      ['a mini sector past the mini stream', (b) => le(b).setUint32(root(b) + 0x78, 128, true)],
      [
        'a mini sector past the MiniFAT',
        (b) => {
          // The mini stream is declared long enough; the one MiniFAT sector has entries for mini sectors 0-127.
          le(b).setUint32(root(b) + 0x78, 1_000_000, true)
          le(b).setUint32(miniFatEntry(b, 3), 200, true)
        },
      ],
      ['a MiniFAT chain that loops', (b) => fatSet(b, le(b).getUint32(0x3c, true), le(b).getUint32(0x3c, true))],
      ['a MiniFAT outside the file', (b) => le(b).setUint32(0x3c, 100_000, true)],
      [
        'a mini stream chain that loops',
        (b) => fatSet(b, le(b).getUint32(root(b) + 0x74, true), le(b).getUint32(root(b) + 0x74, true)),
      ],
      ['a mini stream chain that ends early', (b) => fatSet(b, le(b).getUint32(root(b) + 0x74, true), ENDOFCHAIN)],
    ])('rejects %s', async (_, corrupt) => {
      await expect(mini(corrupt)).rejects.toMatchObject(CORRUPT)
    })

    it('rejects a mini sector past the mini stream size inside its first sector', async () => {
      // 'small' takes mini sectors 0-4. With the mini stream declared as 192 bytes (mini sectors 0-2), mini sector 3
      // still lies in the mini stream's first sector, so only the walk's bound on the mini stream size rejects it.
      const b = cfb({ small: new Uint8Array(300) })
      le(b).setUint32(root(b) + 0x78, 192, true)
      await expect((await open(b)).readStream('small', 300)).rejects.toMatchObject(CORRUPT)
    })
  })
})

describe('quirky directory trees are read leniently', () => {
  it.each<[string, () => Uint8Array, string[]]>([
    ['a root whose child is the root', entry(0, (v, at) => v.setUint32(at + 0x4c, 0, true)), []],
    ['a right sibling loop', entry(2, (v, at) => v.setUint32(at + 0x48, 1, true)), ['a', 'b']],
    ['a left sibling loop', entry(2, (v, at) => v.setUint32(at + 0x44, 2, true)), ['a', 'b']],
    ['a shared subtree', entry(2, (v, at) => v.setUint32(at + 0x44, 1, true)), ['a', 'b']],
    ['an unused entry in the tree', entry(2, (v, at) => v.setUint8(at + 0x42, 0)), ['a']],
    ['a second root in the tree', entry(2, (v, at) => v.setUint8(at + 0x42, 5)), ['a']],
    [
      'names that differ only in case',
      () => cfb({ Data: new Uint8Array(3), DATA: new Uint8Array(3) }),
      ['Data', 'DATA'],
    ],
  ])('%s', async (_, build, names) => {
    expect((await open(build())).names).toEqual(names)
  })

  it.each([
    [
      { WordDocument: fib(true), worddocument: fib(false) },
      { format: 'doc', encrypted: true },
    ],
    [
      { worddocument: fib(false), WordDocument: fib(true) },
      { format: 'doc', encrypted: false },
    ],
  ])('a name that repeats ignoring case resolves to its first entry %#', async (streams, expected) => {
    expect(await classify2(cfb(streams))).toEqual(expected)
  })
  it('reads the first of two entries whose names differ only in case', async () => {
    const f = await open(cfb({ Data: new Uint8Array([1]), DATA: new Uint8Array([2]) }))
    expect(await f.readStream('data', 10)).toEqual(new Uint8Array([1]))
  })

  // 'junk' is entry 1 and 'Workbook' entry 2, reached as the right sibling of 'junk'.
  it.each([0, 3, 5])('skips an entry of type %i but still walks its right sibling', async (type) => {
    const b = cfb({ junk: new Uint8Array(3), Workbook: xlsWb(true) })
    b[findDirEntry(b, 'junk') + 0x42] = type
    expect((await open(b)).names).toEqual(['Workbook'])
    expect(await classify2(b)).toEqual({ format: 'xls', encrypted: true })
  })
  it('skips an entry of another type but still walks its left sibling', async () => {
    // Root -> 'junk' (type 3), whose left sibling is 'Workbook'.
    const b = cfb({ Workbook: xlsWb(true), junk: new Uint8Array(3) })
    const v = le(b)
    v.setUint32(dirEntryOffset(b, 0) + 0x4c, 2, true)
    v.setUint32(findDirEntry(b, 'Workbook') + 0x48, 0xffffffff, true)
    v.setUint32(findDirEntry(b, 'junk') + 0x44, 1, true)
    b[findDirEntry(b, 'junk') + 0x42] = 3
    expect(await classify2(b)).toEqual({ format: 'xls', encrypted: true })
  })
  it('classifies a tree whose right sibling points back to an earlier entry', async () => {
    const b = cfb({ Workbook: xlsWb(true), other: new Uint8Array(3) })
    le(b).setUint32(findDirEntry(b, 'other') + 0x48, 1, true)
    expect(await classify2(b)).toEqual({ format: 'xls', encrypted: true })
  })
})

describe('maxEntries', () => {
  const three = () => cfb({ a: new Uint8Array(3), b: new Uint8Array(3), c: new Uint8Array(3) })
  const LIMIT = { code: 'LIMIT_EXCEEDED', limit: 'maxEntries', format: 'cfb' }
  it('caps the entries under the root storage', async () => {
    expect((await open(three(), { limits: { maxEntries: 3 } })).names).toEqual(['a', 'b', 'c'])
    const err = await open(three(), { limits: { maxEntries: 2 } }).catch((e: unknown) => e)
    expect(err).toBeInstanceOf(DocError)
    expect(err).toMatchObject(LIMIT)
  })
  it('counts skipped entries too, since the walk holds them', async () => {
    const b = three()
    b[findDirEntry(b, 'c') + 0x42] = 0
    await expect(open(b, { limits: { maxEntries: 2 } })).rejects.toMatchObject(LIMIT)
  })
})

describe('reads, budget and cancellation', () => {
  /** A source that rejects every read with `error` once `fail.on` is set. */
  const failing = async (b: Uint8Array, error: unknown) => {
    const inner = await toSource(b, 1e9)
    const fail = { on: false }
    const source: ByteSource = {
      size: inner.size,
      read: async (offset, length) => {
        if (fail.on) throw error
        return inner.read(offset, length)
      },
    }
    return { source, fail }
  }
  const sample = () => cfb({ small: new Uint8Array(3), big: new Uint8Array(5000) })

  it('rethrows a DocError from source.read with format cfb, in openCfb and readStream', async () => {
    const error = new DocError('CORRUPT', 'Read failed', { format: 'unknown' })
    const { source, fail } = await failing(sample(), error)
    const f = await openCfb(source, createCtx(resolveOptions({})))
    fail.on = true
    await expect(f.readStream('big', 10)).rejects.toMatchObject({ ...CORRUPT, message: 'Read failed' })
    await expect(f.readStream('small', 10)).rejects.toMatchObject({ ...CORRUPT, message: 'Read failed' })
    const err = await openCfb(source, createCtx(resolveOptions({}))).catch((e: unknown) => e)
    expect(err).toMatchObject({ ...CORRUPT, message: 'Read failed' })
    expect(err).not.toBe(error)
    expect((err as Error).cause).toBe(error)
  })
  it('lets other read errors through unchanged', async () => {
    const error = new InputReadError(new Error('reset'))
    const { source, fail } = await failing(sample(), error)
    const f = await openCfb(source, createCtx(resolveOptions({})))
    fail.on = true
    await expect(f.readStream('big', 10)).rejects.toBe(error)
    await expect(openCfb(source, createCtx(resolveOptions({})))).rejects.toBe(error)
  })
  it('charges every byte it reads to the byte budget', async () => {
    const ctx = createCtx(resolveOptions({}))
    const f = await openCfb(await toSource(sample(), 1e9), ctx)
    expect(ctx.bytes.totalBytes).toBe(3 * 512) // header, FAT, directory
    await f.readStream('big', 600)
    expect(ctx.bytes.totalBytes).toBe(3 * 512 + 600)
    await f.readStream('small', 10)
    expect(ctx.bytes.totalBytes).toBe(3 * 512 + 600 + 512 + 3) // + MiniFAT and the stream
  })
  it('fails with LIMIT_EXCEEDED, format cfb, once the budget is spent', async () => {
    await expect(open(sample(), { limits: { maxEntryBytes: 1000 } })).rejects.toMatchObject({
      code: 'LIMIT_EXCEEDED',
      limit: 'maxEntryBytes',
      part: 'cfb',
      format: 'cfb',
    })
    const f = await open(sample(), { limits: { maxTotalBytes: 2000 } })
    await expect(f.readStream('big', 1000)).rejects.toMatchObject({
      code: 'LIMIT_EXCEEDED',
      limit: 'maxTotalBytes',
      format: 'cfb',
    })
  })
  it('yields to the scheduler while walking a long mini stream chain', async () => {
    // The root entry is repointed at the 2049-sector chain of 'big', so the mini stream walk takes 2049 steps and
    // ticks after steps 1024 and 2048; the MiniFAT read and the stream read tick once each.
    const big = new Uint8Array(2048 * 512 + 100)
    const b = cfb({ small: new Uint8Array([1, 2, 3]), big })
    const root = dirEntryOffset(b, 0)
    le(b).setUint32(root + 0x74, startOf(b, 'big'), true)
    le(b).setUint32(root + 0x78, big.length, true)
    const ctx = createCtx(resolveOptions({}))
    const f = await openCfb(await toSource(b, 1e9), ctx)
    const tick = vi.spyOn(ctx.scheduler, 'tick')
    expect(await f.readStream('small', 3)).toEqual(new Uint8Array(3))
    expect(tick).toHaveBeenCalledTimes(4)
  })
  it('rejects with the abort reason', async () => {
    const reason = new Error('stop')
    await expect(open(sample(), { signal: AbortSignal.abort(reason) })).rejects.toBe(reason)
    const controller = new AbortController()
    const f = await open(sample(), { signal: controller.signal })
    controller.abort(reason)
    await expect(f.readStream('big', 10)).rejects.toBe(reason)
  })
})
