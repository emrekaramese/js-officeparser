import { resolveOptions } from '../../src/api/options.ts'
import { createCtx } from '../../src/core/context.ts'
import { toSource } from '../../src/io/source.ts'
import { type CfbKind, classifyCfb, openCfb } from '../../src/sniff/cfb.ts'

// Special sector numbers and directory ids of the compound file binary format (MS-CFB).
export const ENDOFCHAIN = 0xfffffffe
export const FREESECT = 0xffffffff
const FATSECT = 0xfffffffd
const DIFSECT = 0xfffffffc
const NOSTREAM = 0xffffffff

const HEADER_DIFAT_ENTRIES = 109
const DIR_ENTRY_SIZE = 128
const MINI_SECTOR_SIZE = 64
const MINI_STREAM_CUTOFF = 4096

export interface CfbOptions {
  /** 3 (512-byte sectors, the default) or 4 (4096-byte sectors). */
  version?: 3 | 4
  /** Pads the FAT to at least this many sectors; above 109 the extra FAT sectors are listed in DIFAT sectors. */
  fatSectors?: number
}

/**
 * Builds a compound file whose root storage holds `streams`, in `Object.keys(streams)` order, as a chain of right
 * siblings. Streams shorter than 4096 bytes go to the mini stream (64-byte mini sectors listed in the MiniFAT), the
 * others to regular sectors. Sectors are laid out as: FAT, DIFAT, directory, MiniFAT, mini stream, then each regular
 * stream; every chain is contiguous.
 */
export function cfb(streams: Record<string, Uint8Array>, opts: CfbOptions = {}): Uint8Array {
  const version = opts.version ?? 3
  const shift = version === 3 ? 9 : 12
  const size = 1 << shift
  const perSector = size / 4
  const names = Object.keys(streams)
  for (const name of names) if (name.length > 31) throw new Error(`Stream name "${name}" is longer than 31 characters`)
  const data = names.map((name) => streams[name] as Uint8Array)

  const isMini = (d: Uint8Array) => d.length < MINI_STREAM_CUTOFF
  const sectorsFor = (n: number, unit: number) => Math.ceil(n / unit)
  const miniSectors = data.map((d) => (isMini(d) ? sectorsFor(d.length, MINI_SECTOR_SIZE) : 0))
  const miniTotal = miniSectors.reduce((a, b) => a + b, 0)
  const dirCount = sectorsFor(1 + names.length, size / DIR_ENTRY_SIZE)
  const miniFatCount = sectorsFor(miniTotal, perSector)
  const miniStreamCount = sectorsFor(miniTotal * MINI_SECTOR_SIZE, size)
  const regularCounts = data.map((d) => (isMini(d) ? 0 : sectorsFor(d.length, size)))
  const rest = dirCount + miniFatCount + miniStreamCount + regularCounts.reduce((a, b) => a + b, 0)
  const difatFor = (fat: number) =>
    fat > HEADER_DIFAT_ENTRIES ? sectorsFor(fat - HEADER_DIFAT_ENTRIES, perSector - 1) : 0
  let fatCount = Math.max(1, opts.fatSectors ?? 1)
  while (fatCount * perSector < fatCount + difatFor(fatCount) + rest) fatCount++
  const difatCount = difatFor(fatCount)
  const total = fatCount + difatCount + rest

  const out = new Uint8Array((total + 1) * size)
  const view = new DataView(out.buffer)
  const fat = new Uint32Array(fatCount * perSector).fill(FREESECT)
  let next = 0
  /** Takes the next `count` sectors, marked `mark` in the FAT, or chained in order when `mark` is omitted. */
  const allocate = (count: number, mark?: number): number => {
    const first = next
    for (let i = 0; i < count; i++) fat[first + i] = mark ?? (i === count - 1 ? ENDOFCHAIN : first + i + 1)
    next += count
    return count === 0 ? ENDOFCHAIN : first
  }
  const fatFirst = allocate(fatCount, FATSECT)
  const difatFirst = allocate(difatCount, DIFSECT)
  const dirFirst = allocate(dirCount)
  const miniFatFirst = allocate(miniFatCount)
  const miniStreamFirst = allocate(miniStreamCount)
  const regularFirst = regularCounts.map((n) => allocate(n))
  const at = (sector: number) => (sector + 1) * size

  // Header.
  out.set([0xd0, 0xcf, 0x11, 0xe0, 0xa1, 0xb1, 0x1a, 0xe1])
  view.setUint16(0x18, 0x3e, true)
  view.setUint16(0x1a, version, true)
  view.setUint16(0x1c, 0xfffe, true)
  view.setUint16(0x1e, shift, true)
  view.setUint16(0x20, 6, true)
  view.setUint32(0x28, version === 3 ? 0 : dirCount, true)
  view.setUint32(0x2c, fatCount, true)
  view.setUint32(0x30, dirFirst, true)
  view.setUint32(0x38, MINI_STREAM_CUTOFF, true)
  view.setUint32(0x3c, miniFatFirst, true)
  view.setUint32(0x40, miniFatCount, true)
  view.setUint32(0x44, difatFirst, true)
  view.setUint32(0x48, difatCount, true)
  for (let i = 0; i < HEADER_DIFAT_ENTRIES; i++)
    view.setUint32(0x4c + i * 4, i < fatCount ? fatFirst + i : FREESECT, true)

  // DIFAT sectors: perSector - 1 FAT locations each, then the next DIFAT sector.
  for (let d = 0; d < difatCount; d++) {
    for (let i = 0; i < perSector - 1; i++) {
      const fatIndex = HEADER_DIFAT_ENTRIES + d * (perSector - 1) + i
      view.setUint32(at(difatFirst + d) + i * 4, fatIndex < fatCount ? fatFirst + fatIndex : FREESECT, true)
    }
    view.setUint32(
      at(difatFirst + d) + (perSector - 1) * 4,
      d === difatCount - 1 ? ENDOFCHAIN : difatFirst + d + 1,
      true,
    )
  }

  // FAT sectors.
  for (let i = 0; i < fat.length; i++)
    view.setUint32(at(fatFirst + Math.floor(i / perSector)) + (i % perSector) * 4, fat[i] as number, true)

  // Mini stream and MiniFAT.
  const miniFat = new Uint32Array(miniFatCount * perSector).fill(FREESECT)
  const miniStream = new Uint8Array(miniStreamCount * size)
  const miniFirst: number[] = []
  let nextMini = 0
  data.forEach((d, s) => {
    const count = miniSectors[s] as number
    miniFirst.push(count === 0 ? ENDOFCHAIN : nextMini)
    for (let i = 0; i < count; i++) miniFat[nextMini + i] = i === count - 1 ? ENDOFCHAIN : nextMini + i + 1
    if (count > 0) miniStream.set(d, nextMini * MINI_SECTOR_SIZE)
    nextMini += count
  })
  for (let i = 0; i < miniFat.length; i++) view.setUint32(at(miniFatFirst) + i * 4, miniFat[i] as number, true)
  if (miniStreamCount > 0) out.set(miniStream, at(miniStreamFirst))

  // Regular streams.
  data.forEach((d, s) => {
    if (!isMini(d)) out.set(d, at(regularFirst[s] as number))
  })

  // Directory: the root entry, then one entry per stream; unused entries keep NOSTREAM links.
  const entriesPerSector = size / DIR_ENTRY_SIZE
  const entryAt = (id: number) =>
    at(dirFirst + Math.floor(id / entriesPerSector)) + (id % entriesPerSector) * DIR_ENTRY_SIZE
  const writeEntry = (
    id: number,
    e: { name: string; type: number; right: number; child: number; start: number; size: number },
  ) => {
    const o = entryAt(id)
    for (let i = 0; i < e.name.length; i++) view.setUint16(o + i * 2, e.name.charCodeAt(i), true)
    view.setUint16(o + 0x40, e.name.length === 0 ? 0 : (e.name.length + 1) * 2, true)
    view.setUint8(o + 0x42, e.type)
    view.setUint8(o + 0x43, 1) // black
    view.setUint32(o + 0x44, NOSTREAM, true)
    view.setUint32(o + 0x48, e.right, true)
    view.setUint32(o + 0x4c, e.child, true)
    view.setUint32(o + 0x74, e.start, true)
    view.setUint32(o + 0x78, e.size, true)
  }
  for (let id = 0; id < dirCount * entriesPerSector; id++)
    writeEntry(id, { name: '', type: 0, right: NOSTREAM, child: NOSTREAM, start: 0, size: 0 })
  writeEntry(0, {
    name: 'Root Entry',
    type: 5,
    right: NOSTREAM,
    child: names.length > 0 ? 1 : NOSTREAM,
    start: miniStreamFirst,
    size: miniTotal * MINI_SECTOR_SIZE,
  })
  names.forEach((name, s) => {
    const d = data[s] as Uint8Array
    writeEntry(s + 1, {
      name,
      type: 2,
      right: s + 1 < names.length ? s + 2 : NOSTREAM,
      child: NOSTREAM,
      start: isMini(d) ? (miniFirst[s] as number) : (regularFirst[s] as number),
      size: d.length,
    })
  })
  return out
}

// ── Reading and patching a built file (version 3 or 4, as written by cfb()) ──

const le = (b: Uint8Array) => new DataView(b.buffer, b.byteOffset, b.byteLength)
const sectorSize = (b: Uint8Array) => 1 << le(b).getUint16(0x1e, true)
const sectorAt = (b: Uint8Array, sector: number) => (sector + 1) * sectorSize(b)

/** Byte offset of the FAT entry of `sector` (only FAT sectors listed in the header are supported). */
function fatEntryOffset(b: Uint8Array, sector: number): number {
  const perSector = sectorSize(b) / 4
  const fatSector = le(b).getUint32(0x4c + Math.floor(sector / perSector) * 4, true)
  return sectorAt(b, fatSector) + (sector % perSector) * 4
}

/** The FAT entry of `sector`: the next sector of its chain. */
export function fatGet(b: Uint8Array, sector: number): number {
  return le(b).getUint32(fatEntryOffset(b, sector), true)
}

/** Sets the FAT entry of `sector`. */
export function fatSet(b: Uint8Array, sector: number, value: number): void {
  le(b).setUint32(fatEntryOffset(b, sector), value, true)
}

/** Byte offset of directory entry `id`, following the directory chain through the FAT. */
export function dirEntryOffset(b: Uint8Array, id: number): number {
  const perSector = sectorSize(b) / DIR_ENTRY_SIZE
  let sector = le(b).getUint32(0x30, true)
  for (let i = 0; i < Math.floor(id / perSector); i++) {
    sector = fatGet(b, sector)
    if (sector === ENDOFCHAIN) throw new Error(`Directory entry ${id} does not exist`)
  }
  return sectorAt(b, sector) + (id % perSector) * DIR_ENTRY_SIZE
}

/** Byte offset of the directory entry named `name` (exact match), found by scanning the directory chain. */
export function findDirEntry(b: Uint8Array, name: string): number {
  const v = le(b)
  for (let id = 0; ; id++) {
    const o = dirEntryOffset(b, id)
    const length = v.getUint16(o + 0x40, true) / 2 - 1
    let entryName = ''
    for (let i = 0; i < length; i++) entryName += String.fromCharCode(v.getUint16(o + i * 2, true))
    if (entryName === name) return o
  }
}

/** Makes the second sector of the regular stream "big" point back to its first sector. */
export function corruptFatIntoCycle(b: Uint8Array): void {
  const first = le(b).getUint32(findDirEntry(b, 'big') + 0x74, true)
  fatSet(b, fatGet(b, first), first)
}

/** Makes the first directory sector point to itself. */
export function corruptDirChainIntoCycle(b: Uint8Array): void {
  const first = le(b).getUint32(0x30, true)
  fatSet(b, first, first)
}

/** Opens raw bytes as a compound file and classifies it with the encryption checks on. */
export async function classify2(bytes: Uint8Array): Promise<CfbKind> {
  return classifyCfb(await openCfb(await toSource(bytes, 1e9), createCtx(resolveOptions({}))), true)
}

// ── Stream contents ──

/** A 4200-byte WordDocument stream starting with a FIB (wIdent 0xA5EC); fEncrypted is bit 0 of byte 0x0B. */
export function fib(encrypted: boolean): Uint8Array {
  const b = new Uint8Array(4200)
  b[0] = 0xec
  b[1] = 0xa5
  if (encrypted) b[0x0b] = 0x01
  return b
}

/**
 * A Workbook stream of BIFF records (u16 type, u16 size, then size bytes): a BOF record (0x0809, 16 bytes), then
 * FILEPASS (0x002F, 2 bytes) when encrypted, else 0x003C. `writeProtect` adds an empty WRITEPROT record (0x0086), as
 * Excel writes for a workbook with a password to modify, before or after that second record.
 */
export function xlsWb(encrypted: boolean, writeProtect?: 'before' | 'after'): Uint8Array {
  const record = (type: number, size: number) => {
    const b = new Uint8Array(4 + size)
    const v = new DataView(b.buffer)
    v.setUint16(0, type, true)
    v.setUint16(2, size, true)
    return b
  }
  const records = [record(0x0809, 16), record(encrypted ? 0x002f : 0x003c, 2)]
  if (writeProtect !== undefined) records.splice(writeProtect === 'before' ? 1 : 2, 0, record(0x0086, 0))
  const out = new Uint8Array(records.reduce((n, r) => n + r.length, 0))
  let at = 0
  for (const r of records) {
    out.set(r, at)
    at += r.length
  }
  return out
}

/**
 * A 40-byte "Current User" stream (MS-PPT 2.1.1) whose CurrentUserAtom header token (u32 at offset 12) is `token`:
 * 0xF3D1C4DF marks an encrypted presentation, 0xE391C05F a plain one.
 */
export function currentUser(token: number): Uint8Array {
  const b = new Uint8Array(40)
  new DataView(b.buffer).setUint32(12, token, true)
  return b
}

/**
 * A PowerPoint 97-2003 file: a PowerPoint Document stream and a Current User stream (named as PowerPoint names it,
 * with a space) marking it plain or encrypted.
 */
export function pptFile(encrypted: boolean): Uint8Array {
  return cfb({
    'PowerPoint Document': new Uint8Array(10),
    'Current User': currentUser(encrypted ? 0xf3d1c4df : 0xe391c05f),
  })
}
