import { DocError } from '../api/errors'
import type { Limits } from '../api/types'
import type { Ctx } from '../core/context'
import type { ByteSource } from '../io/source'

/** A compound file (MS-CFB: .doc, .xls, .ppt, encrypted OOXML), opened to read the streams under its root storage. */
export interface CfbFile {
  /**
   * Names of the entries (streams and storages) directly under the root storage, in directory tree order. A name
   * that repeats ignoring case is listed each time it occurs.
   */
  readonly names: readonly string[]
  /**
   * Resolves to a copy of the first `maxBytes` bytes of the stream `name` directly under the root storage (the name
   * is matched case-insensitively; when several entries match, the first in tree order is used), or to undefined
   * when there is no such entry or it is not a stream. Rejects with DocError CORRUPT (`format: 'cfb'`) when the
   * stream's sector chain is broken.
   */
  readStream(name: string, maxBytes: number): Promise<Uint8Array | undefined>
}

/** What a compound file holds (spec §8.5). */
export interface CfbKind {
  readonly format: 'encrypted-ooxml' | 'doc' | 'xls' | 'ppt' | 'cfb'
  readonly encrypted: boolean
}

const SIGNATURE = [0xd0, 0xcf, 0x11, 0xe0, 0xa1, 0xb1, 0x1a, 0xe1]
const HEADER_SIZE = 512
const HEADER_DIFAT_ENTRIES = 109
const MAXREGSECT = 0xfffffffa
const ENDOFCHAIN = 0xfffffffe
const NOSTREAM = 0xffffffff
const DIR_ENTRY_SIZE = 128
const MINI_SECTOR_SHIFT = 6
const MINI_SECTOR_SIZE = 1 << MINI_SECTOR_SHIFT
const MINI_STREAM_CUTOFF = 4096
const TYPE_STORAGE = 1
const TYPE_STREAM = 2
const TYPE_ROOT = 5
/** The part name every read of a compound file is charged to. */
const BUDGET_PART = 'cfb'
/** A tree or chain walk that reads nothing per step yields to the scheduler after this many steps. */
const STEPS_PER_TICK = 1024

interface DirEntry {
  readonly name: string
  readonly type: number
  readonly left: number
  readonly right: number
  readonly child: number
  readonly start: number
  readonly size: number
}

/**
 * Opens a compound file: reads its header, its FAT (through the DIFAT) and its directory, and lists the entries
 * directly under the root storage. Streams, the MiniFAT and the mini stream are read only by `readStream`.
 *
 * Every chain is walked with a set of visited sectors and may only name sectors inside the file, so a loop or a
 * reference outside the file is reported instead of followed. The directory tree is read leniently (spec §8.5 only
 * needs the names): an entry reached twice, or one that is neither a stream nor a storage, is skipped. Rejects
 * with DocError CORRUPT for any structural problem, and with DocError LIMIT_EXCEEDED (`maxEntries`) when the root's
 * tree holds more than `ctx.limits.maxEntries` entries; every DocError, including those of `source.read` and of the
 * byte budget (every byte read is charged to `ctx.bytes`), carries `format: 'cfb'`.
 */
export async function openCfb(source: ByteSource, ctx: Ctx): Promise<CfbFile> {
  if (source.size < HEADER_SIZE) throw corrupt('The file is too small to be a compound file')
  const reader = new SectorReader(source, ctx)
  const header = view(await reader.read(0, HEADER_SIZE, 'The header'))
  if (SIGNATURE.some((byte, i) => header.getUint8(i) !== byte))
    throw corrupt('The file does not start with the compound file signature')
  const shift = header.getUint16(0x1e, true)
  if (shift !== 9 && shift !== 12) throw corrupt(`The sector shift ${shift} is not 9 or 12`)
  const miniShift = header.getUint16(0x20, true)
  if (miniShift !== MINI_SECTOR_SHIFT) throw corrupt(`The mini sector shift ${miniShift} is not ${MINI_SECTOR_SHIFT}`)
  reader.setSectorShift(shift)
  for (const [at, what] of [
    [0x28, 'directory'],
    [0x2c, 'FAT'],
    [0x40, 'MiniFAT'],
    [0x48, 'DIFAT'],
  ] as const) {
    const count = header.getUint32(at, true)
    if (count > reader.sectorCount)
      throw corrupt(`The header declares ${count} ${what} sectors, but the file has only ${reader.sectorCount} sectors`)
  }

  await reader.readFat(header)
  const dir: DataView[] = []
  for (const sector of reader.walk(header.getUint32(0x30, true), 'The directory chain'))
    dir.push(await reader.readSector(sector, 'A directory sector'))
  if (dir.length === 0) throw corrupt('The directory is empty')
  const entries = new Directory(dir, shift)
  const root = entries.get(0)
  if (root.type !== TYPE_ROOT) throw corrupt('The first directory entry is not the root storage')

  const byName = new Map<string, DirEntry>()
  const names: string[] = []
  await entries.children(root, ctx, (entry) => {
    // A name that repeats ignoring case resolves to its first entry in tree order.
    const key = entry.name.toLowerCase()
    if (!byName.has(key)) byName.set(key, entry)
    names.push(entry.name)
  })
  const streams = new StreamReader(reader, ctx, root, header.getUint32(0x3c, true))
  return {
    names: Object.freeze(names),
    readStream: (name, maxBytes) => streams.read(byName.get(name.toLowerCase()), maxBytes),
  }
}

/**
 * Tells which kind of compound file `cfb` is from the names under its root storage (spec §8.5). With
 * `checkEncryption`, it also reads the few bytes that tell whether a doc, xls or ppt file is password-protected; a
 * stream too short for the check counts as not encrypted. Without it no stream is read and only `encrypted-ooxml`
 * is reported as encrypted.
 */
export async function classifyCfb(cfb: CfbFile, checkEncryption: boolean): Promise<CfbKind> {
  const names = new Set(cfb.names.map((name) => name.toLowerCase()))
  if (names.has('encryptedpackage')) return { format: 'encrypted-ooxml', encrypted: true }
  if (names.has('worddocument')) return { format: 'doc', encrypted: checkEncryption && (await isDocEncrypted(cfb)) }
  const workbook = names.has('workbook') ? 'Workbook' : names.has('book') ? 'Book' : undefined
  if (workbook !== undefined)
    return { format: 'xls', encrypted: checkEncryption && (await isXlsEncrypted(cfb, workbook)) }
  if (names.has('powerpoint document'))
    return {
      format: 'ppt',
      encrypted: checkEncryption && (names.has('encryptedsummary') || (await isPptEncrypted(cfb, names))),
    }
  return { format: 'cfb', encrypted: false }
}

/** The FIB at the start of WordDocument: fEncrypted is bit 8 of the flags at 0x0A, i.e. bit 0 of byte 0x0B. */
async function isDocEncrypted(cfb: CfbFile): Promise<boolean> {
  const fib = await cfb.readStream('WordDocument', 0x0c)
  return fib !== undefined && fib.length === 0x0c && ((fib[0x0b] ?? 0) & 0x01) !== 0
}

const BIFF_BOF = 0x0809
const BIFF_WRITEPROT = 0x0086
const BIFF_FILEPASS = 0x002f

/**
 * A BIFF workbook is encrypted when its first record is BOF and FILEPASS follows it: right after it, or after the one
 * WRITEPROT record that MS-XLS 2.1.7.20.3 allows between them (`BOF [WriteProtect] [FilePass] …`), which Excel writes
 * when the workbook also has a password to modify.
 */
async function isXlsEncrypted(cfb: CfbFile, name: string): Promise<boolean> {
  const bof = await biffRecord(cfb, name, 0)
  if (bof?.type !== BIFF_BOF) return false
  let record = await biffRecord(cfb, name, bof.next)
  if (record?.type === BIFF_WRITEPROT) record = await biffRecord(cfb, name, record.next)
  return record?.type === BIFF_FILEPASS
}

/**
 * The header of the BIFF record at offset `at` of the stream `name` (u16 type, u16 size, then size bytes): its type
 * and the offset of the record after it. Undefined when the stream ends before the 4-byte header does.
 */
async function biffRecord(
  cfb: CfbFile,
  name: string,
  at: number,
): Promise<{ readonly type: number; readonly next: number } | undefined> {
  const bytes = await cfb.readStream(name, at + 4)
  if (bytes === undefined || bytes.length < at + 4) return undefined
  const record = view(bytes)
  return { type: record.getUint16(at, true), next: at + 4 + record.getUint16(at + 2, true) }
}

const PPT_ENCRYPTED_TOKEN = 0xf3d1c4df
/**
 * Names of the stream that holds the CurrentUserAtom, in the order they are tried: MS-PPT 2.1.1 names it "Current
 * User", with a space, as PowerPoint writes it; spec §8.5 spells it "CurrentUser", which is accepted too.
 */
const PPT_CURRENT_USER = ['Current User', 'CurrentUser']

/**
 * The CurrentUserAtom at the start of the Current User stream has its headerToken (u32 at offset 12) set to
 * 0xF3D1C4DF when the presentation is encrypted. `names` holds the lower-cased names under the root storage.
 */
async function isPptEncrypted(cfb: CfbFile, names: ReadonlySet<string>): Promise<boolean> {
  const name = PPT_CURRENT_USER.find((candidate) => names.has(candidate.toLowerCase()))
  if (name === undefined) return false
  const user = await cfb.readStream(name, 16)
  return user !== undefined && user.length === 16 && view(user).getUint32(12, true) === PPT_ENCRYPTED_TOKEN
}

/** Bounds-checked, budgeted reads of the file, its FAT, and FAT chain walks. */
class SectorReader {
  readonly #source: ByteSource
  readonly #ctx: Ctx
  #charged = 0
  #fat: DataView[] = []
  sectorSize = HEADER_SIZE
  /** Sectors that start inside the file; the last one may be short. */
  sectorCount = 0

  constructor(source: ByteSource, ctx: Ctx) {
    this.#source = source
    this.#ctx = ctx
  }

  setSectorShift(shift: number): void {
    this.sectorSize = 2 ** shift
    // Sector n starts at (n + 1) * sectorSize: the header takes the place of one sector.
    this.sectorCount = Math.max(0, Math.ceil((this.#source.size - this.sectorSize) / this.sectorSize))
  }

  /** Reads `length` bytes at `offset`, which must lie inside the file, charging them to the byte budget. */
  async read(offset: number, length: number, what: string): Promise<Uint8Array> {
    // Written as a negation so that NaN fails the check.
    if (!(offset >= 0 && length >= 0 && offset + length <= this.#source.size))
      throw corrupt(`${what} lies outside the file`)
    await this.#ctx.scheduler.tick()
    try {
      this.#charged += length
      this.#ctx.bytes.charge(BUDGET_PART, this.#charged, length)
      return await this.#source.read(offset, length)
    } catch (err) {
      throw asCfbError(err)
    }
  }

  /** Reads a whole sector. */
  async readSector(sector: number, what: string): Promise<DataView> {
    return view(await this.read(this.offset(sector), this.sectorSize, what))
  }

  offset(sector: number): number {
    return (sector + 1) * this.sectorSize
  }

  /** Reads the FAT sectors listed in the header and in the DIFAT chain. */
  async readFat(header: DataView): Promise<void> {
    const count = header.getUint32(0x2c, true)
    const locations: number[] = []
    for (let i = 0; i < Math.min(count, HEADER_DIFAT_ENTRIES); i++) locations.push(header.getUint32(0x4c + i * 4, true))
    if (locations.length < count) {
      // A DIFAT sector lists FAT sectors and ends with the number of the next DIFAT sector; the walk asks for that
      // number only after the loop body has read it.
      const entries = this.sectorSize / 4 - 1
      let following = ENDOFCHAIN
      for (const sector of walk(header.getUint32(0x44, true), this.sectorCount, () => following, 'The DIFAT chain')) {
        const difat = await this.readSector(sector, 'A DIFAT sector')
        for (let i = 0; i < entries && locations.length < count; i++) locations.push(difat.getUint32(i * 4, true))
        if (locations.length === count) break
        following = difat.getUint32(entries * 4, true)
      }
      if (locations.length < count)
        throw corrupt(`The DIFAT chain lists ${locations.length} of the ${count} FAT sectors`)
    }
    const seen = new Set<number>()
    for (const sector of locations) {
      if (sector >= this.sectorCount) throw corrupt(`The FAT sector ${sectorLabel(sector)} is outside the file`)
      if (seen.has(sector)) throw corrupt(`The FAT sector ${sector} is listed twice`)
      seen.add(sector)
      this.#fat.push(await this.readSector(sector, 'A FAT sector'))
    }
  }

  /** The FAT entry of `sector`: the next sector of its chain. */
  readonly next = (sector: number): number => {
    const perSector = this.sectorSize / 4
    const fat = this.#fat[Math.floor(sector / perSector)]
    if (fat === undefined) throw corrupt(`Sector ${sector} has no FAT entry`)
    return fat.getUint32((sector % perSector) * 4, true)
  }

  /** The sectors of the FAT chain that starts at `start`. */
  walk(start: number, what: string): Generator<number, void, undefined> {
    return walk(start, this.sectorCount, this.next, what)
  }
}

/**
 * Yields the chain that starts at `start` and continues through `next`, up to ENDOFCHAIN. Throws DocError CORRUPT
 * for a sector number that is not below `limit` (free and special sectors included) or that was already visited,
 * so a walk takes at most `limit` steps.
 */
function* walk(
  start: number,
  limit: number,
  next: (sector: number) => number,
  what: string,
): Generator<number, void, undefined> {
  const seen = new Set<number>()
  for (let sector = start; sector !== ENDOFCHAIN; sector = next(sector)) {
    if (sector >= limit) throw corrupt(`${what} refers to sector ${sectorLabel(sector)}, which does not exist`)
    if (seen.has(sector)) throw corrupt(`${what} loops back to sector ${sector}`)
    seen.add(sector)
    yield sector
  }
}

/** The directory entries, parsed on demand from the directory sectors. */
class Directory {
  readonly #sectors: readonly DataView[]
  readonly #perSector: number
  readonly #ignoreSizeHigh: boolean

  constructor(sectors: readonly DataView[], shift: number) {
    this.#sectors = sectors
    this.#perSector = 2 ** shift / DIR_ENTRY_SIZE
    // Version 3 files (512-byte sectors) may hold garbage in the high 32 bits of a stream size (MS-CFB 2.6.3).
    this.#ignoreSizeHigh = shift === 9
  }

  get(id: number): DirEntry {
    const sector = this.#sectors[Math.floor(id / this.#perSector)]
    if (sector === undefined) throw corrupt(`The directory entry ${id} does not exist`)
    const at = (id % this.#perSector) * DIR_ENTRY_SIZE
    // The name is UTF-16LE; its length in bytes counts the terminating NUL.
    const nameBytes = Math.min(sector.getUint16(at + 0x40, true), 64)
    let name = ''
    for (let i = 0; i + 1 < nameBytes; i += 2) {
      const unit = sector.getUint16(at + i, true)
      if (unit === 0) break
      name += String.fromCharCode(unit)
    }
    const sizeHigh = this.#ignoreSizeHigh ? 0 : sector.getUint32(at + 0x7c, true)
    return {
      name,
      type: sector.getUint8(at + 0x42),
      left: sector.getUint32(at + 0x44, true),
      right: sector.getUint32(at + 0x48, true),
      child: sector.getUint32(at + 0x4c, true),
      start: sector.getUint32(at + 0x74, true),
      size: sizeHigh * 2 ** 32 + sector.getUint32(at + 0x78, true),
    }
  }

  /**
   * Calls `visit` for each stream and storage of the storage's tree of children, in order, without descending into
   * child storages. An entry already reached (a loop or a shared subtree) is skipped, and so is an entry of any
   * other type, though its siblings are still walked. Throws DocError LIMIT_EXCEEDED when the tree reaches more
   * than `ctx.limits.maxEntries` entries.
   */
  async children(storage: DirEntry, ctx: Ctx, visit: (entry: DirEntry) => void): Promise<void> {
    const max = ctx.limits.maxEntries
    const seen = new Set<number>([0])
    const stack: DirEntry[] = []
    let id = storage.child
    for (let steps = 1; ; steps++) {
      if (id !== NOSTREAM && !seen.has(id)) {
        seen.add(id)
        // `seen` holds the root, so its size is one more than the number of entries reached.
        if (seen.size - 1 > max)
          throw new DocError('LIMIT_EXCEEDED', `The root storage holds more than maxEntries (${max}) entries`, {
            limit: 'maxEntries',
            format: 'cfb',
          })
        const entry = this.get(id)
        stack.push(entry)
        id = entry.left
      } else {
        const entry = stack.pop()
        if (entry === undefined) return
        if (entry.type === TYPE_STREAM || entry.type === TYPE_STORAGE) visit(entry)
        id = entry.right
      }
      if (steps % STEPS_PER_TICK === 0) await ctx.scheduler.tick()
    }
  }
}

/** Reads streams from regular sectors or, below the cutoff size, from the mini stream. */
class StreamReader {
  readonly #reader: SectorReader
  readonly #ctx: Ctx
  readonly #root: DirEntry
  readonly #miniFatStart: number
  #miniFat: Promise<DataView[]> | undefined
  #miniStream: Promise<number[]> | undefined

  constructor(reader: SectorReader, ctx: Ctx, root: DirEntry, miniFatStart: number) {
    this.#reader = reader
    this.#ctx = ctx
    this.#root = root
    this.#miniFatStart = miniFatStart
  }

  async read(entry: DirEntry | undefined, maxBytes: number): Promise<Uint8Array | undefined> {
    if (entry === undefined || entry.type !== TYPE_STREAM) return undefined
    const length = Math.min(entry.size, Math.floor(maxBytes))
    if (!(length > 0)) return new Uint8Array(0)
    const pieces =
      entry.size < MINI_STREAM_CUTOFF ? await this.#readMini(entry, length) : await this.#readRegular(entry, length)
    const out = new Uint8Array(length)
    let at = 0
    for (const piece of pieces) {
      out.set(piece, at)
      at += piece.length
    }
    return out
  }

  async #readRegular(entry: DirEntry, length: number): Promise<Uint8Array[]> {
    const reader = this.#reader
    const pieces: Uint8Array[] = []
    let remaining = length
    for (const sector of reader.walk(entry.start, `The sector chain of stream "${entry.name}"`)) {
      const size = Math.min(remaining, reader.sectorSize)
      pieces.push(await reader.read(reader.offset(sector), size, `Stream "${entry.name}"`))
      remaining -= size
      if (remaining === 0) return pieces
    }
    throw corrupt(`The sector chain of stream "${entry.name}" ends before its declared size`)
  }

  async #readMini(entry: DirEntry, length: number): Promise<Uint8Array[]> {
    const reader = this.#reader
    this.#miniFat ??= this.#readMiniFat()
    const miniFat = await this.#miniFat
    this.#miniStream ??= this.#miniStreamSectors()
    const miniStream = await this.#miniStream
    const perSector = reader.sectorSize / 4
    // A mini sector must have a MiniFAT entry and lie inside the mini stream.
    const limit = Math.min(miniFat.length * perSector, Math.ceil(this.#root.size / MINI_SECTOR_SIZE))
    const next = (mini: number): number => {
      const sector = miniFat[Math.floor(mini / perSector)]
      if (sector === undefined) throw corrupt(`Mini sector ${mini} has no MiniFAT entry`)
      return sector.getUint32((mini % perSector) * 4, true)
    }
    const pieces: Uint8Array[] = []
    let remaining = length
    for (const mini of walk(entry.start, limit, next, `The mini sector chain of stream "${entry.name}"`)) {
      const position = mini * MINI_SECTOR_SIZE
      const sector = miniStream[Math.floor(position / reader.sectorSize)]
      if (sector === undefined) throw corrupt(`The mini stream ends before mini sector ${mini}`)
      const size = Math.min(remaining, MINI_SECTOR_SIZE)
      pieces.push(
        await reader.read(reader.offset(sector) + (position % reader.sectorSize), size, `Stream "${entry.name}"`),
      )
      remaining -= size
      if (remaining === 0) return pieces
    }
    throw corrupt(`The mini sector chain of stream "${entry.name}" ends before its declared size`)
  }

  async #readMiniFat(): Promise<DataView[]> {
    const sectors: DataView[] = []
    for (const sector of this.#reader.walk(this.#miniFatStart, 'The MiniFAT chain'))
      sectors.push(await this.#reader.readSector(sector, 'A MiniFAT sector'))
    return sectors
  }

  /**
   * The sectors of the mini stream (the root entry's chain), as far as its size needs. The walk reads nothing, so it
   * yields to the scheduler every STEPS_PER_TICK sectors.
   */
  async #miniStreamSectors(): Promise<number[]> {
    const needed = Math.ceil(this.#root.size / this.#reader.sectorSize)
    const sectors: number[] = []
    if (needed === 0) return sectors
    for (const sector of this.#reader.walk(this.#root.start, 'The mini stream chain')) {
      sectors.push(sector)
      if (sectors.length >= needed) break
      if (sectors.length % STEPS_PER_TICK === 0) await this.#ctx.scheduler.tick()
    }
    return sectors
  }
}

/** A DocError rethrown with `format: 'cfb'` and the original as `cause`; other errors unchanged. */
function asCfbError(err: unknown): unknown {
  if (!(err instanceof DocError)) return err
  const details: { part?: string; limit?: keyof Limits; format: 'cfb'; cause: unknown } = { format: 'cfb', cause: err }
  if (err.part !== undefined) details.part = err.part
  if (err.limit !== undefined) details.limit = err.limit
  return new DocError(err.code, err.message, details)
}

function corrupt(message: string): DocError {
  return new DocError('CORRUPT', message, { format: 'cfb' })
}

function view(bytes: Uint8Array): DataView {
  return new DataView(bytes.buffer, bytes.byteOffset, bytes.byteLength)
}

/** A sector number for messages: special values (free, end of chain, FAT, DIFAT) in hex. */
function sectorLabel(sector: number): string {
  return sector > MAXREGSECT ? `0x${sector.toString(16).toUpperCase()}` : String(sector)
}
