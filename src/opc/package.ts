import { DocError } from '../api/errors'
import type { Ctx } from '../core/context'
import { isSkippable } from '../core/part-policy'
import { NS } from '../xml/namespaces'
import { parseXml, type XmlAttrs, type XmlHandler, type XmlName } from '../xml/parse'
import { normalizeZipName, type ZipArchive, type ZipEntry } from '../zip/archive'
import { inflateEntry } from '../zip/inflate'
import { MAX_PART_NAME_CHARS, partKey, relsPartFor, resolveTarget, resolveTargetUndecoded } from './part-name'
import { Rels, RelsReader } from './rels'

/**
 * An OPC package (spec §5.1): the parts of a ZIP archive with their content types and relationships. Part names are
 * written without a leading `/` and compared case-insensitively.
 */
export interface OpcPackage {
  readonly zip: ZipArchive
  readonly ctx: Ctx
  /**
   * The Override elements of `[Content_Types].xml`: the part key (see partKey) of each PartName, its escapes decoded,
   * to its content type. When the PartName with its escapes as written gives another key, that key maps to the content
   * type too, for a part stored under a URI-escaped item name. The first one wins for a key. Empty when
   * `[Content_Types].xml` is missing or cannot be read. Only the first `maxEntries` Override elements are kept, and the
   * first `maxEntries` Default elements: a package has at most one of each for an entry.
   */
  readonly overrides: ReadonlyMap<string, string>
  /** The Default elements of `[Content_Types].xml`: lower-case extension to content type (see overrides). */
  readonly defaults: ReadonlyMap<string, string>
  /**
   * Whether the archive has an entry named `part`. Throws DocError CORRUPT (format 'zip') when more than one entry has
   * that name (see ZipArchive.get).
   */
  has(part: string): boolean
  /** The content type `[Content_Types].xml` gives `part`: its Override, else the Default of its extension. */
  contentType(part: string): string | undefined
  /**
   * The relationships of `sourcePart` ('' for the package), in document order (see Rels); read once and cached, a
   * failed read too, so a rels part is never read twice. Resolves to Rels.EMPTY when the part has no rels part, which
   * is not cached: nothing is read. Rejects with the DocError of a rels part that cannot be read (CORRUPT with the rels
   * part's name for malformed XML, and for a source part whose name is longer than MAX_PART_NAME_CHARS, whose rels part
   * is not read) and passes on limits, structural ZIP errors and aborts.
   */
  rels(sourcePart: string): Promise<Rels>
  /**
   * Streams `part` through parseXml to `handler`. Rejects with DocError CORRUPT ('Part not found') when the archive
   * has no such entry, and otherwise with the errors of inflateEntry and parseXml. `whole`: the caller always reads the
   * part to its end, so its declared size is checked against the byte limits before it is read (see inflateEntry).
   */
  parse(part: string, handler: XmlHandler, whole?: boolean): Promise<void>
}

const CONTENT_TYPES_PART = '[Content_Types].xml'

/**
 * Opens the package of `zip`, reading `[Content_Types].xml`. A missing `[Content_Types].xml`, or one that cannot be
 * read for a skippable reason (see isSkippable), counts as empty, without a warning (spec §5.3); security limits,
 * structural ZIP errors, aborts and input read errors are thrown (spec §9). Relationships are read when asked for.
 */
export async function openPackage(zip: ZipArchive, ctx: Ctx): Promise<OpcPackage> {
  return new Package(zip, ctx, await readContentTypes(zip, ctx))
}

class Package implements OpcPackage {
  readonly zip: ZipArchive
  readonly ctx: Ctx
  readonly overrides: ReadonlyMap<string, string>
  readonly defaults: ReadonlyMap<string, string>
  /** By the key of the rels part. A failed read stays cached too, so a part is never read twice. */
  private readonly relsCache = new Map<string, Promise<Rels>>()
  private readonly hasPart = (part: string): boolean => this.has(part)

  constructor(zip: ZipArchive, ctx: Ctx, types: ContentTypes) {
    this.zip = zip
    this.ctx = ctx
    this.overrides = types.overrides
    this.defaults = types.defaults
  }

  has(part: string): boolean {
    return this.zip.get(part) !== undefined
  }

  contentType(part: string): string | undefined {
    const key = partKey(part)
    const override = this.overrides.get(key)
    if (override !== undefined) return override
    const name = key.slice(key.lastIndexOf('/') + 1)
    const dot = name.lastIndexOf('.')
    return dot === -1 ? undefined : this.defaults.get(name.slice(dot + 1))
  }

  async rels(sourcePart: string): Promise<Rels> {
    const relsPart = relsPartFor(sourcePart)
    const entry = this.zip.get(relsPart)
    if (entry === undefined) return Rels.EMPTY
    const key = partKey(relsPart)
    let rels = this.relsCache.get(key)
    if (rels === undefined) {
      rels = this.readRels(sourcePart, entry)
      this.relsCache.set(key, rels)
    }
    return rels
  }

  async parse(part: string, handler: XmlHandler, whole = false): Promise<void> {
    const entry = this.zip.get(part)
    if (entry === undefined) throw new DocError('CORRUPT', 'Part not found', { part })
    await parseXml(inflateEntry(this.zip, entry, this.ctx, whole), handler, this.ctx, entry.name)
  }

  private async readRels(sourcePart: string, entry: ZipEntry): Promise<Rels> {
    // Targets are resolved against the source part's stored name, so they do not depend on the spelling asked first.
    const source = this.zip.get(sourcePart)?.name ?? normalizeZipName(sourcePart)
    // Each target is resolved against that name: one longer than a part name may be would make every one of them cost
    // its length (spec §9). The message writes MAX_PART_NAME_CHARS as "1,024" (keep the two in step).
    if (source.length > MAX_PART_NAME_CHARS)
      throw new DocError(
        'CORRUPT',
        'The name of the part is longer than 1,024 characters: its relationships are not read',
        { part: entry.name },
      )
    const reader = new RelsReader()
    await parseXml(inflateEntry(this.zip, entry, this.ctx, true), reader, this.ctx, entry.name)
    return reader.rels(source, this.hasPart, () => this.ctx.scheduler.tick())
  }
}

interface ContentTypes {
  /** Lower-case extension to content type. */
  readonly defaults: ReadonlyMap<string, string>
  /** See OpcPackage.overrides. */
  readonly overrides: ReadonlyMap<string, string>
}

async function readContentTypes(zip: ZipArchive, ctx: Ctx): Promise<ContentTypes> {
  const entry = zip.get(CONTENT_TYPES_PART)
  if (entry === undefined) return { defaults: new Map(), overrides: new Map() }
  const reader = new ContentTypesReader(ctx.limits.maxEntries)
  try {
    await parseXml(inflateEntry(zip, entry, ctx, true), reader, ctx, entry.name)
  } catch (err) {
    // What was read before the error is dropped with the reader: the part counts as missing.
    if (isSkippable(err)) return { defaults: new Map(), overrides: new Map() }
    throw err
  }
  return reader
}

/**
 * Collects the Default and Override elements of `[Content_Types].xml`; the first one wins for a key. Only the first
 * `max` Override elements and the first `max` Default elements are looked at: the rest cost nothing but their parsing.
 */
class ContentTypesReader implements XmlHandler, ContentTypes {
  readonly defaults: Map<string, string> = new Map()
  readonly overrides: Map<string, string> = new Map()
  readonly #max: number
  #overrideCount = 0
  #defaultCount = 0

  constructor(max: number) {
    this.#max = max
  }

  start(name: XmlName, attrs: XmlAttrs): void {
    if (name.ns !== NS.ct) return
    if (name.local === 'Override') {
      if (++this.#overrideCount <= this.#max) this.#override(attrs)
    } else if (name.local === 'Default') {
      if (++this.#defaultCount <= this.#max) this.#default(attrs)
    }
  }

  #override(attrs: XmlAttrs): void {
    const type = attrs.get('ContentType')
    const partName = attrs.get('PartName')
    if (type === undefined || partName === undefined) return
    // A PartName is a URI: resolving it from the root drops the leading `/` and decodes its escapes. The form with the
    // escapes as written is kept too, for a part stored under a URI-escaped item name.
    setFirst(this.overrides, partKey(resolveTarget('', partName)), type)
    setFirst(this.overrides, partKey(resolveTargetUndecoded('', partName)), type)
  }

  #default(attrs: XmlAttrs): void {
    const type = attrs.get('ContentType')
    const extension = attrs.get('Extension')
    if (type !== undefined && extension !== undefined) setFirst(this.defaults, extension.toLowerCase(), type)
  }

  end(): void {}

  text(): void {}
}

function setFirst(map: Map<string, string>, key: string, value: string): void {
  if (!map.has(key)) map.set(key, value)
}
