import { DocError } from '../api/errors'
import type { Ctx } from '../core/context'
import { isSkippable } from '../core/part-policy'
import { NS } from '../xml/namespaces'
import { parseXml, type XmlAttrs, type XmlHandler, type XmlName } from '../xml/parse'
import { normalizeZipName, type ZipArchive } from '../zip/archive'
import { inflateEntry } from '../zip/inflate'
import { partKey, relsPartFor, resolveTarget, resolveTargetUndecoded } from './part-name'
import { type Relationship, RelsReader } from './rels'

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
   * `[Content_Types].xml` is missing or cannot be read.
   */
  readonly overrides: ReadonlyMap<string, string>
  /** Whether the archive has an entry named `part`. */
  has(part: string): boolean
  /** The content type `[Content_Types].xml` gives `part`: its Override, else the Default of its extension. */
  contentType(part: string): string | undefined
  /**
   * The relationships of `sourcePart` ('' for the package), in document order; read once and cached. Resolves to []
   * when the part has no rels part. Rejects with the DocError of a rels part that cannot be read (CORRUPT with the
   * rels part's name for malformed XML) and passes on limits, structural ZIP errors and aborts.
   */
  rels(sourcePart: string): Promise<readonly Relationship[]>
  /** The first relationship of `sourcePart` with the Id `id`; rejects like `rels`. */
  rel(sourcePart: string, id: string): Promise<Relationship | undefined>
  /**
   * Streams `part` through parseXml to `handler`. Rejects with DocError CORRUPT ('Part not found') when the archive
   * has no such entry, and otherwise with the errors of inflateEntry and parseXml.
   */
  parse(part: string, handler: XmlHandler): Promise<void>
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

interface RelsIndex {
  readonly list: readonly Relationship[]
  readonly byId: ReadonlyMap<string, Relationship>
}

class Package implements OpcPackage {
  readonly zip: ZipArchive
  readonly ctx: Ctx
  readonly overrides: ReadonlyMap<string, string>
  private readonly defaults: ReadonlyMap<string, string>
  /** By the key of the rels part. A failed read stays cached too, so a part is never read twice. */
  private readonly relsCache = new Map<string, Promise<RelsIndex>>()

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

  async rels(sourcePart: string): Promise<readonly Relationship[]> {
    return (await this.relsIndex(sourcePart)).list
  }

  async rel(sourcePart: string, id: string): Promise<Relationship | undefined> {
    return (await this.relsIndex(sourcePart)).byId.get(id)
  }

  async parse(part: string, handler: XmlHandler): Promise<void> {
    const entry = this.zip.get(part)
    if (entry === undefined) throw new DocError('CORRUPT', 'Part not found', { part })
    await parseXml(inflateEntry(this.zip, entry, this.ctx), handler, this.ctx, entry.name)
  }

  private relsIndex(sourcePart: string): Promise<RelsIndex> {
    const relsPart = relsPartFor(sourcePart)
    const key = partKey(relsPart)
    let index = this.relsCache.get(key)
    if (index === undefined) {
      index = this.readRels(sourcePart, relsPart)
      this.relsCache.set(key, index)
    }
    return index
  }

  private async readRels(sourcePart: string, relsPart: string): Promise<RelsIndex> {
    const entry = this.zip.get(relsPart)
    if (entry === undefined) return { list: [], byId: new Map() }
    // Targets are resolved against the source part's stored name, so they do not depend on the spelling asked first.
    const source = this.zip.get(sourcePart)?.name ?? normalizeZipName(sourcePart)
    const reader = new RelsReader(source, (part) => this.has(part))
    await parseXml(inflateEntry(this.zip, entry, this.ctx), reader, this.ctx, entry.name)
    const byId = new Map<string, Relationship>()
    for (const r of reader.relationships) if (!byId.has(r.id)) byId.set(r.id, r)
    return { list: reader.relationships, byId }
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
  const reader = new ContentTypesReader()
  try {
    await parseXml(inflateEntry(zip, entry, ctx), reader, ctx, entry.name)
  } catch (err) {
    // What was read before the error is dropped with the reader: the part counts as missing.
    if (isSkippable(err)) return { defaults: new Map(), overrides: new Map() }
    throw err
  }
  return reader
}

/** Collects the Default and Override elements of `[Content_Types].xml`; the first one wins for a key. */
class ContentTypesReader implements XmlHandler, ContentTypes {
  readonly defaults: Map<string, string> = new Map()
  readonly overrides: Map<string, string> = new Map()

  start(name: XmlName, attrs: XmlAttrs): void {
    if (name.ns !== NS.ct) return
    const type = attrs.get('ContentType')
    if (type === undefined) return
    if (name.local === 'Override') {
      const partName = attrs.get('PartName')
      if (partName !== undefined) {
        // A PartName is a URI: resolving it from the root drops the leading `/` and decodes its escapes. The form with
        // the escapes as written is kept too, for a part stored under a URI-escaped item name.
        setFirst(this.overrides, partKey(resolveTarget('', partName)), type)
        setFirst(this.overrides, partKey(resolveTargetUndecoded('', partName)), type)
      }
    } else if (name.local === 'Default') {
      const extension = attrs.get('Extension')
      if (extension !== undefined) setFirst(this.defaults, extension.toLowerCase(), type)
    }
  }

  end(): void {}

  text(): void {}
}

function setFirst(map: Map<string, string>, key: string, value: string): void {
  if (!map.has(key)) map.set(key, value)
}
