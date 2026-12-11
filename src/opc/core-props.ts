import type { Metadata } from '../api/types'
import { isSkippable } from '../core/part-policy'
import { detach, StringJoiner } from '../core/strings'
import { NS } from '../xml/namespaces'
import type { XmlHandler, XmlName } from '../xml/parse'
import type { OpcPackage } from './package'
import type { Relationship } from './rels'

type TextField =
  | 'title'
  | 'subject'
  | 'author'
  | 'keywords'
  | 'description'
  | 'lastModifiedBy'
  | 'created'
  | 'modified'
  | 'application'
type CountField = 'pages' | 'words' | 'slides'
type Field = TextField | CountField

const TEXT_FIELDS: readonly TextField[] = [
  'title',
  'subject',
  'author',
  'keywords',
  'description',
  'lastModifiedBy',
  'created',
  'modified',
  'application',
]
const COUNT_FIELDS: readonly CountField[] = ['pages', 'words', 'slides']

/** Relationship kinds of the two parts: Transitional and Strict spellings (the last segment of the type URI). */
const CORE_KINDS: readonly string[] = ['core-properties', 'coreProperties']
const APP_KINDS: readonly string[] = ['extended-properties', 'extendedProperties']
const CORE_PART = 'docProps/core.xml'
const APP_PART = 'docProps/app.xml'
/** A non-negative integer as xsd:int writes it. */
const COUNT = /^\+?[0-9]+$/
/**
 * The most UTF-16 code units of a field that are kept (see Metadata). Metadata is not counted by any output limit,
 * so this bounds what a field can add to the result, however large its part decompresses to.
 */
const MAX_FIELD_CHARS = 65_536

/** The field a child of the core properties root fills. */
function coreField(name: XmlName): Field | undefined {
  switch (name.ns) {
    case NS.dc:
      if (name.local === 'title') return 'title'
      if (name.local === 'subject') return 'subject'
      if (name.local === 'creator') return 'author'
      if (name.local === 'description') return 'description'
      return undefined
    case NS.cp:
      if (name.local === 'keywords') return 'keywords'
      if (name.local === 'lastModifiedBy') return 'lastModifiedBy'
      return undefined
    case NS.dcterms:
      if (name.local === 'created') return 'created'
      if (name.local === 'modified') return 'modified'
      return undefined
    default:
      return undefined
  }
}

/** The field a child of the extended properties root fills. */
function appField(name: XmlName): Field | undefined {
  if (name.ns !== NS.ep) return undefined
  switch (name.local) {
    case 'Application':
      return 'application'
    case 'Pages':
      return 'pages'
    case 'Words':
      return 'words'
    case 'Slides':
      return 'slides'
    default:
      return undefined
  }
}

/**
 * Reads the metadata of the package from its core properties (docProps/core.xml) and extended properties
 * (docProps/app.xml) parts, found through the package relationships or, failing that, at those standard paths.
 * Texts keep at most their first MAX_FIELD_CHARS characters, cut between code points, and are then trimmed; counts
 * must be non-negative integers; empty or invalid values are left out.
 *
 * Metadata is not content (spec §5.3): a part that cannot be read for a skippable reason (see isSkippable) leaves
 * its fields out, without a warning, and the other part is still read; package relationships that cannot be read
 * that way count as missing. Security limits, structural ZIP errors, aborts and input read errors are thrown.
 */
export async function readMetadata(pkg: OpcPackage): Promise<Metadata> {
  let rels: readonly Relationship[] = []
  try {
    rels = await pkg.rels('')
  } catch (err) {
    if (!isSkippable(err)) throw err
  }
  const core = await readProps(pkg, findPart(pkg, rels, CORE_KINDS, CORE_PART), coreField)
  const app = await readProps(pkg, findPart(pkg, rels, APP_KINDS, APP_PART), appField)

  const metadata: Metadata = {}
  for (const key of TEXT_FIELDS) {
    const value = (core.get(key) ?? app.get(key))?.trim()
    if (value !== undefined && value !== '') metadata[key] = value
  }
  for (const key of COUNT_FIELDS) {
    const value = app.get(key)?.trim()
    if (value === undefined || !COUNT.test(value)) continue
    const count = Number(value)
    if (Number.isSafeInteger(count)) metadata[key] = count
  }
  return metadata
}

/** The target of the first internal relationship of one of `kinds` that names a part, else `standard` if present. */
function findPart(
  pkg: OpcPackage,
  rels: readonly Relationship[],
  kinds: readonly string[],
  standard: string,
): string | undefined {
  for (const r of rels) if (!r.external && kinds.includes(r.kind) && pkg.has(r.target)) return r.target
  return pkg.has(standard) ? standard : undefined
}

const NO_VALUES: ReadonlyMap<Field, string> = new Map()

/** The raw text of each field in `part`; no values when there is no part or it cannot be read skippably. */
async function readProps(
  pkg: OpcPackage,
  part: string | undefined,
  fieldOf: (name: XmlName) => Field | undefined,
): Promise<ReadonlyMap<Field, string>> {
  if (part === undefined) return NO_VALUES
  const reader = new PropsReader(fieldOf)
  try {
    await pkg.parse(part, reader)
  } catch (err) {
    // What was read before the error is dropped with the reader: the part's fields stay empty.
    if (isSkippable(err)) return NO_VALUES
    throw err
  }
  return reader.values
}

/**
 * Collects the text of the root's children that fill a field (with their descendants), up to MAX_FIELD_CHARS
 * characters each; the first one wins.
 */
class PropsReader implements XmlHandler {
  readonly values: Map<Field, string> = new Map()
  private readonly fieldOf: (name: XmlName) => Field | undefined
  /** The number of open elements. */
  private depth = 0
  /** The field being read, from a child of the root. */
  private field: Field | undefined
  private readonly buffer = new StringJoiner()
  /** Whether the field being read reached MAX_FIELD_CHARS: the rest of its text is dropped. */
  private full = false
  /** Whether the field being read has had a character that is not white space: the blanks before it are dropped. */
  private started = false

  constructor(fieldOf: (name: XmlName) => Field | undefined) {
    this.fieldOf = fieldOf
  }

  start(name: XmlName): void {
    this.depth++
    if (this.depth !== 2) return
    const field = this.fieldOf(name)
    if (field !== undefined && !this.values.has(field)) this.field = field
  }

  end(): void {
    if (this.depth === 2 && this.field !== undefined) {
      this.values.set(this.field, this.buffer.take())
      this.field = undefined
      this.full = false
      this.started = false
    }
    this.depth--
  }

  text(event: string): void {
    if (this.field === undefined || this.full) return
    // White space before the first other character is neither counted towards the cap nor kept (the value is trimmed
    // anyway, with the same definition of white space).
    let text = event
    if (!this.started) {
      text = event.trimStart()
      if (text === '') return
      this.started = true
    }
    const room = MAX_FIELD_CHARS - this.buffer.length
    if (text.length <= room) {
      // A whole event already owns its memory (parseXml detaches what it delivers).
      this.buffer.append(text)
      return
    }
    this.full = true
    // Events end between code points, so only the cut can split a surrogate pair: it then ends before the pair.
    const c = text.charCodeAt(room - 1)
    const end = c >= 0xd800 && c <= 0xdbff ? room - 1 : room
    // A copy: a slice of the event would keep all of it alive.
    this.buffer.append(detach(text.slice(0, end)))
  }
}
