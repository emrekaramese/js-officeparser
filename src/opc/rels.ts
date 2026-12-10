import { NS } from '../xml/namespaces'
import type { XmlAttrs, XmlHandler, XmlName } from '../xml/parse'
import { resolveTarget, resolveTargetUndecoded } from './part-name'

/** One relationship of a part (or of the package). */
export interface Relationship {
  readonly id: string
  /** The relationship type URI, as written. */
  readonly type: string
  /** The last path segment of `type` ('slide', 'officeDocument', …), the same for Transitional and Strict. */
  readonly kind: string
  /**
   * A part name (see resolveTarget), or its undecoded form (see resolveTargetUndecoded) when only that names an entry
   * of the archive; for an external relationship, the target as written.
   */
  readonly target: string
  /** TargetMode="External": the target is outside the package and is never followed. */
  readonly external: boolean
}

/** The last path segment of a relationship type URI. */
export function relKind(type: string): string {
  return type.slice(type.lastIndexOf('/') + 1)
}

/**
 * Collects the relationships of a rels part in document order, internal targets resolved against `sourcePart`.
 * A Relationship without a Type or a Target is left out; a missing Id reads as ''.
 */
export class RelsReader implements XmlHandler {
  readonly relationships: Relationship[] = []
  private readonly sourcePart: string
  private readonly has: (part: string) => boolean

  /** `has` tells whether the archive has an entry of a name (see resolveInternal). */
  constructor(sourcePart: string, has: (part: string) => boolean) {
    this.sourcePart = sourcePart
    this.has = has
  }

  start(name: XmlName, attrs: XmlAttrs): void {
    if (name.ns !== NS.pr || name.local !== 'Relationship') return
    const type = attrs.get('Type')
    const target = attrs.get('Target')
    if (type === undefined || target === undefined) return
    const external = attrs.get('TargetMode') === 'External'
    this.relationships.push({
      id: attrs.get('Id') ?? '',
      type,
      kind: relKind(type),
      target: external ? target : this.resolveInternal(target),
      external,
    })
  }

  end(): void {}

  text(): void {}

  /**
   * The decoded part name of `target`, unless the archive has no such entry but has one under the undecoded name:
   * some producers (System.IO.Packaging) store URI-escaped item names such as `ppt/notes%201.xml`.
   */
  private resolveInternal(target: string): string {
    const decoded = resolveTarget(this.sourcePart, target)
    if (this.has(decoded)) return decoded
    const undecoded = resolveTargetUndecoded(this.sourcePart, target)
    return undecoded !== decoded && this.has(undecoded) ? undecoded : decoded
  }
}
