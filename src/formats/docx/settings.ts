import type { OpcPackage } from '../../opc/package'
import { NS } from '../../xml/namespaces'
import { unexpectedRoot, type XmlAttrs, type XmlHandler, type XmlName } from '../../xml/parse'
import { isOn } from '../../xml/xsd'

/** What the reader uses of a document's settings part (word/settings.xml). */
export interface Settings {
  /** `w:evenAndOddHeaders` is on: even pages show the `even` headers and footers. */
  readonly evenAndOddHeaders: boolean
}

/**
 * The settings of a document without a settings part, or whose settings part cannot be read: the defaults of
 * ECMA-376.
 */
export const NO_SETTINGS: Settings = Object.freeze({ evenAndOddHeaders: false })

/**
 * Reads the settings part `part` of `pkg`: of the children of its root `w:settings`, the first `w:evenAndOddHeaders`
 * (on by isOn). A root other than `w:settings` throws CORRUPT (unexpectedRoot). Rejects with the errors of
 * OpcPackage.parse.
 */
export async function readSettings(pkg: OpcPackage, part: string): Promise<Settings> {
  const reader = new SettingsReader(part)
  await pkg.parse(part, reader, true)
  return { evenAndOddHeaders: reader.even ?? false }
}

/** Reads the root of a settings part and its children (see readSettings); nothing deeper. */
class SettingsReader implements XmlHandler {
  readonly #part: string
  #depth = 0
  /** The first `w:evenAndOddHeaders` child of the root (isOn); undefined when none came yet. */
  even: boolean | undefined

  constructor(part: string) {
    this.#part = part
  }

  start(name: XmlName, attrs: XmlAttrs): void {
    const depth = ++this.#depth
    if (depth === 1) {
      if (name.ns !== NS.w || name.local !== 'settings') throw unexpectedRoot(name, this.#part)
    } else if (depth === 2 && name.ns === NS.w && name.local === 'evenAndOddHeaders')
      this.even ??= isOn(attrs.get('val', NS.w))
  }

  end(): void {
    this.#depth--
  }

  text(): void {}
}
