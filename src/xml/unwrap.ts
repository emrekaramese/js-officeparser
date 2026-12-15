import { isKnownNs } from './namespaces'
import type { XmlAttrs, XmlHandler, XmlName } from './parse'

/**
 * Passes `inner` every event except the start and end of elements, below the root, whose namespace isKnownNs() does
 * not know (the empty namespace included): their children and text reach `inner` as if they were not there (D02).
 * The parser has already dropped the elements of mc:Ignorable namespaces and chosen one branch of each
 * mc:AlternateContent, and it bounds the nesting (maxXmlDepth), so the stack kept here is bounded too.
 */
export function unwrapUnknown(inner: XmlHandler): XmlHandler {
  /** Whether each open element is a wrapper whose start and end are not passed on, outermost first. */
  const wrappers: boolean[] = []
  return {
    start(name: XmlName, attrs: XmlAttrs): void {
      const wrapper = wrappers.length > 0 && !isKnownNs(name.ns)
      wrappers.push(wrapper)
      if (!wrapper) inner.start(name, attrs)
    },
    end(name: XmlName): void {
      if (wrappers.pop() !== true) inner.end(name)
    },
    text(text: string): void {
      inner.text(text)
    },
  }
}
