// Structure-aware mutations of an XML part: whole elements are deleted, duplicated or moved and attribute values are
// replaced, so the part usually stays well-formed and the reader meets structures no builder writes.
import fc from 'fast-check'

export type XmlMutation =
  | { kind: 'delete'; index: number }
  | { kind: 'duplicate'; index: number; times: number }
  | { kind: 'move'; index: number; to: number }
  | { kind: 'attr'; index: number; value: string }
  | { kind: 'cut'; from: number; length: number }

/** The [start, end) span of every element, in the order of their start tags. A tag that closes nothing is ignored. */
export function elementSpans(xml: string): Array<[start: number, end: number]> {
  const spans: Array<[number, number] | undefined> = []
  const open: Array<{ name: string; start: number; slot: number }> = []
  const tag = /<(\/?)([^\s>/!?]+)(?:[^>"']|"[^"]*"|'[^']*')*?(\/?)>/g
  for (let m = tag.exec(xml); m !== null; m = tag.exec(xml)) {
    const end = m.index + m[0].length
    if (m[1] === '/') {
      for (let i = open.length - 1; i >= 0; i--) {
        const o = open[i]
        if (o !== undefined && o.name === m[2]) {
          spans[o.slot] = [o.start, end]
          open.length = i
          break
        }
      }
    } else if (m[3] === '/') spans.push([m.index, end])
    else {
      open.push({ name: m[2] as string, start: m.index, slot: spans.length })
      spans.push(undefined)
    }
  }
  return spans.filter((s): s is [number, number] => s !== undefined)
}

/** The [start, end) span of every double-quoted attribute value. */
export function attrSpans(xml: string): Array<[start: number, end: number]> {
  const spans: Array<[number, number]> = []
  const attr = /\s[\w:.-]+="([^"<]*)"/g
  for (let m = attr.exec(xml); m !== null; m = attr.exec(xml)) {
    const end = m.index + m[0].length - 1
    spans.push([end - (m[1] as string).length, end])
  }
  return spans
}

/** `xml` with one mutation applied. Every index wraps around; the root element (the first span) is never the target. */
export function mutateXml(xml: string, m: XmlMutation): string {
  if (m.kind === 'attr') {
    const spans = attrSpans(xml)
    const span = spans[m.index % Math.max(1, spans.length)]
    return span === undefined ? xml : xml.slice(0, span[0]) + m.value + xml.slice(span[1])
  }
  if (m.kind === 'cut') {
    const at = m.from % (xml.length + 1)
    return xml.slice(0, at) + xml.slice(Math.min(xml.length, at + (m.length % 64)))
  }
  const spans = elementSpans(xml)
  if (spans.length < 2) return xml
  const [a, b] = spans[1 + (m.index % (spans.length - 1))] as [number, number]
  if (m.kind === 'delete') return xml.slice(0, a) + xml.slice(b)
  if (m.kind === 'duplicate') return xml.slice(0, b) + xml.slice(a, b).repeat(1 + (m.times % 3)) + xml.slice(b)
  // move: the element goes right before another element, unless that one starts inside it
  const [c] = spans[1 + (m.to % (spans.length - 1))] as [number, number]
  if (c >= a && c < b) return xml
  const piece = xml.slice(a, b)
  return c < a
    ? xml.slice(0, c) + piece + xml.slice(c, a) + xml.slice(b)
    : xml.slice(0, a) + xml.slice(b, c) + piece + xml.slice(c)
}

/** Boundary values for the attributes a reader interprets: numbers at and past the limits, booleans, ids, references. */
const VALUES = [
  '',
  '0',
  '1',
  '-1',
  '2147483647',
  '2147483648',
  '4294967296',
  '1e309',
  'NaN',
  'true',
  'false',
  '__proto__',
  'rId0',
  'rId999999',
  '../../../x',
  'A1',
  'XFD1048576',
  'A0',
  'x'.repeat(300),
]
const big = fc.nat(1_000_000)

export const xmlMutation: fc.Arbitrary<XmlMutation> = fc.oneof(
  { weight: 3, arbitrary: fc.record({ kind: fc.constant('delete' as const), index: big }) },
  { weight: 3, arbitrary: fc.record({ kind: fc.constant('duplicate' as const), index: big, times: big }) },
  { weight: 3, arbitrary: fc.record({ kind: fc.constant('move' as const), index: big, to: big }) },
  {
    weight: 3,
    arbitrary: fc.record({ kind: fc.constant('attr' as const), index: big, value: fc.constantFrom(...VALUES) }),
  },
  { weight: 1, arbitrary: fc.record({ kind: fc.constant('cut' as const), from: big, length: big }) },
)
