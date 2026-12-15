// unwrapUnknown (D02): below the root, the start and end of elements of namespaces the readers do not know are not
// passed on; their children and text are.
import { resolveOptions } from '../../../src/api/options.ts'
import { createCtx } from '../../../src/core/context.ts'
import { parseXml, type XmlHandler, type XmlName } from '../../../src/xml/parse.ts'
import { unwrapUnknown } from '../../../src/xml/unwrap.ts'

// The real URIs: NS.p is the canonical key 'p', and xmlns:p="p" would count as known only by accident.
const P_URI = 'http://schemas.openxmlformats.org/presentationml/2006/main'
const P_STRICT = 'http://purl.oclc.org/ooxml/presentationml/main'
const MC = 'xmlns:mc="http://schemas.openxmlformats.org/markup-compatibility/2006"'

/** The events unwrapUnknown passes on for `xml`: '<ns:local>', '</ns:local>' (ns: the key or the URI) and '"text"'. */
const events = async (xml: string): Promise<string[]> => {
  const ev: string[] = []
  const name = (n: XmlName) => (n.ns === '' ? n.local : `${n.ns}:${n.local}`)
  const h: XmlHandler = {
    start: (n) => ev.push(`<${name(n)}>`),
    end: (n) => ev.push(`</${name(n)}>`),
    text: (t) => ev.push(JSON.stringify(t)),
  }
  async function* one() {
    yield new TextEncoder().encode(xml)
  }
  await parseXml(one(), unwrapUnknown(h), createCtx(resolveOptions({})), 'x.xml')
  return ev
}

it('hides the start and end of unknown wrappers below the root and passes their children', async () => {
  for (const uri of [P_URI, P_STRICT])
    expect(await events(`<p:r xmlns:p="${uri}" xmlns:x="urn:x"><x:w><p:a/>t<x:v><p:b/></x:v></x:w></p:r>`)).toEqual([
      '<p:r>',
      '<p:a>',
      '</p:a>',
      '"t"',
      '<p:b>',
      '</p:b>',
      '</p:r>',
    ])
})
it('keeps an unknown root and hides unknown and namespace-less elements below it', async () => {
  expect(await events('<x:root xmlns:x="urn:x"><y>t</y><x:z/></x:root>')).toEqual([
    '<urn:x:root>',
    '"t"',
    '</urn:x:root>',
  ])
})
it('leaves ignorable namespaces and the depth limit to the parser', async () => {
  const ignorable = `<p:r xmlns:p="${P_URI}" xmlns:x="urn:x" ${MC} mc:Ignorable="x"><x:w><p:a/></x:w><p:b/></p:r>`
  expect(await events(ignorable)).toEqual(['<p:r>', '<p:b>', '</p:b>', '</p:r>'])
  const deep = `<p:r xmlns:p="${P_URI}" xmlns:x="urn:x">${'<x:w>'.repeat(600)}${'</x:w>'.repeat(600)}</p:r>`
  await expect(events(deep)).rejects.toMatchObject({ code: 'LIMIT_EXCEEDED', limit: 'maxXmlDepth' })
})
