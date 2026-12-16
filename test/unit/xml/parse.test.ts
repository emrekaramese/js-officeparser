import { DocError } from '../../../src/api/errors.ts'
import { resolveOptions } from '../../../src/api/options.ts'
import { createCtx } from '../../../src/core/context.ts'
import { canonicalNs, isKnownNs, NS } from '../../../src/xml/namespaces.ts'
import { PARSE_SLICE, parseXml, unexpectedRoot, type XmlHandler } from '../../../src/xml/parse.ts'
import { XmlSyntaxError, XmlTokenizer } from '../../../src/xml/tokenizer.ts'
import { MiB, peakBytes, retainedBytes } from '../../helpers/heap.ts'

const enc = (s: string) => new TextEncoder().encode(s)

const run = async (xml: string) => {
  const ev: string[] = []
  const h: XmlHandler = {
    start: (n, a) =>
      ev.push(
        `+${n.ns}:${n.local}${a.get('id') ? `#${a.get('id')}` : ''}${a.get('id', 'r') ? `@${a.get('id', 'r')}` : ''}`,
      ),
    end: (n) => ev.push(`-${n.local}`),
    text: (t) => ev.push(JSON.stringify(t)),
  }
  async function* one() {
    yield new TextEncoder().encode(xml)
  }
  await parseXml(one(), h, createCtx(resolveOptions({})), 'x.xml')
  return ev.join(' ')
}
const P = 'xmlns:p="http://schemas.openxmlformats.org/presentationml/2006/main"'
const PS = 'xmlns:q="http://purl.oclc.org/ooxml/presentationml/main"'
const R = 'xmlns:r="http://schemas.openxmlformats.org/officeDocument/2006/relationships"'
const MC = 'xmlns:mc="http://schemas.openxmlformats.org/markup-compatibility/2006"'
const A = 'xmlns:a="http://schemas.openxmlformats.org/drawingml/2006/main"'

/** Collects events like `run`, without attributes, feeding the part in the given byte chunks. */
/**
 * Parses `chunks` and lists the events. With `still`, a tick reads the clock first, so that a clock stubbed to stand
 * still has the parse slice its chunks from the first one (Scheduler.clockStill).
 */
const runChunks = async (chunks: Uint8Array[], opts: object = {}, still = false) => {
  const ev: string[] = []
  const h: XmlHandler = {
    start: (n) => ev.push(`+${n.ns}:${n.local}`),
    end: (n) => ev.push(`-${n.local}`),
    text: (t) => ev.push(JSON.stringify(t)),
  }
  async function* gen() {
    yield* chunks
  }
  const ctx = createCtx(resolveOptions(opts))
  if (still) await ctx.scheduler.tick()
  await parseXml(gen(), h, ctx, 'x.xml')
  return ev.join(' ')
}
/** Splits `bytes` into chunks of `size` bytes. */
const split = (bytes: Uint8Array, size: number) => {
  const out: Uint8Array[] = []
  for (let i = 0; i < bytes.length; i += size) out.push(bytes.subarray(i, i + size))
  return out
}
const caught = async (p: Promise<unknown>): Promise<unknown> => {
  try {
    await p
  } catch (err) {
    return err
  }
  return expect.unreachable('expected a rejection')
}

it('resolves prefixes to canonical keys (Strict = Transitional)', async () => {
  expect(await run(`<p:sld ${P} ${R}><p:x r:id="rId1" id="5"/></p:sld>`)).toBe('+p:sld +p:x#5@rId1 -x -sld')
  expect(await run(`<q:sld ${PS}><q:x/></q:sld>`)).toBe('+p:sld +p:x -x -sld')
})
it('skips ignorable unknown namespaces', async () => {
  expect(await run(`<p:a ${P} ${MC} xmlns:z="urn:zz" mc:Ignorable="z"><z:b>gone</z:b><p:c>kept</p:c></p:a>`)).toBe(
    '+p:a +p:c "kept" -c -a',
  )
})
it('uses the first Choice when it has text, otherwise Fallback', async () => {
  expect(
    await run(
      `<p:a ${P} ${MC}><mc:AlternateContent><mc:Choice Requires="x"><p:t>new</p:t></mc:Choice><mc:Fallback><p:t>old</p:t></mc:Fallback></mc:AlternateContent></p:a>`,
    ),
  ).toBe('+p:a +p:t "new" -t -a')
  expect(
    await run(
      `<p:a ${P} ${MC}><mc:AlternateContent><mc:Choice Requires="x"><p:pic/></mc:Choice><mc:Fallback><p:t>old</p:t></mc:Fallback></mc:AlternateContent></p:a>`,
    ),
  ).toBe('+p:a +p:t "old" -t -a')
})
it('a Choice holding a:graphicData wins over a text Fallback', async () => {
  const A = 'xmlns:a="http://schemas.openxmlformats.org/drawingml/2006/main"'
  expect(
    await run(
      `<p:a ${P} ${A} ${MC}><mc:AlternateContent><mc:Choice xmlns:cx1="http://schemas.microsoft.com/office/drawing/2015/9/8/chartex" Requires="cx1"><a:graphicData uri="http://schemas.microsoft.com/office/drawing/2014/chartex"/></mc:Choice><mc:Fallback><p:t>This chart isn't available</p:t></mc:Fallback></mc:AlternateContent></p:a>`,
    ),
  ).toBe('+p:a +a:graphicData -graphicData -a')
})
it('keeps namespace declarations made on mc elements and ignores unknown prefixes in Ignorable/Requires', async () => {
  expect(
    await run(
      `<p:a ${P} ${MC}><mc:AlternateContent><mc:Choice xmlns:a14="http://schemas.microsoft.com/office/drawing/2010/main" Requires="a14"><a14:m><p:t>x</p:t></a14:m></mc:Choice></mc:AlternateContent></p:a>`,
    ),
  ).toBe('+p:a +http://schemas.microsoft.com/office/drawing/2010/main:m +p:t "x" -t -m -a')
  expect(await run(`<p:a ${P} ${MC} mc:Ignorable="zz"><p:t>ok</p:t></p:a>`)).toBe('+p:a +p:t "ok" -t -a')
})
it('merges adjacent text and maps syntax errors to CORRUPT with part', async () => {
  expect(await run(`<p:a ${P}>x<![CDATA[y]]>z</p:a>`)).toBe('+p:a "xyz" -a')
  await expect(run('<a:b/>')).rejects.toMatchObject({ code: 'CORRUPT', part: 'x.xml' })
})
it('sends text joined from many pieces in consecutive pieces of 16 Ki characters, never holding it whole', async () => {
  const pieces: string[] = []
  const handler: XmlHandler = { start: () => {}, end: () => {}, text: (t) => pieces.push(t) }
  async function* one() {
    // One text piece per reference and per run of text between them.
    yield enc(`<p:a ${P}><p:t>${'a&lt;'.repeat(50_000)}</p:t><p:t>b</p:t></p:a>`)
  }
  await parseXml(one(), handler, createCtx(resolveOptions({})), 'x.xml')
  expect(pieces.map((p) => p.length)).toEqual([...Array(6).fill(16_384), 1_696, 1])
  expect(pieces.join('')).toBe(`${'a<'.repeat(50_000)}b`)
})

it('never skips the root element as ignorable (D06)', async () => {
  expect(
    await run(`<z:root xmlns:z="urn:zz" ${MC} mc:Ignorable="z"><z:b>gone</z:b><p:c ${P}>kept</p:c></z:root>`),
  ).toBe('+urn:zz:root +p:c "kept" -c -root')
})

it('does not skip a known namespace that mc:Ignorable names (w14)', async () => {
  const W14 = 'xmlns:w14="http://schemas.microsoft.com/office/word/2010/wordml"'
  expect(await run(`<p:a ${P} ${MC} ${W14} mc:Ignorable="w14"><w14:checkbox/></p:a>`)).toBe(
    '+p:a +w14:checkbox -checkbox -a',
  )
})
it('keeps the elements and attributes of the Word 2010 and VML namespaces that mc:Ignorable names', async () => {
  const decls =
    'xmlns:w14="http://schemas.microsoft.com/office/word/2010/wordml"' +
    ' xmlns:wps="http://schemas.microsoft.com/office/word/2010/wordprocessingShape"' +
    ' xmlns:wpg="http://schemas.microsoft.com/office/word/2010/wordprocessingGroup"' +
    ' xmlns:v="urn:schemas-microsoft-com:vml" xmlns:o="urn:schemas-microsoft-com:office:office"'
  const ev: string[] = []
  const h: XmlHandler = {
    start: (n, a) =>
      ev.push(`+${n.ns}:${n.local}[${['w14', 'wps', 'wpg', 'v', 'o'].map((k) => a.get('id', k)).join()}]`),
    end: () => {},
    text: (t) => ev.push(t),
  }
  async function* one() {
    yield enc(
      `<p:a ${P} ${MC} ${decls} mc:Ignorable="w14 wps wpg v o"><p:b w14:id="1" wps:id="2" wpg:id="3" v:id="4" o:id="5"/>` +
        '<w14:c>a</w14:c><wps:c>b</wps:c><wpg:c>c</wpg:c><v:c>d</v:c><o:c>e</o:c></p:a>',
    )
  }
  await parseXml(one(), h, createCtx(resolveOptions({})), 'x.xml')
  expect(ev.join(' ')).toBe(
    '+p:a[,,,,] +p:b[1,2,3,4,5] +w14:c[,,,,] a +wps:c[,,,,] b +wpg:c[,,,,] c +v:c[,,,,] d +o:c[,,,,] e',
  )
})
it('a first Choice whose only text is in a VML element that mc:Ignorable names wins over its Fallback', async () => {
  const V = 'xmlns:v="urn:schemas-microsoft-com:vml"'
  expect(
    await run(
      `<p:a ${P} ${MC} ${V} mc:Ignorable="v"><mc:AlternateContent><mc:Choice><v:x>t</v:x></mc:Choice><mc:Fallback>f</mc:Fallback></mc:AlternateContent></p:a>`,
    ),
  ).toBe('+p:a +v:x "t" -x -a')
})

describe('namespace table', () => {
  it('maps Transitional and Strict URIs to one key and leaves unknown URIs as they are', () => {
    expect(canonicalNs('http://schemas.openxmlformats.org/drawingml/2006/main')).toBe(NS.a)
    expect(canonicalNs('http://purl.oclc.org/ooxml/drawingml/main')).toBe(NS.a)
    expect(canonicalNs('http://purl.oclc.org/ooxml/officeDocument/extendedProperties')).toBe(NS.ep)
    expect(canonicalNs('http://www.w3.org/XML/1998/namespace')).toBe(NS.xml)
    expect(canonicalNs('http://schemas.microsoft.com/office/word/2010/wordml')).toBe(NS.w14)
    expect(canonicalNs('http://schemas.microsoft.com/office/word/2010/wordprocessingShape')).toBe(NS.wps)
    expect(canonicalNs('http://schemas.microsoft.com/office/word/2010/wordprocessingGroup')).toBe(NS.wpg)
    expect(canonicalNs('urn:schemas-microsoft-com:vml')).toBe(NS.v)
    expect(canonicalNs('urn:schemas-microsoft-com:office:office')).toBe(NS.o)
    expect(canonicalNs('urn:zz')).toBe('urn:zz')
    expect(canonicalNs('')).toBe('')
  })
  it('knows only the canonical keys', () => {
    for (const key of Object.values(NS)) expect(isKnownNs(key), key).toBe(true)
    for (const key of ['urn:zz', 'http://schemas.openxmlformats.org/drawingml/2006/main', '', '__proto__', 'toString'])
      expect(isKnownNs(key), key).toBe(false)
  })
})

describe('namespace resolution', () => {
  it('uses the default namespace for elements but not for attributes, and xmlns="" undeclares it', async () => {
    const h: string[] = []
    const handler: XmlHandler = {
      start: (n, a) => h.push(`+${n.ns}:${n.local}[${a.get('id') ?? ''}|${a.get('id', 'p') ?? ''}]`),
      end: () => {},
      text: () => {},
    }
    async function* one() {
      yield enc(
        `<sld xmlns="http://purl.oclc.org/ooxml/presentationml/main" ${P} id="1"><x xmlns="" p:id="2"/><p:y xml:space="preserve"/></sld>`,
      )
    }
    await parseXml(one(), handler, createCtx(resolveOptions({})), 'x.xml')
    expect(h).toEqual(['+p:sld[1|]', '+:x[|2]', '+p:y[|]'])
  })
  it('resolves the xml prefix without a declaration', async () => {
    let space: string | undefined
    const handler: XmlHandler = { start: (_, a) => (space = a.get('space', NS.xml)), end: () => {}, text: () => {} }
    async function* one() {
      yield enc('<a xml:space="preserve"/>')
    }
    await parseXml(one(), handler, createCtx(resolveOptions({})), 'x.xml')
    expect(space).toBe('preserve')
  })
  it('ends a declaration with the element that makes it', async () => {
    expect(await run(`<p:a ${P}><p:b xmlns:p="urn:other"><p:c/></p:b><p:d/></p:a>`)).toBe(
      '+p:a +urn:other:b +urn:other:c -c -b +p:d -d -a',
    )
  })
  it.each([
    ['an undeclared attribute prefix', `<p:a ${P} z:x="1"/>`],
    ['a prefix used outside its scope', `<p:a ${P}><p:b xmlns:z="urn:z"/><z:c/></p:a>`],
    ['an empty prefixed declaration', `<p:a ${P} xmlns:z=""/>`],
    ['declaring the xmlns prefix', `<p:a ${P} xmlns:xmlns="urn:z"/>`],
    ['binding the xml prefix elsewhere', `<p:a ${P} xmlns:xml="urn:z"/>`],
    ['binding a prefix to the xml namespace', `<p:a ${P} xmlns:z="http://www.w3.org/XML/1998/namespace"/>`],
    ['binding the default namespace to the xmlns namespace', `<a xmlns="http://www.w3.org/2000/xmlns/"/>`],
    ['an element with the xmlns prefix', '<xmlns:a/>'],
    ['two colons in a name', `<p:a ${P}><p:b:c/></p:a>`],
    ['an empty local part', `<p:a ${P} p:="1"/>`],
    ['an empty prefix', '<:a/>'],
    ['a local part starting with a digit', `<p:a ${P}><p:1b/></p:a>`],
    [
      'attributes that collide after resolution',
      `<p:a ${P} xmlns:q="http://schemas.openxmlformats.org/presentationml/2006/main" p:x="1" q:x="2"/>`,
    ],
  ])('rejects %s as CORRUPT with the part', async (_, xml) => {
    const err = await caught(run(xml))
    expect(err).toBeInstanceOf(DocError)
    expect(err).toMatchObject({
      code: 'CORRUPT',
      part: 'x.xml',
      message: expect.stringMatching(/^Malformed XML in x\.xml: /),
    })
    expect(err).not.toHaveProperty('format')
  })
  it('accepts 4,096 attributes in a start tag, namespace declarations included, and rejects one more', async () => {
    const attrs = (n: number) => Array.from({ length: n }, (_, i) => ` a${i}=""`).join('')
    // P and MC are two declarations.
    expect(await run(`<p:a ${P} ${MC}${attrs(4_094)}/>`)).toBe('+p:a -a')
    const err = await caught(run(`<p:a ${P} ${MC}${attrs(4_095)}/>`))
    expect(err).toBeInstanceOf(DocError)
    expect(err).toMatchObject({
      code: 'CORRUPT',
      part: 'x.xml',
      message: 'Malformed XML in x.xml: <p:a> has more than 4096 attributes',
    })
  })
  it('checks attribute collisions after resolution in a tag with many attributes', async () => {
    const many = Array.from({ length: 20 }, (_, i) => `p:a${i}="${i}"`).join(' ')
    const Q = 'xmlns:q="http://schemas.openxmlformats.org/presentationml/2006/main"'
    await expect(run(`<p:a ${P} ${Q} ${many} q:a19="x"/>`)).rejects.toMatchObject({ code: 'CORRUPT' })
    expect(await run(`<p:a ${P} ${Q} ${many} q:b="x" a0="y"/>`)).toBe('+p:a -a')
  })
  it('keeps the first value when different URIs share a canonical key', async () => {
    let id: string | undefined
    const handler: XmlHandler = { start: (_, a) => (id = a.get('id', NS.p)), end: () => {}, text: () => {} }
    async function* one() {
      yield enc(`<p:a ${P} ${PS} p:id="1" q:id="2"/>`)
    }
    await parseXml(one(), handler, createCtx(resolveOptions({})), 'x.xml')
    expect(id).toBe('1')
  })
})

describe('markup compatibility', () => {
  it('drops attributes in ignorable namespaces, on the element itself and below', async () => {
    const seen: string[] = []
    const handler: XmlHandler = {
      start: (n, a) => seen.push(`${n.local}:${a.get('v', 'urn:zz') ?? '-'}:${a.get('v', 'urn:yy') ?? '-'}`),
      end: () => {},
      text: () => {},
    }
    async function* one() {
      yield enc(
        `<p:a ${P} ${MC} xmlns:z="urn:zz" xmlns:y="urn:yy" mc:Ignorable="z" z:v="1" y:v="2"><p:b z:v="3" y:v="4"/></p:a>`,
      )
    }
    await parseXml(one(), handler, createCtx(resolveOptions({})), 'x.xml')
    expect(seen).toEqual(['a:-:2', 'b:-:4'])
  })
  it('scopes Ignorable to its element and resolves it with the declarations on that element', async () => {
    expect(
      await run(
        `<p:a ${P} ${MC}><p:b xmlns:z="urn:zz" mc:Ignorable="z"><z:c>gone</z:c></p:b><p:d xmlns:z="urn:zz"><z:c>kept</z:c></p:d></p:a>`,
      ),
    ).toBe('+p:a +p:b -b +p:d +urn:zz:c "kept" -c -d -a')
  })
  it('counts a namespace once per element however often its Ignorable names it', async () => {
    // Two prefixes for one namespace, repeated: closing the inner element leaves the outer one's Ignorable in force,
    // and closing that ends it.
    const Z = 'xmlns:z="urn:zz" xmlns:y="urn:zz"'
    expect(
      await run(
        `<p:a ${P} ${MC}><p:b ${Z} mc:Ignorable=" z\ty\r\nz "><p:c mc:Ignorable="z y z y"><z:x>gone</z:x></p:c><y:x>gone</y:x></p:b><p:d ${Z}><z:x>kept</z:x></p:d></p:a>`,
      ),
    ).toBe('+p:a +p:b +p:c -c -b +p:d +urn:zz:x "kept" -x -d -a')
  })
  it('never ignores known namespaces, whatever prefix they use', async () => {
    expect(await run(`<p:a ${P} ${MC} ${PS} mc:Ignorable="q p mc"><q:b>kept</q:b></p:a>`)).toBe(
      '+p:a +p:b "kept" -b -a',
    )
  })
  it('skips an element whose own Ignorable names its namespace', async () => {
    expect(await run(`<p:a ${P} ${MC}><z:b xmlns:z="urn:zz" mc:Ignorable="z">gone</z:b><p:c/></p:a>`)).toBe(
      '+p:a +p:c -c -a',
    )
  })
  it('emits a Choice without text when there is no Fallback', async () => {
    expect(
      await run(
        `<p:a ${P} ${MC}><mc:AlternateContent><mc:Choice Requires="x"><p:pic> </p:pic></mc:Choice></mc:AlternateContent></p:a>`,
      ),
    ).toBe('+p:a +p:pic " " -pic -a')
  })
  it('only the first Choice is considered; later Choices are skipped', async () => {
    const ac = (first: string) =>
      `<p:a ${P} ${MC}><mc:AlternateContent><mc:Choice Requires="x">${first}</mc:Choice><mc:Choice Requires="y"><p:t>second</p:t></mc:Choice><mc:Fallback><p:t>old</p:t></mc:Fallback></mc:AlternateContent></p:a>`
    expect(await run(ac('<p:t>first</p:t>'))).toBe('+p:a +p:t "first" -t -a')
    expect(await run(ac('<p:pic/>'))).toBe('+p:a +p:t "old" -t -a')
  })
  it('uses a Fallback that comes before any Choice and drops strays inside AlternateContent', async () => {
    expect(
      await run(
        `<p:a ${P} ${MC}><mc:AlternateContent>stray<p:x>stray</p:x><mc:Fallback><p:t>old</p:t></mc:Fallback><mc:Choice><p:t>new</p:t></mc:Choice></mc:AlternateContent></p:a>`,
      ),
    ).toBe('+p:a +p:t "old" -t -a')
  })
  it('judges a Choice by what its nested AlternateContent produces', async () => {
    const inner = (choice: string, fallback: string) =>
      `<mc:AlternateContent><mc:Choice>${choice}</mc:Choice><mc:Fallback>${fallback}</mc:Fallback></mc:AlternateContent>`
    const outer = (choice: string) =>
      `<p:a ${P} ${MC}><mc:AlternateContent><mc:Choice><p:g>${choice}</p:g></mc:Choice><mc:Fallback><p:t>outer</p:t></mc:Fallback></mc:AlternateContent></p:a>`
    // Text in the inner Choice proves both Choices: neither Fallback is sent.
    expect(await run(outer(inner('<p:t>in</p:t>', '<p:t>inner</p:t>')))).toBe('+p:a +p:g +p:t "in" -t -g -a')
    expect(await run(outer(inner('<p:pic/>', '<p:t>inner</p:t>')))).toBe('+p:a +p:g +p:t "inner" -t -g -a')
    expect(await run(outer(inner('<p:pic/>', '<p:pic/>')))).toBe('+p:a +p:t "outer" -t -a')
  })
  it('keeps a nested Choice without Fallback in place until its outer Choice is decided', async () => {
    const nested =
      '<mc:AlternateContent><mc:Choice><p:pic/></mc:Choice><mc:Choice><p:t>no</p:t></mc:Choice></mc:AlternateContent>'
    const outer = (rest: string, fallback: string) =>
      `<p:a ${P} ${MC}><mc:AlternateContent><mc:Choice><p:g>${nested}${rest}</p:g></mc:Choice>${fallback}</mc:AlternateContent></p:a>`
    const fallback = '<mc:Fallback><p:t>old</p:t></mc:Fallback>'
    // Text after the nested AlternateContent proves the outer Choice: both are sent, in document order.
    expect(await run(outer('<p:t>x</p:t>', fallback))).toBe('+p:a +p:g +p:pic -pic +p:t "x" -t -g -a')
    // Nothing proves it: the outer Fallback replaces both, or without one both are sent.
    expect(await run(outer('', fallback))).toBe('+p:a +p:t "old" -t -a')
    expect(await run(outer('', ''))).toBe('+p:a +p:g +p:pic -pic -g -a')
  })
  it('passes stray Choice and Fallback elements through without sending them', async () => {
    expect(
      await run(`<p:a ${P} ${MC}><mc:Choice><p:t>c</p:t></mc:Choice><mc:Fallback><p:t>f</p:t></mc:Fallback></p:a>`),
    ).toBe('+p:a +p:t "c" -t +p:t "f" -t -a')
  })
  it('merges text across the hidden mc elements', async () => {
    expect(
      await run(
        `<p:t ${P} ${MC}>a<mc:AlternateContent><mc:Choice>b</mc:Choice><mc:Fallback>x</mc:Fallback></mc:AlternateContent>c</p:t>`,
      ),
    ).toBe('+p:t "abc" -t')
  })
  it('streams a Choice once it is known to be productive', async () => {
    const ev: string[] = []
    const handler: XmlHandler = {
      start: (n) => ev.push(`+${n.local}`),
      end: (n) => ev.push(`-${n.local}`),
      text: (t) => ev.push(JSON.stringify(t)),
    }
    let seenBeforeChoiceEnd: string[] = []
    async function* gen() {
      yield enc(`<p:a ${P} ${A} ${MC}><mc:AlternateContent><mc:Choice><p:pic/><p:t>new</p:t><a:graphicData/>`)
      seenBeforeChoiceEnd = [...ev]
      yield enc('</mc:Choice><mc:Fallback><p:t>old</p:t></mc:Fallback></mc:AlternateContent></p:a>')
    }
    await parseXml(gen(), handler, createCtx(resolveOptions({})), 'x.xml')
    expect(seenBeforeChoiceEnd).toEqual(['+a', '+pic', '-pic', '+t', '"new"', '-t', '+graphicData', '-graphicData'])
    expect(ev.join(' ')).toBe('+a +pic -pic +t "new" -t +graphicData -graphicData -a')
  })
  it('holds the namespace of the names of mc:ProcessContent once, however many names and elements give it', async () => {
    // 16 open elements, each naming 64 elements of one namespace whose URI is 256 Ki characters long: a copy of the
    // URI for each name would hold 256 MiB.
    const names = Array.from({ length: 64 }, (_, i) => `z:n${i}`).join(' ')
    const xml =
      `<p:a ${P} ${MC} xmlns:z="urn:${'u'.repeat(256 * 1024)}" mc:Ignorable="z">` +
      `${`<p:b mc:ProcessContent="${names}">`.repeat(16)}<z:n0>in</z:n0>${'</p:b>'.repeat(16)}</p:a>`
    let held = Number.POSITIVE_INFINITY
    const base = retainedBytes()
    const handler: XmlHandler = { start: () => {}, end: () => {}, text: () => (held = retainedBytes() - base) }
    async function* one() {
      yield enc(xml)
    }
    await parseXml(one(), handler, createCtx(resolveOptions({})), 'x.xml')
    expect(held).toBeLessThan(8 * MiB)
  })
  it('never skips an a14:m equation as ignorable: its Choice wins over the Fallback (XP-25)', async () => {
    const A14 = 'http://schemas.microsoft.com/office/drawing/2010/main'
    const xml =
      `<p:a ${P} ${MC} xmlns:a14="${A14}" mc:Ignorable="a14"><a14:m><p:t>πr</p:t></a14:m><a14:other><p:t>gone</p:t></a14:other>` +
      '<mc:AlternateContent><mc:Choice Requires="a14"><a14:m><p:t>eq</p:t></a14:m></mc:Choice>' +
      '<mc:Fallback><p:t>resim</p:t></mc:Fallback></mc:AlternateContent></p:a>'
    expect(await run(xml)).toBe(`+p:a +${A14}:m +p:t "πr" -t -m +${A14}:m +p:t "eq" -t -m -a`)
  })
  it('mc:ProcessContent reads the content of an ignored element, by name or for a whole namespace (CEK-16)', async () => {
    const Z = 'xmlns:z="urn:zz" xmlns:y="urn:yy"'
    expect(
      await run(
        `<p:a ${P} ${MC} ${Z} mc:Ignorable="z y" mc:ProcessContent="z:wrap y:*"><z:wrap><p:t>in</p:t></z:wrap><z:other><p:t>gone</p:t></z:other><y:any><p:t>all</p:t></y:any></p:a>`,
      ),
    ).toBe('+p:a +p:t "in" -t +p:t "all" -t -a')
    // Scoped to its element, like mc:Ignorable.
    expect(
      await run(
        `<p:a ${P} ${MC} ${Z} mc:Ignorable="z"><p:b mc:ProcessContent="z:wrap"><z:wrap>kept</z:wrap></p:b><z:wrap>gone</z:wrap></p:a>`,
      ),
    ).toBe('+p:a +p:b "kept" -b -a')
    // It changes nothing for an element that is not ignored; names it cannot resolve are left out.
    expect(await run(`<p:a ${P} ${MC} ${Z} mc:ProcessContent="z:wrap nope:x wrap p:t"><z:wrap>x</z:wrap></p:a>`)).toBe(
      '+p:a +urn:zz:wrap "x" -wrap -a',
    )
  })
  it('reads at most 64 names of one mc:ProcessContent', async () => {
    const names = Array.from({ length: 65 }, (_, i) => `z:n${i}`).join(' ')
    expect(
      await run(
        `<p:a ${P} ${MC} xmlns:z="urn:zz" mc:Ignorable="z" mc:ProcessContent="${names}"><z:n63>in</z:n63><z:n64>out</z:n64></p:a>`,
      ),
    ).toBe('+p:a "in" -a')
  })
  it('a Choice that requires a namespace outside Office is not a candidate: the next Choice or the Fallback is (DOCX-23, CEK-16)', async () => {
    const W14 = 'xmlns:w14="http://schemas.microsoft.com/office/word/2010/wordml"'
    const ac = (choices: string, fallback = '<mc:Fallback><p:t>old</p:t></mc:Fallback>') =>
      `<p:a ${P} ${MC} xmlns:v9="urn:vendor:future" ${W14}><mc:AlternateContent>${choices}${fallback}</mc:AlternateContent></p:a>`
    const future = '<mc:Choice Requires="v9"><p:t>future</p:t></mc:Choice>'
    expect(await run(ac(future))).toBe('+p:a +p:t "old" -t -a')
    expect(await run(ac(`${future}<mc:Choice Requires="w14"><p:t>new</p:t></mc:Choice>`))).toBe('+p:a +p:t "new" -t -a')
    // One prefix of several is enough to refuse it.
    expect(await run(ac('<mc:Choice Requires=" w14\tv9 "><p:t>future</p:t></mc:Choice>'))).toBe('+p:a +p:t "old" -t -a')
    // Without a Fallback it gives nothing.
    expect(await run(ac(future, ''))).toBe('+p:a -a')
    // An unbound prefix and a known namespace under any prefix are understood.
    expect(await run(ac('<mc:Choice Requires="nope"><p:t>new</p:t></mc:Choice>'))).toBe('+p:a +p:t "new" -t -a')
    expect(
      await run(
        ac(
          '<mc:Choice xmlns:q="http://purl.oclc.org/ooxml/presentationml/main" Requires="q"><p:t>new</p:t></mc:Choice>',
        ),
      ),
    ).toBe('+p:a +p:t "new" -t -a')
  })
})

describe('the bound on a held Choice', () => {
  const comment = (chars: number) => `<!--${'c'.repeat(chars)}-->`
  const fallback = '</mc:Choice><mc:Fallback><p:t>old</p:t></mc:Fallback></mc:AlternateContent></p:a>'
  /**
   * Feeds `chunks` one by one; returns the events seen before the last chunk is read, and all of them. Adjacent text is
   * joined, as a handler does (a long text may come in several pieces, see XmlHandler.text); text longer than 16
   * characters is listed by its length, so that a failed comparison stays cheap.
   */
  const runHeld = async (chunks: string[]) => {
    const ev: string[] = []
    let text = ''
    const shown = () => (text.length > 16 ? `<${text.length} chars>` : JSON.stringify(text))
    const flush = () => {
      if (text !== '') ev.push(shown())
      text = ''
    }
    const handler: XmlHandler = {
      start: (n) => {
        flush()
        ev.push(`+${n.local}`)
      },
      end: (n) => {
        flush()
        ev.push(`-${n.local}`)
      },
      text: (t) => {
        text += t
      },
    }
    let before = ''
    async function* gen() {
      for (const [i, chunk] of chunks.entries()) {
        if (i === chunks.length - 1) before = [...ev, ...(text === '' ? [] : [shown()])].join(' ')
        yield enc(chunk)
      }
    }
    await parseXml(gen(), handler, createCtx(resolveOptions({})), 'x.xml')
    flush()
    return { before, all: ev.join(' ') }
  }

  it('streams an undecided Choice that outgrows the held-event bound, and drops its Fallback', async () => {
    const head = `<p:a ${P} ${MC}><mc:AlternateContent><mc:Choice><p:g>`
    // Each in one chunk (parsed in slices of PARSE_SLICE bytes), so only the estimated size of the held events counts.
    // An empty element is held as about 200 bytes: 20,000 of them pass the 1 MiB bound, as do 2 MiB of whitespace or of
    // attribute values.
    const ws = ' '.repeat(2 * MiB)
    const value = 'v'.repeat(MiB / 2)
    const cases = [
      ['<p:x/>'.repeat(20_000), `+a +g ${'+x -x '.repeat(20_000)}-g`],
      [ws, `+a +g <${ws.length} chars> -g`],
      [`<p:x v="${value}"/>`.repeat(4), `+a +g ${'+x -x '.repeat(4)}-g`],
    ]
    for (const [content, sent] of cases) {
      const big = await runHeld([`${head}${content}</p:g>`, fallback])
      expect(big.before).toBe(sent)
      expect(big.all).toBe(`${sent} -a`)
    }
    // Well below the bound, the Choice is held and its Fallback replaces it.
    const small = await runHeld([`${head}${'<p:x/>'.repeat(1_000)} <p:x v="${value}"/></p:g>`, fallback])
    expect(small.before).toBe('+a')
    expect(small.all).toBe('+a +t "old" -t -a')
  })
  it('counts only the events still held toward the bound', async () => {
    // About 400 KB estimated each: one stays below the bound, four together pass it.
    const body = '<p:x/>'.repeat(2_000)
    const ac = (choice: string, fallback: string) =>
      `<mc:AlternateContent><mc:Choice>${choice}</mc:Choice><mc:Fallback>${fallback}</mc:Fallback></mc:AlternateContent>`
    const dropped = ac(body, '')
    const proved = ac(`${body}<p:t>t</p:t>`, '')
    // Choices dropped for their Fallback, Choices sent once text proves them, and Choices dropped inside an undecided
    // Choice leave nothing counted: the undecided outer Choice and the last one still yield to their Fallbacks.
    const nested = ac(`<p:g>${dropped.repeat(4)}</p:g>`, '<p:t>outer</p:t>')
    const last = ac('<p:pic/>', '<p:t>old</p:t>')
    expect(await run(`<p:a ${P} ${MC}>${dropped.repeat(4)}${proved.repeat(4)}${nested}${last}</p:a>`)).toBe(
      `+p:a ${`${'+p:x -x '.repeat(2_000)}+p:t "t" -t `.repeat(4)}+p:t "outer" -t +p:t "old" -t -a`,
    )
  })
  it('counts nothing for input it does not hold, however the bytes are split', async () => {
    // Comments are not held: 3 MiB of them leave the Choice to its Fallback.
    const head = `<p:a ${P} ${MC}><mc:AlternateContent><mc:Choice><p:x/>`
    const commented = await runHeld([head, comment(3 * MiB), '<p:y/>', fallback])
    expect(commented.before).toBe('+a')
    expect(commented.all).toBe('+a +t "old" -t -a')
    // Nor are elements skipped as ignorable: more than 3 MiB of them, then a Choice with no text.
    const skipped = '<z:b><z:c>skipped</z:c></z:b>'.repeat(110_000)
    const bytes = enc(
      `<p:a ${P} ${MC} xmlns:z="urn:zz" mc:Ignorable="z"><mc:AlternateContent><mc:Choice>${skipped}<p:pic/>${fallback}`,
    )
    expect(bytes.length).toBeGreaterThan(3 * MiB)
    for (const size of [bytes.length, Math.ceil(bytes.length / 8), 64 * 1024])
      expect(await runChunks(split(bytes, size)), `chunks of ${size} bytes`).toBe('+p:a +p:t "old" -t -a')
  })
  it('decides the same way however held whitespace is split across chunks', async () => {
    // An empty element followed by 40 spaces is held as about 340 bytes: 2,800 of them stay below the bound, 3,300
    // pass it. Each chunk size splits the spaces at other places.
    const ws = ' '.repeat(40)
    const choice = (n: number) =>
      enc(`<p:a ${P} ${MC}><mc:AlternateContent><mc:Choice><p:g>${`<p:x/>${ws}`.repeat(n)}</p:g>${fallback}`)
    const cases = [
      [2_800, '+p:a +p:t "old" -t -a'],
      [3_300, `+p:a +p:g ${`+p:x -x "${ws}" `.repeat(3_300)}-g -a`],
    ] as const
    for (const [n, expected] of cases) {
      const bytes = choice(n)
      for (const size of [bytes.length, 4096, 3])
        expect(await runChunks(split(bytes, size)), `${n} elements in chunks of ${size} bytes`).toBe(expected)
    }
  })
  it('joins held text only within the branch that holds it', async () => {
    // The tabs of the inner Choice follow the outer Choice's held space, but the inner Fallback drops them with the
    // inner Choice; then its text proves the outer Choice.
    const inner =
      '<mc:AlternateContent><mc:Choice>\t\t<p:pic/></mc:Choice><mc:Fallback>b</mc:Fallback></mc:AlternateContent>'
    expect(await run(`<p:a ${P} ${MC}><mc:AlternateContent><mc:Choice><p:t> ${inner}</p:t>${fallback}`)).toBe(
      '+p:a +p:t " b" -t -a',
    )
  })
  it('lets a nested Choice waiting for its Fallback be decided before the bound proves the outer Choice', async () => {
    // The outer Choice holds about 0.8 MB of events, the inner Choice a little more, and the inner Choice ends
    // undecided. The 2 MiB of whitespace directly inside the inner AlternateContent are dropped, not held, so the
    // inner Fallback replaces the inner Choice; then the Fallback's events take the log past the bound and prove the
    // outer Choice, whose Fallback is dropped.
    const { before, all } = await runHeld([
      `<p:a ${P} ${MC}><mc:AlternateContent><mc:Choice><p:g>${'<p:x/>'.repeat(4_000)}<mc:AlternateContent><mc:Choice><p:pic/></mc:Choice>`,
      ' '.repeat(2 * MiB),
      `<mc:Fallback><p:img/>${'<p:y/>'.repeat(2_000)}</mc:Fallback></mc:AlternateContent></p:g>`,
      fallback,
    ])
    expect(before).toBe(`+a +g ${'+x -x '.repeat(4_000)}+img -img ${'+y -y '.repeat(2_000)}-g`)
    expect(all).toBe(`${before} -a`)
  })
})

describe('string ownership (Node)', () => {
  const PIECES = 64
  const id = (i: number) => String(i).padStart(4, '0')
  /** `<!--`, a comment of 1 MiB, `-->`, then `tail`, as UTF-8 bytes. */
  const afterComment = (tail: string): Uint8Array => {
    const end = enc(`-->${tail}`)
    const out = new Uint8Array(4 + MiB + end.length).fill(0x63)
    out.set(enc('<!--'))
    out.set(end, 4 + MiB)
    return out
  }
  /**
   * Parses `head`, then PIECES chunks of more than 1 MiB (a comment, then `piece(i)`), then `tail`, with a handler
   * that keeps every string it is given. Returns those strings and the memory still retained after a garbage
   * collection: before `tail` is read (`open`) and after the parse (`kept`).
   */
  const parseLarge = async (head: string, piece: (i: number) => string, tail: string) => {
    const strings: string[] = []
    const handler: XmlHandler = {
      start: (n, a) => strings.push('+', n.ns, n.local, a.get('v') ?? ''),
      end: (n) => strings.push('-', n.local),
      text: (t) => strings.push(t),
    }
    const base = retainedBytes()
    let open = 0
    async function* gen() {
      yield enc(head)
      for (let i = 0; i < PIECES; i++) yield afterComment(piece(i))
      open = retainedBytes() - base
      yield enc(tail)
    }
    await parseXml(gen(), handler, createCtx(resolveOptions({})), 'x.xml')
    const kept = retainedBytes() - base
    return { strings, open, kept }
  }
  const indexes = Array.from({ length: PIECES }, (_, i) => i)
  const text = (i: number) => `text-piece-${id(i)}-xxxxxxxxxx`
  const value = (i: number) => `attribute-value-${id(i)}-xxxx`
  const uri = (i: number) => `urn:example:long-namespace-${id(i)}`
  const local = (i: number) => `longElementName${id(i)}`
  const element = (i: number, content: string) =>
    `<u:${local(i)} xmlns:u="${uri(i)}" v="${value(i)}"${content === '' ? '/>' : `>${content}</u:${local(i)}>`}`

  it('keeps no input chunk alive through the text, names and attribute values it delivers', async () => {
    const { strings, kept } = await parseLarge(`<p:sld ${P}>`, (i) => element(i, text(i)), '</p:sld>')
    expect(strings).toEqual([
      ...['+', 'p', 'sld', ''],
      ...indexes.flatMap((i) => ['+', uri(i), local(i), value(i), text(i), '-', local(i)]),
      ...['-', 'sld'],
    ])
    expect(kept).toBeLessThan(16 * MiB)
  })
  it('keeps no input chunk alive through text that is still open', async () => {
    const { strings, open, kept } = await parseLarge(`<p:sld ${P}><p:t>`, text, '</p:t></p:sld>')
    expect(strings).toEqual([
      ...['+', 'p', 'sld', '', '+', 'p', 't', ''],
      indexes.map(text).join(''),
      ...['-', 't', '-', 'sld'],
    ])
    expect(open).toBeLessThan(16 * MiB)
    expect(kept).toBeLessThan(16 * MiB)
  })
  it('keeps no input chunk alive through the events held for an undecided Choice', async () => {
    const ws = ' '.repeat(20)
    const sent = ['+', 'p', 'sld', '', '+', 'p', 't', '', 'old', '-', 't', '-', 'sld']
    const tail = '</mc:Choice><mc:Fallback><p:t>old</p:t></mc:Fallback></mc:AlternateContent></p:sld>'
    const head = `<p:sld ${P} ${MC}><mc:AlternateContent><mc:Choice>`
    // Held elements with attributes, and whitespace between them.
    const elements = await parseLarge(head, (i) => `${element(i, '')}${ws}`, tail)
    expect(elements.strings).toEqual(sent)
    expect(elements.open).toBeLessThan(16 * MiB)
    // Held whitespace that comments split into pieces.
    const spaces = await parseLarge(`${head}<p:t>`, () => ws, `</p:t>${tail}`)
    expect(spaces.strings).toEqual(sent)
    expect(spaces.open).toBeLessThan(16 * MiB)
  })
  it('keeps held text that many comments split within its estimate', async () => {
    // 61 × 8,192 one-space pieces, in chunks of 64 KiB, are counted as about 0.5 MB; joined without flattening they
    // would take about 16 MB.
    const base = retainedBytes()
    let held = 0
    const ev: string[] = []
    const handler: XmlHandler = {
      start: (n) => ev.push(`+${n.local}`),
      end: (n) => ev.push(`-${n.local}`),
      // Long text by its length, so that a failed comparison stays cheap.
      text: (t) => ev.push(t.length > 16 ? `<${t.length} chars>` : JSON.stringify(t)),
    }
    async function* gen() {
      yield enc(`<p:a ${P} ${MC}><mc:AlternateContent><mc:Choice><p:t>`)
      for (let i = 0; i < 61; i++) yield enc(' <!---->'.repeat(8_192))
      held = retainedBytes() - base
      yield enc('</p:t></mc:Choice><mc:Fallback><p:t>old</p:t></mc:Fallback></mc:AlternateContent></p:a>')
    }
    await parseXml(gen(), handler, createCtx(resolveOptions({})), 'x.xml')
    expect(ev.join(' ')).toBe('+a +t "old" -t -a')
    expect(held).toBeLessThan(8 * MiB)
  })
  it('keeps no input chunk alive through the names and namespaces of open elements', async () => {
    const closing = indexes.map((i) => `</u:${local(PIECES - 1 - i)}>`).join('')
    const { strings, open } = await parseLarge(
      `<p:sld ${P}>`,
      (i) => `<u:${local(i)} xmlns:u="${uri(i)}">`,
      `${closing}</p:sld>`,
    )
    expect(strings).toEqual([
      ...['+', 'p', 'sld', ''],
      ...indexes.flatMap((i) => ['+', uri(i), local(i), '']),
      ...indexes.flatMap((i) => ['-', local(PIECES - 1 - i)]),
      ...['-', 'sld'],
    ])
    expect(open).toBeLessThan(16 * MiB)
  })
})

describe('memory (Node)', () => {
  const CHUNK = 64 * 1024
  /**
   * Parses `head`, then `unit` repeated over 8 MiB in chunks of 64 KiB, then `tail`, with a handler that keeps only
   * what it is told of the text: its length, the characters in it and the longest piece. Returns that, the events and
   * the memory retained before `tail` is read, or when the element named `at` starts.
   */
  const parseRepeated = async (head: string, unit: string, tail: string, at?: string) => {
    const chunk = enc(unit.repeat(CHUNK / unit.length))
    const ev: string[] = []
    const chars = new Set<string>()
    let length = 0
    let longest = 0
    const handler: XmlHandler = {
      start: (n) => {
        ev.push(`+${n.local}`)
        if (n.local === at) open = retainedBytes() - base
      },
      end: (n) => ev.push(`-${n.local}`),
      text: (t) => {
        length += t.length
        longest = Math.max(longest, t.length)
        for (const c of new Set(t)) chars.add(c)
      },
    }
    const base = retainedBytes()
    let open = 0
    async function* gen() {
      yield enc(head)
      for (let i = 0; i < (8 * MiB) / CHUNK; i++) yield chunk
      if (at === undefined) open = retainedBytes() - base
      yield enc(tail)
    }
    await parseXml(gen(), handler, createCtx(resolveOptions({})), 'x.xml')
    return { events: ev.join(' '), chars: [...chars].join(''), length, longest, open }
  }

  it('holds text joined from many references or split by comments at about its length', async () => {
    // Joined with `+=`, each piece would cost a 32-byte string node until the end tag: 64 MiB and 32 MiB here.
    const refs = await parseRepeated(`<p:t ${P}>`, '&lt;', '</p:t>')
    expect(refs.open).toBeLessThan(8 * MiB)
    expect(refs).toMatchObject({ events: '+t -t', chars: '<', length: 2 * MiB, longest: 16 * 1024 })
    const comments = await parseRepeated(`<p:t ${P}>`, 'x<!---->', '</p:t>')
    expect(comments.open).toBeLessThan(8 * MiB)
    expect(comments).toMatchObject({ events: '+t -t', chars: 'x', length: MiB })
  })
  it('holds an attribute value joined from many references at about its length', async () => {
    let value = ''
    let held = 0
    const base = retainedBytes()
    const chunk = enc('&lt;'.repeat(CHUNK / 4))
    async function* gen() {
      yield enc(`<p:sld ${P}><p:x v="`)
      for (let i = 0; i < (8 * MiB) / CHUNK; i++) yield chunk
      yield enc('"/></p:sld>')
    }
    const handler: XmlHandler = {
      start: (n, a) => {
        if (n.local !== 'x') return
        // The tag (8 MiB) and the value are alive here; joined with `+=`, the value would add 32 bytes a reference.
        held = retainedBytes() - base
        value = a.get('v') ?? ''
      },
      end: () => {},
      text: () => {},
    }
    await parseXml(gen(), handler, createCtx(resolveOptions({})), 'x.xml')
    expect(value === '<'.repeat(2 * MiB)).toBe(true)
    expect(held).toBeLessThan(24 * MiB)
  })
  it('expands an attribute value full of characters to replace within a few times its size', () => {
    // A global replace over the whole value kept a record per match until it ended: about 25 bytes a tab or control
    // character, 200 MiB here.
    for (const unit of ['\t', '\x01', 'a&amp;\r\n']) {
      const tag = `<a v="${unit.repeat((8 * MiB) / unit.length)}"/>`
      let length = 0
      const tokenizer = new XmlTokenizer(
        { open: (_, a) => (length = a[0]?.value.length ?? 0), close() {}, text() {} },
        8,
      )
      expect(
        peakBytes(() => {
          tokenizer.write(tag)
          tokenizer.end()
        }),
        JSON.stringify(unit),
      ).toBeLessThan(40 * MiB)
      expect(length).toBeGreaterThan(0)
    }
  })
  it('holds an mc:Ignorable value that repeats one prefix at about nothing while its element is open', async () => {
    // One array slot per listed prefix, kept until the element ends, would hold about 32 MiB here.
    const { events, open } = await parseRepeated(
      `<p:sld ${P} ${MC} xmlns:z="urn:zz"><p:g mc:Ignorable="`,
      'z ',
      '"><p:x/><z:y>gone</z:y></p:g></p:sld>',
      'x',
    )
    expect(open).toBeLessThan(8 * MiB)
    expect(events).toBe('+sld +g +x -x -g -sld')
  })
  it('keeps no input alive through the message of an error, however long the tag it quotes', async () => {
    // An element with an undeclared prefix, quoted in the message, and a 32 MiB attribute value in chunks of 1 MiB.
    const filler = new Uint8Array(MiB).fill(0x78)
    async function* gen() {
      yield enc('<undeclaredprefix:element v="')
      for (let i = 0; i < 32; i++) yield filler
      yield enc('"/>')
    }
    const base = retainedBytes()
    // A tag this long goes over the default maxHeldBytes; turned off, the parser reaches the syntax error it is about.
    const ctx = createCtx(resolveOptions({ limits: { maxHeldBytes: Number.POSITIVE_INFINITY } }))
    const err = await caught(parseXml(gen(), { start() {}, end() {}, text() {} }, ctx, 'x.xml'))
    const held = retainedBytes() - base
    expect(err).toMatchObject({
      code: 'CORRUPT',
      message: 'Malformed XML in x.xml: Undeclared namespace prefix in "undeclaredprefix:element"',
    })
    expect(held).toBeLessThan(4 * MiB)
  })
})

describe('deep nesting', () => {
  // Nests about 500 levels deep, just under the default maxXmlDepth of 512, repeated as siblings so that work that
  // grows with the depth for each element (such as copying the scope of every open level) would pass the time bound.
  const REPEAT = 100
  /** Parses `xml` with `run`; returns its events and the time taken. */
  const timed = async (xml: string) => {
    const start = performance.now()
    const events = await run(xml)
    return { events, ms: performance.now() - start }
  }

  it('proves every enclosing Choice from text in the innermost one', async () => {
    const levels = 249 // the root, 249 × (AlternateContent, Choice) and the innermost p:t: 500 elements deep
    const nest = `${'<mc:AlternateContent><mc:Choice><p:g/>'.repeat(levels)}<p:t>in</p:t>${'</mc:Choice><mc:Fallback><p:t>old</p:t></mc:Fallback></mc:AlternateContent>'.repeat(levels)}`
    const { events, ms } = await timed(`<p:a ${P} ${MC}>${nest.repeat(REPEAT)}</p:a>`)
    expect(events).toBe(`+p:a ${`${'+p:g -g '.repeat(levels)}+p:t "in" -t `.repeat(REPEAT)}-a`)
    expect(ms).toBeLessThan(2000)
  })
  it('applies an mc:Ignorable declared at each of about 500 levels', async () => {
    const levels = 499 // the root, 499 × p:g and the innermost elements: 501 elements deep
    const z = Array.from({ length: levels }, (_, i) => `z${i}`)
    const open = z.map((p) => `<p:g xmlns:${p}="urn:${p}" mc:Ignorable="${p}" ${p}:v="1"><${p}:x>gone</${p}:x>`)
    const innermost = z.map((p) => `<${p}:y>gone</${p}:y>`).join('')
    const nest = `${open.join('')}${innermost}<p:t>kept</p:t>${'</p:g>'.repeat(levels)}`
    const { events, ms } = await timed(`<p:a ${P} ${MC}>${nest.repeat(REPEAT)}</p:a>`)
    expect(events).toBe(`+p:a ${`${'+p:g '.repeat(levels)}+p:t "kept" -t ${'-g '.repeat(levels)}`.repeat(REPEAT)}-a`)
    expect(ms).toBeLessThan(2000)
  })
})

describe('streaming', () => {
  const doc = `<?xml version="1.0" encoding="UTF-8"?>\n<p:sld ${P} ${MC} xmlns:z="urn:zz" mc:Ignorable="z"><p:t>héllo <![CDATA[wörld]]> &amp; 𝄞</p:t><z:x>gone</z:x><mc:AlternateContent><mc:Choice><p:pic/></mc:Choice><mc:Fallback><p:t>fallback</p:t></mc:Fallback></mc:AlternateContent></p:sld>`
  const expected = '+p:sld +p:t "héllo wörld & 𝄞" -t +p:t "fallback" -t -sld'

  it('gives the same events however the bytes are split', async () => {
    const bytes = enc(doc)
    expect(await runChunks([bytes])).toBe(expected)
    for (const size of [1, 2, 3, 7, 64]) expect(await runChunks(split(bytes, size)), `size ${size}`).toBe(expected)
  })
  it('decodes and tokenizes a large chunk in slices of PARSE_SLICE bytes with a tick after each while the clock stands still, to the same text', async () => {
    // A stored part comes in chunks of 64 KiB: the steps the scheduler counts follow the work of parsing, not the size
    // of the chunks (Plan 16 decision 21; with the clock standing still it yields only every FROZEN_CLOCK_TICKS ticks).
    // The first four slice ends fall inside a four-byte character, a reference, an end tag and a CRLF.
    let xml = `<p:sld ${P}><p:t>`
    const padTo = (bytes: number) => {
      xml += 'x'.repeat(bytes - enc(xml).length)
    }
    padTo(PARSE_SLICE - 2)
    xml += '𝄞'
    padTo(2 * PARSE_SLICE - 2)
    xml += '&amp;'
    padTo(3 * PARSE_SLICE - 3)
    xml += '</p:t><p:t>'
    padTo(4 * PARSE_SLICE - 1)
    xml += '\r\n</p:t></p:sld>'
    const bytes = enc(xml)
    expect(Math.ceil(bytes.length / PARSE_SLICE)).toBe(5)
    // Adjacent text is joined, as a handler does: a long text may come in other pieces (see XmlHandler.text).
    const parse = async (chunks: Uint8Array[], ctx = createCtx(resolveOptions({}))) => {
      const ev: string[] = []
      let text = ''
      const flush = () => {
        if (text !== '') ev.push(JSON.stringify(text))
        text = ''
      }
      const h: XmlHandler = {
        start: (n) => {
          flush()
          ev.push(`+${n.ns}:${n.local}`)
        },
        end: (n) => {
          flush()
          ev.push(`-${n.local}`)
        },
        text: (t) => {
          text += t
        },
      }
      async function* gen() {
        yield* chunks
      }
      await parseXml(gen(), h, ctx, 'x.xml')
      return ev.join(' ')
    }
    // Sliced only while the clock stands still (Scheduler.clockStill), as in Cloudflare Workers; with a running clock
    // the time slice decides the yields and the chunk is parsed whole, with one tick (slicing costs time on V8: a
    // text-heavy part parsed up to twice as slowly).
    const now = vi.spyOn(performance, 'now').mockReturnValue(1000)
    let events: string
    try {
      const ctx = createCtx(resolveOptions({}))
      await ctx.scheduler.tick() // a tick has read the clock unchanged
      expect(ctx.scheduler.clockStill()).toBe(true)
      const ticks = vi.spyOn(ctx.scheduler, 'tick')
      events = await parse([bytes], ctx)
      expect(ticks).toHaveBeenCalledTimes(5)
    } finally {
      now.mockRestore()
    }
    let t = 0
    const running = vi.spyOn(performance, 'now').mockImplementation(() => (t += 0.01))
    try {
      const ctx = createCtx(resolveOptions({}))
      await ctx.scheduler.tick()
      expect(ctx.scheduler.clockStill()).toBe(false)
      const ticks = vi.spyOn(ctx.scheduler, 'tick')
      expect(await parse([bytes], ctx)).toBe(events)
      expect(ticks).toHaveBeenCalledTimes(1)
    } finally {
      running.mockRestore()
    }
    expect(events).toBe(await parse(split(bytes, 7)))
    expect(events).toMatch(/^\+p:sld \+p:t "x+𝄞x+&x+" -t \+p:t "x+\\n" -t -sld$/)
  })
  it('keeps PARSE_SLICE small: a stored part of 64 KiB is parsed in several steps', () => {
    expect(PARSE_SLICE).toBeLessThanOrEqual(8 * 1024)
  })
  it('charges a tag carried from one chunk to the next, not one carried from one slice to the next', async () => {
    // The slices change no limit outcome: a tag of 30,000 characters (90,000 bytes held at HELD.tagChar) inside one
    // 64 KiB chunk is read at a maxHeldBytes of 60,000, as before the chunks were sliced; the same bytes in chunks of
    // 7 KiB carry it from chunk to chunk and pass the limit.
    const bytes = enc(`<a><b v="${'x'.repeat(30_000)}"/></a>`)
    expect(bytes.length).toBeLessThan(64 * 1024)
    expect(bytes.length).toBeGreaterThan(4 * PARSE_SLICE)
    const opts = { limits: { maxHeldBytes: 60_000 } }
    expect(await runChunks([bytes], opts)).toBe('+:a +:b -b -a')
    const err = await caught(runChunks(split(bytes, 7 * 1024), opts))
    expect(err).toMatchObject({ code: 'LIMIT_EXCEEDED', limit: 'maxHeldBytes', part: 'x.xml' })
    // The same while the clock stands still, when the chunk is parsed in slices (Scheduler.clockStill).
    const now = vi.spyOn(performance, 'now').mockReturnValue(1000)
    try {
      expect(await runChunks([bytes], opts, true)).toBe('+:a +:b -b -a')
      const stillErr = await caught(runChunks(split(bytes, 7 * 1024), opts, true))
      expect(stillErr).toMatchObject({ code: 'LIMIT_EXCEEDED', limit: 'maxHeldBytes', part: 'x.xml' })
    } finally {
      now.mockRestore()
    }
  })
  it('decodes UTF-16 parts', async () => {
    const utf16 = new Uint8Array(2 + doc.length * 2)
    utf16.set([0xff, 0xfe])
    for (let i = 0; i < doc.length; i++) {
      utf16[2 + 2 * i] = doc.charCodeAt(i) & 0xff
      utf16[3 + 2 * i] = doc.charCodeAt(i) >> 8
    }
    expect(await runChunks(split(utf16, 5))).toBe(expected)
  })
  it('checks the signal after every chunk and passes its reason through unchanged', async () => {
    const c = new AbortController()
    const reason = new Error('stop')
    let after = 0
    async function* gen() {
      yield enc(`<p:a ${P}>`)
      c.abort(reason)
      yield enc('<p:b/>')
      after++
      yield enc('</p:a>')
    }
    const handler: XmlHandler = { start: () => {}, end: () => {}, text: () => {} }
    expect(await caught(parseXml(gen(), handler, createCtx(resolveOptions({ signal: c.signal })), 'x.xml'))).toBe(
      reason,
    )
    expect(after).toBe(0)
  })
  it('passes errors from the chunk source through unchanged', async () => {
    const boom = new DocError('CORRUPT', 'bad deflate', { part: 'x.xml' })
    async function* gen(): AsyncGenerator<Uint8Array> {
      yield enc(`<p:a ${P}>`)
      throw boom
    }
    const handler: XmlHandler = { start: () => {}, end: () => {}, text: () => {} }
    expect(await caught(parseXml(gen(), handler, createCtx(resolveOptions({})), 'x.xml'))).toBe(boom)
  })
})

describe('errors', () => {
  it('adds the part to the depth limit error and keeps its code and limit', async () => {
    const deep = `${'<x>'.repeat(5)}${'</x>'.repeat(5)}`
    const err = await caught(runChunks([enc(deep)], { limits: { maxXmlDepth: 4 } }))
    expect(err).toBeInstanceOf(DocError)
    expect(err).toMatchObject({ code: 'LIMIT_EXCEEDED', limit: 'maxXmlDepth', part: 'x.xml' })
    expect(await runChunks([enc(deep)], { limits: { maxXmlDepth: 5 } })).toBe('+:x +:x +:x +:x +:x -x -x -x -x -x')
  })
  it('maps every tokenizer syntax error, including at the end of input', async () => {
    for (const xml of ['<!DOCTYPE a><a/>', '<a>', '', '<a></b>']) {
      const err = await caught(run(xml))
      expect(err, xml).toMatchObject({ code: 'CORRUPT', part: 'x.xml' })
      expect(err, xml).not.toBeInstanceOf(XmlSyntaxError)
    }
  })
  it('passes errors thrown by the handler through unchanged, whatever their type', async () => {
    const thrown = [
      new Error('stop'),
      new XmlSyntaxError('from the handler'),
      new DocError('LIMIT_EXCEEDED', 'from the handler', { limit: 'maxXmlDepth' }),
    ]
    for (const e of thrown) {
      for (const where of ['start', 'end', 'text'] as const) {
        const handler: XmlHandler = { start: () => {}, end: () => {}, text: () => {} }
        handler[where] = () => {
          throw e
        }
        async function* one() {
          yield enc(`<p:a ${P}>t</p:a>`)
        }
        const err = await caught(parseXml(one(), handler, createCtx(resolveOptions({})), 'x.xml'))
        expect(err, `${e.name} from ${where}`).toBe(e)
      }
    }
  })
  it('passes handler errors through unchanged when a buffered Choice is replayed', async () => {
    const e = new XmlSyntaxError('from the handler')
    const handler: XmlHandler = {
      start: (n) => {
        if (n.local === 'pic') throw e
      },
      end: () => {},
      text: () => {},
    }
    async function* one() {
      yield enc(`<p:a ${P} ${MC}><mc:AlternateContent><mc:Choice><p:pic/></mc:Choice></mc:AlternateContent></p:a>`)
    }
    expect(await caught(parseXml(one(), handler, createCtx(resolveOptions({})), 'x.xml'))).toBe(e)
  })
  it('unexpectedRoot is CORRUPT with the part and names the element by namespace key, URI or none', () => {
    const err = unexpectedRoot({ ns: NS.p, local: 'notes' }, 'ppt/slides/slide1.xml')
    expect(err).toBeInstanceOf(DocError)
    expect(err).toMatchObject({
      code: 'CORRUPT',
      part: 'ppt/slides/slide1.xml',
      message: 'Unexpected root element <p:notes>',
    })
    expect(unexpectedRoot({ ns: 'urn:x', local: 'a' }, 'x.xml').message).toBe('Unexpected root element <{urn:x}a>')
    expect(unexpectedRoot({ ns: '', local: 'html' }, 'x.xml').message).toBe('Unexpected root element <html>')
    // Names from the document are clipped.
    const long = unexpectedRoot({ ns: `urn:${'n'.repeat(100)}`, local: 'l'.repeat(100) }, 'x.xml').message
    expect(long).toBe(`Unexpected root element <{urn:${'n'.repeat(36)}…}${'l'.repeat(40)}…>`)
  })
})

it('reports what the decoder could not decode to the context, also when the parse fails', async () => {
  const ctx = createCtx(resolveOptions({}))
  const ignore: XmlHandler = { start() {}, end() {}, text() {} }
  async function* bad() {
    yield Uint8Array.of(0x3c, 0x61, 0x3e, 0xff, 0x3c, 0x2f, 0x61, 0x3e) // <a>\xFF</a>
  }
  await parseXml(bad(), ignore, ctx, 'x.xml')
  async function* broken() {
    yield Uint8Array.of(0x3c, 0x61, 0x3e, 0xff, 0xfe) // <a>\xFF\xFE, never closed
  }
  await expect(parseXml(broken(), ignore, ctx, 'y.xml')).rejects.toMatchObject({ code: 'CORRUPT' })
  expect(ctx.decoding.notes).toEqual([
    { part: 'x.xml', encoding: undefined, replaced: 1 },
    { part: 'y.xml', encoding: undefined, replaced: 2 },
  ])
})

/** A TextDecoder that knows no UTF-16, as some polyfills. */
const withoutUtf16 = () => {
  const Real = TextDecoder
  // biome-ignore lint/complexity/useArrowFunction: the stub is called with new, which an arrow function cannot take
  return function (label = 'utf-8', options?: object) {
    if (/^utf-16/i.test(label)) throw new RangeError(`The "${label}" encoding is not supported`)
    return new Real(label, options as never)
  }
}
it('a runtime whose TextDecoder has no UTF-16 gives UNSUPPORTED_RUNTIME for a UTF-16 part, naming the part (CEK-12)', async () => {
  vi.stubGlobal('TextDecoder', withoutUtf16())
  try {
    async function* utf16be() {
      yield Uint8Array.of(0xfe, 0xff, 0x00, 0x3c, 0x00, 0x61, 0x00, 0x2f, 0x00, 0x3e) // <a/>
    }
    const ignore: XmlHandler = { start() {}, end() {}, text() {} }
    await expect(parseXml(utf16be(), ignore, createCtx(resolveOptions({})), 'x.xml')).rejects.toMatchObject({
      name: 'DocError',
      code: 'UNSUPPORTED_RUNTIME',
      message: "This runtime's TextDecoder has no utf-16be decoder, which the part needs",
      part: 'x.xml',
    })
    expect(await run(`<p:a ${P}>ok</p:a>`)).toBe('+p:a "ok" -a')
  } finally {
    vi.unstubAllGlobals()
  }
})
