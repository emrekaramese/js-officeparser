import fc from 'fast-check'
import { DocError } from '../../../src/api/errors.ts'
import { type TokenSink, XmlSyntaxError, XmlTokenizer } from '../../../src/xml/tokenizer.ts'

// Consecutive text events are merged: the tokenizer may split text anywhere, and the tests must not depend on where.
const collect = (xml: string | string[], maxDepth = 512) => {
  const out: string[] = []
  let text = ''
  const flush = () => {
    if (text) out.push(JSON.stringify(text))
    text = ''
  }
  const t = new XmlTokenizer(
    {
      open: (q, a, sc) => {
        flush()
        out.push(`<${q}${a.map((x) => ` ${x.qname}=${x.value}`).join('')}${sc ? '/' : ''}>`)
      },
      close: (q) => {
        flush()
        out.push(`</${q}>`)
      },
      text: (s) => {
        text += s
      },
    },
    maxDepth,
  )
  for (const c of [xml].flat()) t.write(c)
  t.end()
  flush()
  return out.join('')
}
/** Feeds `xml` one UTF-16 code unit per write. */
const charByChar = (xml: string) => collect(xml.split(''))
/** A sink that ignores every event. */
const ignore: TokenSink = { open: () => {}, close: () => {}, text: () => {} }

it('tokenizes elements, attributes, entities and CDATA', () => {
  expect(
    collect(`<?xml version="1.0"?><!-- c --><a x='1' y = "a&amp;b&#x41;&#66;"><b/>t&lt;<![CDATA[<raw>]]></a>`),
  ).toBe('<a x=1 y=a&bAB><b/></b>"t<<raw>"</a>') // self-closing: open(…, true), then close
})
it('normalizes attribute whitespace and drops NUL', () => {
  expect(collect('<a v="x\ty\nz">a&#0;b</a>')).toBe('<a v=x y z>"ab"</a>')
})
it.each([
  '<!DOCTYPE a><a/>',
  '<a></b>',
  '<a>',
  '<a x="1" x="2"/>',
  '<a x="<"/>',
  '<a>&nbsp;</a>',
  '<a/>junk',
  '<a>&#x110000;</a>',
  '<a>&#;</a>',
  '<a>&#x;</a>',
  '<a>&#99999999999999999999;</a>',
  '<a>&#12a;</a>',
])('rejects %s', (x) => expect(() => collect(x)).toThrow(XmlSyntaxError))
it('enforces depth', () =>
  expect(() => collect('<a><a><a/></a></a>', 2)).toThrow(expect.objectContaining({ limit: 'maxXmlDepth' })))
it('gives identical output for every two-chunk split', () => {
  const doc = `<r a="1&amp;2 👨‍👩‍👧"><x>héllo 👍🏽 👨‍👩‍👧 日本語 مرحبا می‌خواهم</x><![CDATA[c]]><y/><!-- z --></r>`
  const whole = collect(doc)
  for (let i = 1; i < doc.length; i++) expect(collect([doc.slice(0, i), doc.slice(i)])).toBe(whole)
})

describe('document structure', () => {
  it.each([
    ['empty input', ''],
    ['whitespace only', ' \n\t'],
    ['only a declaration and a comment', '<?xml version="1.0"?><!-- c -->'],
    ['a second root', '<a/><b/>'],
    ['a second root after a closed root', '<a></a><b></b>'],
    ['text before the root', 'x<a/>'],
    ['a reference before the root', '&amp;<a/>'],
    ['a reference after the root', '<a/>&#32;'],
    ['CDATA outside the root', '<![CDATA[x]]><a/>'],
    ['a closing tag without an opening tag', '</a>'],
  ])('rejects %s', (_, x) => expect(() => collect(x)).toThrow(XmlSyntaxError))

  it('rejects a DOCTYPE with entity declarations before expanding anything (XXE, billion laughs)', () => {
    const xml = '<?xml version="1.0"?><!DOCTYPE a [<!ENTITY x "xx"><!ENTITY y "&x;&x;">]><a>&y;</a>'
    expect(() => collect(xml)).toThrow(/DOCTYPE/)
    expect(() => collect(xml.split(''))).toThrow(/DOCTYPE/)
  })
  it('allows whitespace, comments and processing instructions around the root', () => {
    expect(collect('<?xml version="1.0"?>\r\n<!-- a --><?pi x?>\n<a/>\n<!-- b --><?pi?>\n')).toBe('<a/></a>')
  })
  it('skips comments and processing instructions that contain markup characters', () => {
    expect(collect('<a>1<!-- <b> & </b> - -->2<?pi <b> & ?>3</a>')).toBe('<a>"123"</a>')
  })
  it('ignores NUL characters outside the root', () => {
    expect(collect('\0<a/>\0')).toBe('<a/></a>')
  })
  it('accepts whitespace inside tags', () => {
    expect(collect('<a\n x\t=\r\n"1"\n></a >')).toBe('<a x=1></a>')
    expect(collect('<a x="1" />')).toBe('<a x=1/></a>')
  })
  it('reports a self-closing element as open(…, true) followed by close', () => {
    const events: unknown[] = []
    const t = new XmlTokenizer(
      {
        open: (q, a, sc) => events.push(['open', q, a, sc]),
        close: (q) => events.push(['close', q]),
        text: (s) => events.push(['text', s]),
      },
      8,
    )
    t.write('<p:a r:id="x"/>')
    t.end()
    expect(events).toEqual([
      ['open', 'p:a', [{ qname: 'r:id', value: 'x' }], true],
      ['close', 'p:a'],
    ])
  })
})

describe('tags', () => {
  it('keeps ">" and the other quote character inside attribute values', () => {
    expect(collect(`<a x="b>c" y='"' z="'"/>`)).toBe(`<a x=b>c y=" z='/></a>`)
  })
  it('accepts non-ASCII names', () => {
    expect(collect('<ş:ğ é="1"><日本/></ş:ğ>')).toBe('<ş:ğ é=1><日本/></日本></ş:ğ>')
  })
  it.each([
    '< a/>',
    '<1a/>',
    '<-a/>',
    '<a×/>',
    '<a x/>',
    '<a x=1/>',
    '<a x="1"y="2"/>',
    '<a/ >',
    '<a "x"/>',
    '<a></ a>',
    '<a></a x="1">',
    '<a><b></a></b>',
    '<a x="1/>',
    '<a><b <c/></b></a>',
    '<a x="&nbsp;"/>',
    '<a x="&amp"/>',
    '<a x="1" x = "1"/>',
  ])('rejects %s', (x) => expect(() => collect(x)).toThrow(XmlSyntaxError))
  it('detects a duplicate attribute among many', () => {
    const attrs = Array.from({ length: 50 }, (_, i) => `a${i}="${i}"`).join(' ')
    expect(collect(`<a ${attrs}/>`)).toContain('a49=49')
    expect(() => collect(`<a ${attrs} a7="x"/>`)).toThrow(/a7/)
  })
  it('accepts 4,096 attributes in a start tag, namespace declarations included, and refuses one more', () => {
    // Each attribute costs several objects while its tag is read, so a tag of many tiny ones would hold many times its
    // size (spec §5.2 memory model); Office writes a few dozen at most.
    const attrs = (n: number) =>
      Array.from({ length: n }, (_, i) => (i % 2 === 0 ? ` xmlns:n${i}="urn:${i}"` : ` a${i}=''`)).join('')
    let count = 0
    const t = new XmlTokenizer({ ...ignore, open: (_, a) => (count = a.length) }, 8)
    t.write(`<a${attrs(4_096)}/>`)
    t.end()
    expect(count).toBe(4_096)
    expect(() => collect(`<a${attrs(4_097)}/>`)).toThrow(new XmlSyntaxError('<a> has more than 4096 attributes'))
    expect(() => collect(`<a${attrs(4_097)}>`)).toThrow(XmlSyntaxError)
  })
})

describe('references and characters', () => {
  it('expands the five predefined entities and character references', () => {
    expect(
      collect(
        '<a x="&lt;&gt;&amp;&quot;&apos;&#x1F44D;">&lt;&gt;&amp;&quot;&apos;&#128077;&#x00000041;&#00000066;</a>',
      ),
    ).toBe(`<a x=<>&"'👍>"<>&\\"'👍AB"</a>`)
  })
  it.each(['&#X41;', '&#-1;', '&# 1;', '&#123456789;', '&#x10FFFF0;', '&amp', '&;', '& amp;', '&AMP;', '&ampamp;'])(
    'rejects %s',
    (ref) => expect(() => collect(`<a>${ref}</a>`)).toThrow(XmlSyntaxError),
  )
  it('accepts character references with any number of leading zeros up to 32 characters (CEK-23)', () => {
    const longest = `&#${'0'.repeat(27)}66;` // 32 characters
    expect(collect(`<a x="&#0000000065;">&#0000000065;&#x0000000041;&#x000000041;${longest}</a>`)).toBe(
      '<a x=A>"AAAB"</a>',
    )
  })
  it.each([`&#${'0'.repeat(28)}66;`, '&#00000000001114112;', '&#x0000000000110000;'])('rejects %s', (ref) =>
    expect(() => collect(`<a>${ref}</a>`)).toThrow(XmlSyntaxError),
  )
  it('replaces characters XML 1.0 forbids and lone surrogates with U+FFFD, and drops NUL', () => {
    // A literal CR in text is a line feed (XML 1.0 §2.11, D07); the &#13; below stays a CR.
    expect(collect('<a>\x01\x08\x0B\x0C\x0E\x1F\uFFFE\uFFFF|\uD800x\uDC00|\0\t\n\r\x7F</a>')).toBe(
      `<a>${JSON.stringify(`${'\uFFFD'.repeat(8)}|\uFFFDx\uFFFD|\t\n\n\x7F`)}</a>`,
    )
    expect(collect('<a>&#1;&#xB;&#xD800;&#xDFFF;&#xFFFE;&#xFFFF;&#x0;|&#9;&#10;&#13;&#x10FFFF;</a>')).toBe(
      `<a>${JSON.stringify(`${'\uFFFD'.repeat(6)}|\t\n\r\u{10FFFF}`)}</a>`,
    )
    expect(collect('<a>👍<![CDATA[\x01\0\uDC00👍]]></a>')).toBe(`<a>${JSON.stringify('👍\uFFFD\uFFFD👍')}</a>`)
  })
  it('normalizes literal attribute whitespace but keeps whitespace from character references', () => {
    const values: string[] = []
    const t = new XmlTokenizer({ ...ignore, open: (_, a) => values.push(...a.map((x) => x.value)) }, 8)
    t.write('<a v="1\r\n2&#10;3&#9;\x01\0&#0;\uD800&#xD800;" w=""/>')
    t.end()
    expect(values).toEqual(['1 2\n3\t\uFFFD\uFFFD\uFFFD', ''])
  })
  it('expands attribute values as the former piece-by-piece replace did, on random values', () => {
    // The former attributeValue, kept as the reference oracle: each literal run between references is normalized
    // with a global replace (lone surrogates are found within the run), and each reference is decoded as it is.
    // Since EXTRACTOR_VERSION 2 a literal CRLF is one space (ruling 25, XML 1.0 §3.3.3).
    // biome-ignore lint/suspicious/noControlCharactersInRegex: control characters are exactly what this matches
    const ATTRIBUTE_CHARS = /[\0-\x1F\uD800-\uDFFF\uFFFE\uFFFF]/gu
    const literal = (s: string) =>
      s
        .replace(/\r\n/g, ' ')
        .replace(ATTRIBUTE_CHARS, (c) => (c === '\t' || c === '\n' || c === '\r' ? ' ' : c === '\0' ? '' : '\uFFFD'))
    const REFERENCES: Record<string, string> = {
      '&lt;': '<',
      '&amp;': '&',
      '&quot;': '"',
      '&#10;': '\n',
      '&#x9;': '\t',
      '&#0;': '',
      '&#xD800;': '\uFFFD',
      '&#x1F44D;': '👍',
      '&#65;': 'A',
    }
    const oracle = (raw: string) => {
      let out = ''
      let from = 0
      for (let amp = raw.indexOf('&'); amp !== -1; amp = raw.indexOf('&', from)) {
        const semicolon = raw.indexOf(';', amp)
        out += literal(raw.slice(from, amp)) + REFERENCES[raw.slice(amp, semicolon + 1)]
        from = semicolon + 1
      }
      return out + literal(raw.slice(from))
    }
    const piece = fc.oneof(
      fc.constantFrom(...Object.keys(REFERENCES)),
      fc.constantFrom(
        'a',
        'xyz',
        ' ',
        '\t',
        '\n',
        '\r',
        '\r\n',
        '\0',
        '\x01',
        '\x1F',
        "'",
        '>',
        '\uFFFE',
        '\uFFFF',
        '😀',
      ),
      fc.constantFrom('\uD800', '\uDBFF', '\uDC00', '\uDFFF'), // lone surrogates, or halves of a pair
      fc.integer({ min: 0, max: 0xffff }).map((c) => String.fromCharCode(c).replace(/[&<"]/, '')),
    )
    fc.assert(
      fc.property(fc.array(piece, { maxLength: 30 }), (pieces) => {
        const raw = pieces.join('')
        const values: string[] = []
        const t = new XmlTokenizer({ ...ignore, open: (_, a) => values.push(...a.map((x) => x.value)) }, 8)
        t.write(`<a v="${raw}"/>`)
        t.end()
        expect(values).toEqual([oracle(raw)])
      }),
      { numRuns: 5_000 },
    )
  })
  it('ends CDATA at the first "]]>"', () => {
    expect(collect('<a><![CDATA[]]><![CDATA[x]]]]><![CDATA[>]]></a>')).toBe('<a>"x]]>"</a>')
  })
})

describe('D07: line ends in character data', () => {
  it('CRLF and a lone CR become LF in text and CDATA', () => {
    expect(collect('<a>x\r\ny\rz\n</a>')).toBe('<a>"x\\ny\\nz\\n"</a>')
    expect(collect('<a><![CDATA[x\r\ny\r]]></a>')).toBe('<a>"x\\ny\\n"</a>')
  })
  it('a CRLF split between two writes is one LF', () => {
    expect(collect(['<a>x\r', '\ny</a>'])).toBe('<a>"x\\ny"</a>')
    expect(charByChar('<a>x\r\ny\r\rz</a>')).toBe('<a>"x\\ny\\n\\nz"</a>')
  })
  it('character references are not line-end normalized', () => {
    expect(collect('<a>x&#13;&#10;y&#xD;z</a>')).toBe('<a>"x\\r\\ny\\rz"</a>')
  })
  it('a CR followed by markup or a reference is a lone CR; the LF after it stays', () => {
    expect(collect('<r><a>x\r</a><b>\ny</b></r>')).toBe('<r><a>"x\\n"</a><b>"\\ny"</b></r>')
    expect(charByChar('<r><a>x\r</a><b>\ny</b></r>')).toBe('<r><a>"x\\n"</a><b>"\\ny"</b></r>')
    expect(collect('<a>x\r&#10;y</a>')).toBe('<a>"x\\n\\ny"</a>')
    expect(collect('<a>x\r<!--c-->\ny</a>')).toBe('<a>"x\\n\\ny"</a>')
    expect(collect('<a>x\r<?p?>\ny</a>')).toBe('<a>"x\\n\\ny"</a>')
    expect(collect('<a><![CDATA[x\r]]>\ny</a>')).toBe('<a>"x\\n\\ny"</a>')
  })
})
describe('ruling 25: attribute value normalization', () => {
  it('a literal CRLF is one space; CR, LF and TAB are one space each', () => {
    expect(collect('<a v="x\r\ny"/>')).toBe('<a v=x y/></a>')
    expect(collect('<a v="x\ry\nz\tw"/>')).toBe('<a v=x y z w/></a>')
    expect(charByChar('<a v="x\r\ny"/>')).toBe('<a v=x y/></a>')
  })
  it('character references keep their characters', () => {
    expect(collect('<a v="x&#13;&#10;y&#9;z"/>')).toBe('<a v=x\r\ny\tz/></a>')
  })
})

describe('chunk boundaries', () => {
  // Every kind of token, with references, surrogate pairs and terminator look-alikes right where a split hurts.
  const rich =
    `<?xml version="1.0" encoding="UTF-8"?>\n<!-- <x> - -->` +
    `<p:r xmlns:p="u" a='1&gt;2' b="&#x1F44D;👍" c="x>y"><?pi ? > ?-?><t>a&amp;b&#66;&#x10FFFF;👍🏽</t>` +
    `<![CDATA[]]]]><![CDATA[] ]> ]]]><![CDATA[👍]]><e   /></p:r >\n<!-- end -->`

  it('gives identical output for every two-chunk split of every token kind', () => {
    const whole = collect(rich)
    expect(whole).toBe(
      `<p:r xmlns:p=u a=1>2 b=👍👍 c=x>y><t>${JSON.stringify('a&bB\u{10FFFF}👍🏽')}</t>${JSON.stringify(']]] ]> ]👍')}<e/></e></p:r>`,
    )
    for (let i = 1; i < rich.length; i++) expect(collect([rich.slice(0, i), rich.slice(i)])).toBe(whole)
  })
  it('gives identical output when fed one code unit at a time', () => {
    expect(charByChar(rich)).toBe(collect(rich))
  })
  it('gives identical output for every three-chunk split of a short document', () => {
    const short = `<a x="&amp;👍"><!--c-->&lt;👍<![CDATA[]]>]]></a>`
    const whole = collect(short)
    for (let i = 1; i < short.length; i++)
      for (let j = i + 1; j < short.length; j++)
        expect(collect([short.slice(0, i), short.slice(i, j), short.slice(j)])).toBe(whole)
  })
  it('accepts empty writes', () => {
    expect(collect(['', '<a>&a', '', 'mp;', '', '</a>', ''])).toBe('<a>"&"</a>')
  })
  it('replaces a high surrogate that ends a write once the next write shows it is unpaired', () => {
    expect(collect(['<a>x\uD83D', 'y</a>'])).toBe(`<a>${JSON.stringify('x\uFFFDy')}</a>`)
    expect(collect(['<a>x\uD83D', '<b/></a>'])).toBe(`<a>${JSON.stringify('x\uFFFD')}<b/></b></a>`)
    expect(collect(['<a><![CDATA[\uD83D', ']]></a>'])).toBe(`<a>${JSON.stringify('\uFFFD')}</a>`)
    expect(collect(['<a>\uD83D', '\uDC4D</a>'])).toBe('<a>"👍"</a>')
  })
  it.each([
    ['a tag', '<a x="1"'],
    ['a closing tag', '<a></a'],
    ['a reference', '<a>&amp'],
    ['a markup declaration', '<a><!-'],
    ['a comment', '<a><!-- x --'],
    ['a CDATA section', '<a><![CDATA[x]]'],
    ['a processing instruction', '<a><?pi ?'],
    ['an element', '<a>\uD83D'],
  ])('rejects input that ends inside %s', (_, x) => expect(() => collect(x)).toThrow(XmlSyntaxError))
  it('reports the characters of a tag carried across writes, and its end', () => {
    const calls: Array<number | 'done'> = []
    const t = new XmlTokenizer(ignore, 512, undefined, { grow: (n) => calls.push(n), done: () => calls.push('done') })
    t.write('<a x="12345')
    t.write('6789')
    t.write('0"><b/></a>')
    t.end()
    expect(calls).toEqual([11, 4, 'done'])
  })
  it('a tag that ends in the write it started in reports nothing', () => {
    const calls: unknown[] = []
    const t = new XmlTokenizer(ignore, 512, undefined, { grow: (n) => calls.push(n), done: () => calls.push('done') })
    t.write('<a x="1"><b y="2"/></a>')
    t.end()
    expect(calls).toEqual([])
  })
})

describe('limits and progress', () => {
  it('allows exactly maxDepth levels', () => {
    expect(collect('<a><a/></a>', 2)).toBe('<a><a/></a></a>')
  })
  it('throws DocError LIMIT_EXCEEDED for a self-closing element past maxDepth', () => {
    const err = (() => {
      try {
        collect('<a><a><a/></a></a>', 2)
      } catch (e) {
        return e
      }
    })()
    expect(err).toBeInstanceOf(DocError)
    expect(err).toMatchObject({ code: 'LIMIT_EXCEEDED', limit: 'maxXmlDepth' })
  })
  it('handles deep nesting without recursion', () => {
    const depth = 200_000
    const t = new XmlTokenizer(ignore, Number.POSITIVE_INFINITY)
    t.write('<a>'.repeat(depth))
    t.write('</a>'.repeat(depth))
    expect(() => t.end()).not.toThrow()
  })
  it('calls onProgress once every 65,536 tokens', () => {
    let calls = 0
    const t = new XmlTokenizer(ignore, 8, () => calls++)
    t.write(`<r>${'<x/>'.repeat(3 * 65_536)}</r>`)
    t.end()
    expect(calls).toBe(3)
  })
  it('lets an error thrown by onProgress stop tokenizing', () => {
    const stop = new Error('aborted')
    const t = new XmlTokenizer(ignore, 8, () => {
      throw stop
    })
    expect(() => t.write(`<r>${'x&amp;'.repeat(70_000)}</r>`)).toThrow(stop)
  })
})

describe('linear time on adversarial input', () => {
  const big = 1 << 21
  // A tokenizer that rescans or recopies an unfinished token on every write makes about 2^21 * 2^21 / 14 character
  // visits here. The test is synchronous, so the clock is checked between writes to fail fast instead of hanging.
  const feed = (xml: string, size: number) => {
    const t = new XmlTokenizer(ignore, 512)
    const started = performance.now()
    for (let i = 0; i < xml.length; i += size) {
      t.write(xml.slice(i, i + size))
      if (performance.now() - started > 5_000) throw new Error(`Too slow: ${i} of ${xml.length} characters in 5 s`)
    }
    t.end()
  }
  // D16: each input is built at half and at full size and fed five times at each, 7 characters a write. The median
  // time at full size is less than three times the one at half size; a quadratic tokenizer gives four. The times are
  // tens of milliseconds, so on a loaded machine (the whole suite in parallel) one ratio may reach three by chance: a
  // failed test measures again, at most twice, while a quadratic tokenizer gives four every time.
  const median = (xml: string): number => {
    const times: number[] = []
    for (let k = 0; k < 5; k++) {
      const started = performance.now()
      feed(xml, 7)
      times.push(performance.now() - started)
    }
    return times.sort((a, b) => a - b)[2] as number
  }
  const ratio = (half: string, full: string): number => median(full) / median(half)
  it.each([
    ['a comment', (n: number) => `<a><!--${'- '.repeat(n / 2)}--></a>`],
    ['a CDATA section', (n: number) => `<a><![CDATA[${']'.repeat(n)}]]></a>`],
    ['a processing instruction', (n: number) => `<a><?pi ${'?'.repeat(n)}?></a>`],
    ['an attribute value', (n: number) => `<a v="${'>'.repeat(n)}"/>`],
    ['text', (n: number) => `<a>${'x'.repeat(n)}</a>`],
    ['references', (n: number) => `<a>${'&amp;'.repeat(n / 4)}</a>`],
  ] as const)(
    'stays linear for %s of about 2M characters fed 7 at a time',
    { timeout: 60_000, retry: 2 },
    (_, make) => {
      expect(ratio(make(big / 2), make(big))).toBeLessThan(3)
    },
  )
  // As many attributes as a tag may have, with names long enough to make about 2M characters: their number and the
  // length of their names are doubled apart.
  const attributes = (count: number, name: number): string =>
    `<a ${Array.from({ length: count }, (_, i) => `a${i}${'n'.repeat(name)}=''`).join(' ')}/>`
  it('stays linear for attributes of about 2M characters fed 7 at a time', { timeout: 60_000, retry: 2 }, () => {
    expect(ratio(attributes(2_048, 500), attributes(4_096, 500))).toBeLessThan(3)
    expect(ratio(attributes(4_096, 250), attributes(4_096, 500))).toBeLessThan(3)
  })
})

describe('properties', () => {
  /** Events (text merged) and the error, if any; anything but XmlSyntaxError or DocError escapes. */
  const outcome = (chunks: string[]) => {
    const out: string[] = []
    let text = ''
    const flush = () => {
      if (text) out.push(JSON.stringify(text))
      text = ''
    }
    const t = new XmlTokenizer(
      {
        open: (q, a, sc) => {
          flush()
          out.push(`<${q}${a.map((x) => ` ${x.qname}=${JSON.stringify(x.value)}`).join('')}${sc ? '/' : ''}>`)
        },
        close: (q) => {
          flush()
          out.push(`</${q}>`)
        },
        text: (s) => {
          text += s
        },
      },
      4,
    )
    try {
      for (const c of chunks) t.write(c)
      t.end()
    } catch (err) {
      if (!(err instanceof XmlSyntaxError || err instanceof DocError)) throw err
      out.push(`!${err.name}: ${err.message}`)
    }
    flush()
    return out.join('')
  }
  const piece = fc.constantFrom(
    '<',
    '>',
    '/',
    '=',
    '"',
    "'",
    ' ',
    '\n',
    '\r', // a CRLF split between two writes is one line feed (D07)
    'a',
    'b:c',
    '&',
    ';',
    'amp;',
    '#x41;',
    '#66;',
    '!--',
    '-->',
    '-',
    '<![CDATA[',
    ']]>',
    ']',
    '?',
    '<?x ',
    '<a>',
    '</a>',
    '<b x="1">',
    '</b>',
    '\uD83D',
    '\uDC4D',
    '\0',
    '\x01',
    'é',
  )
  const doc = fc.oneof(
    fc.array(piece, { maxLength: 30 }).map((p) => p.join('')),
    fc.array(piece, { maxLength: 30 }).map((p) => `<r>${p.join('')}</r>`),
  )

  it('throws only XmlSyntaxError or DocError, and splitting the input never changes the outcome', () => {
    fc.assert(
      fc.property(doc, fc.array(fc.nat(), { maxLength: 6 }), (xml, cuts) => {
        const at = [...new Set(cuts.map((c) => c % (xml.length + 1)))].sort((a, b) => a - b)
        const chunks = [0, ...at].map((from, k) => xml.slice(from, at[k] ?? xml.length))
        expect(outcome(chunks)).toBe(outcome([xml]))
      }),
      { numRuns: 3000 },
    )
  })
})
