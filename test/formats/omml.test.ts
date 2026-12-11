import { OmmlLinearizer } from '../../src/formats/omml.ts'
import { normalizeText, TextBuffer, type TextKind, tableLine } from '../../src/text/normalize.ts'
import { NS } from '../../src/xml/namespaces.ts'
import { parseXml, type XmlAttrs, type XmlHandler } from '../../src/xml/parse.ts'
import { ctx, enc } from '../helpers/common.ts'

const ROOT_NS =
  'xmlns:m="http://schemas.openxmlformats.org/officeDocument/2006/math" ' +
  'xmlns:w="http://schemas.openxmlformats.org/wordprocessingml/2006/main" ' +
  'xmlns:a="http://schemas.openxmlformats.org/drawingml/2006/main"'

/**
 * Parses `<m:oMath>` around `xml`, routes the events inside it to an OmmlLinearizer of the output limit `maxChars` and
 * the text kind `kind`, and returns its text.
 */
const linear = async (xml: string, maxChars = Infinity, kind: TextKind = 'block'): Promise<string> => {
  const math = new OmmlLinearizer(maxChars, kind)
  let depth = 0
  const router: XmlHandler = {
    start: (name, attrs) => {
      if (depth++ > 0) math.start(name, attrs)
    },
    end: (name) => {
      if (--depth > 0) math.end(name)
    },
    text: (t) => {
      if (depth > 0) math.text(t)
    },
  }
  async function* one() {
    yield enc(`<m:oMath ${ROOT_NS}>${xml}</m:oMath>`)
  }
  await parseXml(one(), router, ctx(), 'test.xml')
  return math.text()
}
const r = (t: string) => `<m:r><m:t>${t}</m:t></m:r>`
const e = (inner: string) => `<m:e>${inner}</m:e>`

it('linearizes fractions, scripts, radicals, n-ary operators, delimiters and functions', async () => {
  expect(
    await linear(
      `<m:f><m:fPr><m:type m:val="bar"/></m:fPr><m:num>${r('a')}</m:num><m:den>${r('b')}</m:den></m:f>${r('+')}` +
        `<m:sSub><m:sSubPr><m:ctrlPr/></m:sSubPr>${e(r('x'))}<m:sub>${r('i')}</m:sub></m:sSub>${r('+')}` +
        `<m:rad><m:radPr><m:degHide m:val="1"/></m:radPr><m:deg/>${e(r('y'))}</m:rad>${r('+')}` +
        `<m:nary><m:naryPr><m:chr m:val="∑"/><m:limLoc m:val="undOvr"/></m:naryPr><m:sub>${r('i=1')}</m:sub>` +
        `<m:sup>${r('n')}</m:sup>${e(r('k'))}</m:nary>` +
        `<m:d><m:dPr><m:ctrlPr/></m:dPr>${e(r('1'))}${e(r('2'))}</m:d>` +
        `<m:func><m:funcPr/><m:fName>${r('sin')}</m:fName>${e(r('θ'))}</m:func>`,
    ),
  ).toBe('(a)/(b)+x_(i)+√(y)+∑_(i=1)^(n) k(1|2)sin θ')
})

it('writes a radical’s degree when it has text', async () => {
  expect(await linear(`<m:rad><m:radPr/><m:deg>${r('3')}</m:deg>${e(r('x'))}</m:rad>`)).toBe('√[3](x)')
})

it('uses the delimiter characters of m:dPr; an empty value means no character', async () => {
  expect(
    await linear(
      `<m:d><m:dPr><m:begChr m:val="["/><m:sepChr m:val=";"/><m:endChr m:val="]"/></m:dPr>${e(r('a'))}${e(r('b'))}</m:d>`,
    ),
  ).toBe('[a;b]')
  expect(await linear(`<m:d><m:dPr><m:begChr m:val=""/><m:endChr m:val="}"/></m:dPr>${e(r('x'))}</m:d>`)).toBe('x}')
})

it('writes the separators an m:d ends with, also when its m:dPr comes after an item (CT_D puts it first)', async () => {
  expect(await linear(`<m:d>${e(r('a'))}${e(r('b'))}<m:dPr><m:sepChr m:val=";"/></m:dPr>${e(r('c'))}</m:d>`)).toBe(
    '(a;b;c)',
  )
  expect(
    await linear(
      `<m:d><m:dPr><m:sepChr m:val=","/></m:dPr>${e(r('a '))}${e(r(' b'))}<m:dPr><m:sepChr m:val=""/></m:dPr></m:d>`,
    ),
  ).toBe('(a  b)')
})

it('keeps only the first character of a structure character, so a long m:sepChr cannot multiply the output', async () => {
  const items = 1_000
  const text = await linear(
    `<m:d><m:dPr><m:begChr m:val="[${'x'.repeat(999)}"/><m:sepChr m:val=";${'y'.repeat(999)}"/>` +
      `<m:endChr m:val="]${'z'.repeat(999)}"/></m:dPr>${e(r('1')).repeat(items)}</m:d>`,
  )
  expect(text.length).toBe(2 * items + 1) // without the clamp: about a million characters
  expect(text).toBe(`[${Array(items).fill('1').join(';')}]`)
  // One character is one code point: a character outside the BMP is kept whole.
  expect(await linear(`<m:nary><m:naryPr><m:chr m:val="𝛴∑∫"/></m:naryPr>${e(r('k'))}</m:nary>`)).toBe('𝛴 k')
})

it('joins m:eqArr rows with a space', async () => {
  expect(await linear(`<m:eqArr><m:eqArrPr/>${e(r('x=1'))}${e(r('y=2'))}</m:eqArr>`)).toBe('x=1 y=2')
})

it('writes sub- and superscripts, leaving out empty optional parts with their markers', async () => {
  expect(
    await linear(
      `<m:sSubSup>${e(r('x'))}<m:sub>${r('i')}</m:sub><m:sup>${r('2')}</m:sup></m:sSubSup>${r('+')}` +
        `<m:sSup>${e(r('y'))}<m:sup/></m:sSup>${r('+')}` +
        `<m:nary><m:naryPr><m:subHide m:val="1"/><m:supHide m:val="1"/></m:naryPr><m:sub/><m:sup/>${e(r('f'))}</m:nary>`,
    ),
  ).toBe('x_(i)^(2)+y+∫ f')
})

it('concatenates an argument’s elements and nests structures', async () => {
  expect(
    await linear(
      `<m:sSup>${e(r('x'))}<m:sup>${r('n')}${r('+1')}</m:sup></m:sSup>${r('=')}` +
        `<m:rad><m:deg/>${e(`<m:f><m:num>${r('a')}</m:num><m:den><m:sSup>${e(r('b'))}<m:sup>${r('2')}</m:sup></m:sSup></m:den></m:f>`)}</m:rad>`,
    ),
  ).toBe('x^(n+1)=√((a)/(b^(2)))')
})

it('joins the parts of other structures with a space', async () => {
  expect(
    await linear(
      `<m:limLow>${e(r('lim'))}<m:lim>${r('n→∞')}</m:lim></m:limLow>${r(',')}` +
        `<m:acc><m:accPr><m:chr m:val="̂"/></m:accPr>${e(r('a'))}</m:acc>${r(',')}` +
        `<m:m><m:mr>${e(r('1'))}${e(r('0'))}</m:mr><m:mr>${e(r('0'))}${e(r('1'))}</m:mr></m:m>`,
    ),
  ).toBe('lim n→∞,a,1 0 0 1')
})

it('reads only m:t text: property elements and stray text give nothing', async () => {
  expect(
    await linear(
      '<m:r><m:rPr><m:sty m:val="p"/><m:t>m</m:t></m:rPr><w:rPr><m:t>w</m:t></w:rPr>' +
        '<a:rPr lang="tr"><m:t>a</m:t></a:rPr><m:t>x</m:t>stray<m:t>y</m:t></m:r>' +
        `<m:f><m:fPr><m:ctrlPr><m:t>c</m:t></m:ctrlPr></m:fPr><m:num>${r('1')}</m:num><m:den>${r('2')}</m:den></m:f>`,
    ),
  ).toBe('xy(1)/(2)')
})

/**
 * Feeds `levels` nested two-item m:d around one run straight into `math`: `(inner|0)`, then `((inner|0)|1)`, and so on.
 */
const nestDelimiters = (math: OmmlLinearizer, levels: number, inner: string): void => {
  const none: XmlAttrs = { get: () => undefined }
  const d = { ns: NS.m, local: 'd' }
  const arg = { ns: NS.m, local: 'e' }
  const run = { ns: NS.m, local: 'r' }
  const t = { ns: NS.m, local: 't' }
  const write = (text: string): void => {
    math.start(run, none)
    math.start(t, none)
    math.text(text)
    math.end(t)
    math.end(run)
  }
  for (let i = 0; i < levels; i++) {
    math.start(d, none)
    math.start(arg, none)
  }
  write(inner)
  for (let i = 0; i < levels; i++) {
    math.end(arg)
    math.start(arg, none)
    write(String(i))
    math.end(arg)
    math.end(d)
  }
}

it('nests delimiters without copying their inner text once per level', () => {
  const small = new OmmlLinearizer(Infinity, 'block')
  nestDelimiters(small, 3, 'x')
  expect(small.text()).toBe('(((x|0)|1)|2)')

  // Joining the items made a flat copy of the whole inner text at every level: 250 × 64 MiB here, about 2 s more
  // than the text alone. Passed up whole it costs next to nothing. Reading the text itself (a few hundred ms, more
  // when the engine has seen other kinds of strings, or other tests run alongside) is the same either way, so the
  // text is read alone first and nesting is measured against it.
  const levels = 250
  const inner = 'x'.repeat(64 * 1024 * 1024)
  const read = (depth: number): { text: string; ms: number } => {
    const math = new OmmlLinearizer(Infinity, 'block')
    const started = performance.now()
    nestDelimiters(math, depth, inner)
    const text = math.text()
    return { text, ms: performance.now() - started }
  }
  const alone = read(0)
  const nested = read(levels)
  let tail = 0
  for (let i = 0; i < levels; i++) tail += `|${i})`.length
  expect(alone.text.length).toBe(inner.length)
  expect(nested.text.length).toBe(levels + inner.length + tail)
  expect(nested.ms - alone.ms).toBeLessThan(1_000)
})

it('handles deep nesting without recursion', () => {
  const math = new OmmlLinearizer(Infinity, 'block')
  const box = { ns: NS.m, local: 'box' }
  const arg = { ns: NS.m, local: 'e' }
  const t = { ns: NS.m, local: 't' }
  const none: XmlAttrs = { get: () => undefined }
  const depth = 100_000
  for (let i = 0; i < depth; i++) {
    math.start(box, none)
    math.start(arg, none)
  }
  math.start(t, none)
  math.text('x')
  math.end(t)
  for (let i = 0; i < depth; i++) {
    math.end(arg)
    math.end(box)
  }
  expect(math.text()).toBe('x')
})

const SHY = '­'
const ZWSP = '​'

/** A seeded generator of numbers in [0, 1) (mulberry32), so that a failing seed can be run again. */
const random = (seed: number) => (): number => {
  seed = (seed + 0x6d2b79f5) | 0
  let t = Math.imul(seed ^ (seed >>> 15), 1 | seed)
  t = (t + Math.imul(t ^ (t >>> 7), 61 | t)) ^ t
  return ((t ^ (t >>> 14)) >>> 0) / 2 ** 32
}

/** A sub- or superscript with its marker, or nothing when it is empty (spec §8.3). */
const script = (marker: string, t = ''): string => (t === '' ? '' : `${marker}(${t})`)

/**
 * Random equations, as OMML and as the raw text they stand for (spec §8.3): a structure is built from its arguments
 * in its own order, each argument all its elements' texts in document order (one given twice is written once, joined),
 * and an m:d or m:nary uses the characters its last property elements set. Arguments come out of order, twice or not
 * at all, and property elements come anywhere among them, as no schema-valid equation has them. Texts hold every
 * class of character normalizing knows: kept ones, blanks, line breaks (a CR too) and deleted ones.
 */
class Equations {
  readonly #next: () => number

  constructor(seed: number) {
    this.#next = random(seed)
  }

  /** An equation: its XML and its raw text. */
  equation(): [string, string] {
    return this.#sequence(0)
  }

  #int(n: number): number {
    return Math.floor(this.#next() * n)
  }

  #pick<T>(values: readonly T[]): T {
    return values[this.#int(values.length)] as T
  }

  #run(): [string, string] {
    let t = ''
    for (let i = this.#int(4); i > 0; i--)
      t += this.#pick(['x', 'yz', ' ', '\t', '\n', '\r', '\r\n', SHY, ZWSP, '　', '😀', 'L'.repeat(12)])
    return [`<m:r><m:t>${t.replaceAll('\r', '&#13;')}</m:t></m:r>`, t]
  }

  /** Elements one after another: their XML, and their texts concatenated. */
  #sequence(depth: number): [string, string] {
    let xml = ''
    let raw = ''
    for (let i = this.#int(4); i > 0; i--) {
      const [x, t] = this.#element(depth + 1)
      xml += x
      raw += t
    }
    return [xml, raw]
  }

  #element(depth: number): [string, string] {
    if (depth > 3) return this.#run()
    switch (this.#int(8)) {
      case 0:
      case 1:
        return this.#run()
      case 2:
        return this.#structure('f', ['num', 'den'], depth, (a) => `(${a.num})/(${a.den})`)
      case 3:
        return this.#structure(
          'sSubSup',
          ['e', 'sub', 'sup'],
          depth,
          (a) => a.e + script('_', a.sub) + script('^', a.sup),
        )
      case 4:
        return this.#structure('rad', ['deg', 'e'], depth, (a) => (a.deg === '' ? `√(${a.e})` : `√[${a.deg}](${a.e})`))
      case 5: {
        const chr = this.#pick([undefined, '∑', '', ' '])
        const pr = chr === undefined ? '' : `<m:naryPr><m:chr m:val="${chr}"/></m:naryPr>`
        return this.#structure(
          'nary',
          ['sub', 'sup', 'e'],
          depth,
          (a) => (chr ?? '∫') + script('_', a.sub) + script('^', a.sup) + (a.e === '' ? '' : ` ${a.e}`),
          pr,
        )
      }
      case 6:
        return this.#delimiter(depth)
      default: {
        const [name, nameText] = this.#sequence(depth)
        const [arg, argText] = this.#sequence(depth)
        const raw = [nameText, argText].filter((t) => t !== '').join(' ')
        return [`<m:func><m:fName>${name}</m:fName><m:e>${arg}</m:e></m:func>`, raw]
      }
    }
  }

  /** A structure of `names`, given out of order, twice or not at all, with the property element `pr` among them. */
  #structure(
    local: string,
    names: readonly string[],
    depth: number,
    text: (args: Record<string, string>) => string,
    pr = '',
  ): [string, string] {
    const given = names.filter(() => this.#int(5) > 0)
    for (let i = given.length - 1; i > 0; i--) {
      if (this.#int(2) === 0) continue
      const j = this.#int(i + 1)
      ;[given[i], given[j]] = [given[j] as string, given[i] as string]
    }
    if (given.length > 0 && this.#int(4) === 0) given.push(this.#pick(given))
    const args: Record<string, string> = Object.fromEntries(names.map((name) => [name, '']))
    const children: string[] = []
    for (const name of given) {
      const [x, t] = this.#sequence(depth)
      children.push(`<m:${name}>${x}</m:${name}>`)
      args[name] += t
    }
    if (pr !== '') children.splice(this.#int(children.length + 1), 0, pr)
    return [`<m:${local}>${children.join('')}</m:${local}>`, text(args)]
  }

  /** An m:d: items, and m:dPr elements anywhere among them, the last one setting a character winning. */
  #delimiter(depth: number): [string, string] {
    type Child = { xml: string; item?: string; set?: Record<string, string> }
    const children: Child[] = []
    for (let i = this.#int(5); i > 0; i--) {
      const [x, t] = this.#sequence(depth)
      children.push({ xml: `<m:e>${x}</m:e>`, item: t })
    }
    for (let i = this.#int(3); i > 0; i--) {
      const set: Record<string, string> = {}
      let xml = ''
      for (const name of ['begChr', 'sepChr', 'endChr']) {
        if (this.#int(2) === 0) continue
        const [value, c] = this.#pick([
          ['', ''],
          [';', ';'],
          [' ', ' '],
          ['&#10;', '\n'],
          ['&#13;', '\r'],
          [SHY, SHY],
          ['‖', '‖'],
          ['😀', '😀'],
        ] as const)
        xml += `<m:${name} m:val="${value}"/>`
        set[name] = c
      }
      children.splice(this.#int(children.length + 1), 0, { xml: `<m:dPr>${xml}</m:dPr>`, set })
    }
    const chars: Record<string, string> = { begChr: '(', sepChr: '|', endChr: ')' }
    const items: string[] = []
    for (const child of children) {
      if (child.item !== undefined) items.push(child.item)
      Object.assign(chars, child.set)
    }
    return [
      `<m:d>${children.map((c) => c.xml).join('')}</m:d>`,
      `${chars.begChr}${items.join(chars.sepChr)}${chars.endChr}`,
    ]
  }
}

/**
 * What a paragraph of the output limit `max` and the text kind `kind` gives of `text` after `before`: whether it is
 * full, and the normalized text of what it holds, alone and joined with what may follow it.
 */
const held = (before: string, text: string, max: number, kind: TextKind): [boolean, ...string[]] => {
  const paragraph = new TextBuffer(max, kind)
  paragraph.append(before)
  paragraph.append(text)
  const full = paragraph.full
  const t = paragraph.take()
  return [full, ...['', 'z', '\nz'].map((after) => normalizeText(t + after))]
}

describe('random equations, with arguments out of order, twice or missing, and property elements anywhere', () => {
  const SEEDS = 600

  it('give the text written out whole, in a block and in a table cell', async () => {
    for (let seed = 1; seed <= SEEDS; seed++) {
      const [xml, raw] = new Equations(seed).equation()
      expect(normalizeText(await linear(xml)), `seed ${seed}: ${xml}`).toBe(normalizeText(raw))
      expect(tableLine([await linear(xml, Infinity, 'cell')]), `seed ${seed}: ${xml}`).toBe(tableLine([raw]))
    }
  })
  it('over the output limit, give a paragraph what the whole text gives it: the start an output shows', async () => {
    for (let seed = 1; seed <= SEEDS; seed++) {
      const [xml] = new Equations(seed).equation()
      for (const kind of ['block', 'cell'] as const) {
        const whole = await linear(xml, Infinity, kind)
        for (const max of [0, 4, 11, 30]) {
          const bounded = await linear(xml, max, kind)
          for (const before of ['', 'pq ']) {
            expect(held(before, bounded, max, kind), `seed ${seed} ${kind} ${max}: ${xml}`).toEqual(
              held(before, whole, max, kind),
            )
          }
        }
      }
    }
  })
})
