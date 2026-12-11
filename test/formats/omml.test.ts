import { DEFAULT_LIMITS } from '../../src/api/limits.ts'
import { OmmlLinearizer } from '../../src/formats/omml.ts'
import { NS } from '../../src/xml/namespaces.ts'
import { parseXml, type XmlAttrs, type XmlHandler } from '../../src/xml/parse.ts'
import { ctx, enc } from '../helpers/common.ts'

const ROOT_NS =
  'xmlns:m="http://schemas.openxmlformats.org/officeDocument/2006/math" ' +
  'xmlns:w="http://schemas.openxmlformats.org/wordprocessingml/2006/main" ' +
  'xmlns:a="http://schemas.openxmlformats.org/drawingml/2006/main"'

/**
 * Parses `<m:oMath>` around `xml`, routes the events inside it to an OmmlLinearizer of the output limit `maxChars` and
 * returns its text.
 */
const linear = async (xml: string, maxChars = Infinity): Promise<string> => {
  const math = new OmmlLinearizer(maxChars, 'block')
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

it('applies an m:dPr that comes after items from where it appears', async () => {
  // Ruling: CT_D puts m:dPr before the items, so one after them is schema-invalid; it applies from where it appears,
  // to the separators after it. Writing the last one for every separator held the text around them raw and uncounted
  // (5ce1a5c, reverted: see the m:d heap test in test/e2e/pptx-regressions.test.ts).
  const xml = `<m:d>${e(r('a'))}${e(r('b'))}<m:dPr><m:sepChr m:val=";"/></m:dPr>${e(r('c'))}</m:d>`
  expect(await linear(xml, DEFAULT_LIMITS.maxOutputChars)).toBe('(a|b;c)')
})

it('builds a structure from its arguments in schema order, also when they come in another order', async () => {
  // Ruling: the order of a structure's arguments follows its schema template (CT_F: m:num, then m:den); arguments in
  // a schema-invalid order are accepted as they are and placed by that template below the output limit. Past it, an
  // argument that comes after the limit is reached is not read (the accepted cost of the ruling).
  const xml = `<m:f><m:den>${r('b')}</m:den><m:num>${r('a')}</m:num></m:f>`
  expect(await linear(xml, DEFAULT_LIMITS.maxOutputChars)).toBe('(a)/(b)')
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
