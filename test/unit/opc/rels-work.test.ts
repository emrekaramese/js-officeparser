// What following a relationship costs (CEK-1; roadmap v2 §6.9): a target is resolved twice at most, however often it
// is asked for, and what is kept of the resolved targets stays within about twice the text of the relationships.
import { DocError } from '../../../src/api/errors.ts'
import { isSkippable } from '../../../src/core/part-policy.ts'
import { hash } from '../../../src/core/strings.ts'
import { openPackage } from '../../../src/opc/package.ts'
import { MAX_PART_NAME_CHARS } from '../../../src/opc/part-name.ts'
import { zipOf } from '../../helpers/pptx.ts'

const RELS = (...rels: string[]) =>
  `<Relationships xmlns="http://schemas.openxmlformats.org/package/2006/relationships">${rels.join('')}</Relationships>`
const REL = (id: string, kind: string, target: string) =>
  `<Relationship Id="${id}" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/${kind}" Target="${target}"/>`
/** A target of 900 characters of `a/../` before `tail`: it resolves to what `tail` alone does. */
const dotted = (tail: string) => `${'a/../'.repeat(180)}${tail}`

it('resolves a target twice at most, however often and in whatever order it is asked for', async () => {
  const pkg = await openPackage(
    ...(await zipOf({
      'ppt/_rels/presentation.xml.rels': RELS(
        REL('rId1', 'slide', dotted('slides/slide1.xml')),
        REL('rId2', 'slide', dotted('slides/missing%201.xml')),
      ),
      'ppt/slides/slide1.xml': '<a/>',
    })),
  )
  const rels = await pkg.rels('ppt/presentation.xml')
  // Rels asks the package whether a part exists once for a target that is found, twice for one that is not and whose
  // escapes decode to another name: the calls count the resolutions.
  const has = vi.spyOn(pkg, 'has')
  for (let k = 0; k < 1000; k++) {
    expect(rels.targetAt(0)).toBe('ppt/slides/slide1.xml')
    expect(rels.get('rId2')?.target).toBe('ppt/slides/missing 1.xml')
    expect(rels.get('rId1')?.target).toBe('ppt/slides/slide1.xml')
  }
  expect(has).toHaveBeenCalledTimes(2 * 1 + 2 * 2)
})

it('keeps no target of relationships that are each asked for once (spec §5.2)', async () => {
  const many = Array.from({ length: 2000 }, (_, k) => REL(`rId${k}`, 'slide', `slides/s${k}.xml`))
  const pkg = await openPackage(...(await zipOf({ 'ppt/_rels/presentation.xml.rels': RELS(...many) })))
  const rels = await pkg.rels('ppt/presentation.xml')
  const has = vi.spyOn(pkg, 'has')
  for (let i = 0; i < rels.length; i++) rels.targetAt(i)
  expect(has).toHaveBeenCalledTimes(2000)
  // A second round resolves each again (and keeps it); a third finds every one kept.
  for (let i = 0; i < rels.length; i++) rels.targetAt(i)
  expect(has).toHaveBeenCalledTimes(4000)
  for (let i = 0; i < rels.length; i++) rels.targetAt(i)
  expect(has).toHaveBeenCalledTimes(4000)
})

it('keeps resolved targets only within about twice the text of the relationships', async () => {
  // 2,000 targets of some 10 characters from a part in a folder of 990: each resolved name has about 1,000 characters,
  // so kept whole they would hold some 2M characters, a hundred times the relationships' text.
  const source = `ppt/${'d'.repeat(990)}/p.xml`
  const many = Array.from({ length: 2000 }, (_, k) => REL(`r${k}`, 'slide', `s${k}.xml`))
  const pkg = await openPackage(
    ...(await zipOf({ [`ppt/${'d'.repeat(990)}/_rels/p.xml.rels`]: RELS(...many), [source]: '<a/>' })),
  )
  const rels = await pkg.rels(source)
  const has = vi.spyOn(pkg, 'has')
  for (let round = 0; round < 2; round++) for (let i = 0; i < rels.length; i++) rels.targetAt(i)
  expect(has).toHaveBeenCalledTimes(4000)
  has.mockClear()
  for (let i = 0; i < rels.length; i++) expect(rels.targetAt(i)).toBe(`ppt/${'d'.repeat(990)}/s${i}.xml`)
  // The text is 2,000 Ids and targets, 25,780 characters: twice that and 4,096 more are 55,656, which hold the first 55
  // names (ten of 1,001 characters, then 45 of 1,002). The other 1,945 are resolved again.
  expect(has).toHaveBeenCalledTimes(2000 - 55)
})

it('the bound on a part name is 1,024 characters', () => {
  expect(MAX_PART_NAME_CHARS).toBe(1024)
})

it('keeps a Target longer than the bound as a stand-in that names no part and costs no more than a short one', async () => {
  const long = `${'a/../'.repeat(400_000)}slides/slide1.xml`
  const atBound = 'x'.repeat(MAX_PART_NAME_CHARS)
  const pkg = await openPackage(
    ...(await zipOf({
      'ppt/_rels/presentation.xml.rels': RELS(
        REL('rId1', 'slide', long),
        REL('rId2', 'slide', atBound),
        REL('rId3', 'slide', `${atBound}x`),
        REL('rId4', 'slide', `${'y'.repeat(5000)}a`),
        REL('rId5', 'slide', `${'y'.repeat(5000)}b`),
      ),
      'ppt/slides/slide1.xml': '<a/>',
    })),
  )
  const rels = await pkg.rels('ppt/presentation.xml')
  // Its first 1,024 characters ('a/../' 204 times, then 'a/..'), '…', its length and the hash of all of it.
  expect(rels.targetAt(0)).toBe(`ppt/a/..…${long.length}:${hash(long)}`)
  expect(pkg.has(rels.targetAt(0))).toBe(false)
  // At the bound a target is kept as written; one character more makes it a stand-in.
  expect(rels.targetAt(1)).toBe(`ppt/${atBound}`)
  expect(rels.targetAt(2)).toBe(`ppt/${atBound}…1025:${hash(`${atBound}x`)}`)
  // Long targets that differ anywhere stay different names, alike up to the bound.
  const [a, b] = [rels.targetAt(3), rels.targetAt(4)]
  expect(a).not.toBe(b)
  expect(a.slice(0, 'ppt/'.length + MAX_PART_NAME_CHARS + 1)).toBe(`ppt/${'y'.repeat(MAX_PART_NAME_CHARS)}…`)
  expect(b.slice(0, 'ppt/'.length + MAX_PART_NAME_CHARS + 1)).toBe(a.slice(0, 'ppt/'.length + MAX_PART_NAME_CHARS + 1))
  for (let i = 0; i < rels.length; i++) expect(rels.targetAt(i).length).toBeLessThan(MAX_PART_NAME_CHARS + 64)
})

it('does not read the relationships of a part whose name is longer than the bound', async () => {
  const folder = `ppt/${'d'.repeat(MAX_PART_NAME_CHARS)}`
  const relsPart = `${folder}/_rels/s.xml.rels`
  const pkg = await openPackage(
    ...(await zipOf({ [relsPart]: RELS(REL('rId1', 'notesSlide', 'n.xml')), [`${folder}/s.xml`]: '<a/>' })),
  )
  const spent = pkg.ctx.bytes.totalBytes
  const err = await pkg.rels(`${folder}/s.xml`).catch((e: unknown) => e)
  expect(err).toBeInstanceOf(DocError)
  expect(err).toMatchObject({
    code: 'CORRUPT',
    part: relsPart,
    message: 'The name of the part is longer than 1,024 characters: its relationships are not read',
  })
  expect(isSkippable(err)).toBe(true)
  // The rels part was not inflated, and the failed read is kept like any other.
  expect(pkg.ctx.bytes.totalBytes).toBe(spent)
  await expect(pkg.rels(`${folder}/s.xml`)).rejects.toBe(err)
})

it('reads the relationships of a part whose name is exactly at the bound', async () => {
  const name = `ppt/${'d'.repeat(MAX_PART_NAME_CHARS - 'ppt//s.xml'.length)}/s.xml`
  expect(name.length).toBe(MAX_PART_NAME_CHARS)
  const relsPart = name.replace('/s.xml', '/_rels/s.xml.rels')
  const pkg = await openPackage(
    ...(await zipOf({ [relsPart]: RELS(REL('rId1', 'notesSlide', 'n.xml')), [name]: '<a/>' })),
  )
  expect((await pkg.rels(name)).get('rId1')?.target).toBe(name.replace('/s.xml', '/n.xml'))
})

it('counts an escape in a Target as one character against the bound, as names of non-Latin letters are written', async () => {
  // 120 letters of three bytes: 1,091 characters as written (each letter is %XX%XX%XX), 371 with an escape as one.
  const name = '中'.repeat(120)
  const written = `slides/${encodeURIComponent(name)}.xml`
  // 1,100 escapes: 3,311 characters as written, 1,111 with an escape as one, past the bound.
  const past = `slides/${'%41'.repeat(1100)}.xml`
  const pkg = await openPackage(
    ...(await zipOf({
      'ppt/_rels/presentation.xml.rels': RELS(REL('rId1', 'slide', written), REL('rId2', 'slide', past)),
      [`ppt/slides/${name}.xml`]: '<a/>',
    })),
  )
  const rels = await pkg.rels('ppt/presentation.xml')
  expect(written.length).toBe(1091)
  expect(rels.targetAt(0)).toBe(`ppt/slides/${name}.xml`)
  expect(pkg.has(rels.targetAt(0))).toBe(true)
  expect(rels.targetAt(1).endsWith(`…3311:${hash(past)}`)).toBe(true)
  expect(pkg.has(rels.targetAt(1))).toBe(false)
})
