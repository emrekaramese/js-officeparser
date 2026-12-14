// What following a relationship costs (CEK-1; roadmap v2 §6.9): a target is resolved twice at most, however often it
// is asked for, and what is kept of the resolved targets stays within about twice the text of the relationships.
import { openPackage } from '../../../src/opc/package.ts'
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
