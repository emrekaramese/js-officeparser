// What each reader holds for an item, against what it charges for it: a charge may not undercount by more than a
// quarter. Raise the constant in src/core/budget.ts when a row fails; constants are never lowered.
import { EDGE_LIMITS } from '../../src/api/limits.ts'
import { HELD } from '../../src/core/budget.ts'
import { extract } from '../../src/index.ts'
import * as adv from '../helpers/adversarial.ts'
import { memoryOf } from '../helpers/budget.ts'
import { MiB } from '../helpers/heap.ts'

const unlimited = { limits: { maxHeldBytes: Infinity, maxEntryBytes: Infinity, maxTotalBytes: Infinity } }
const SITES: ReadonlyArray<readonly [name: string, build: () => Uint8Array, items: number, charged: number]> = [
  ['shared strings, xlsx', () => adv.sstXlsx(1_000_000, 0, 'abcdefgh'), 1_000_000, HELD.sharedString + 16],
  ['shared strings, xlsb', () => adv.sstXlsb(1_000_000, 'abcdefgh'), 1_000_000, HELD.sharedString + 16],
  [
    'shared strings of two-byte characters',
    () => adv.sstXlsx(1_000_000, 0, 'şğıöüçİĞ'),
    1_000_000,
    HELD.sharedString + 16,
  ],
  ['cell formats, xlsx', () => adv.xfXlsx(2_000_000), 2_000_000, HELD.cellFormat],
  ['cell formats, xlsb', () => adv.xfXlsb(2_000_000), 2_000_000, HELD.cellFormat],
  [
    'SmartArt points and connections',
    () => adv.smartArtPptx(200_000),
    200_000,
    HELD.diagramPoint + HELD.diagramConnection,
  ],
  ['Word styles', () => adv.stylesDocx(200_000), 200_000, HELD.wordStyle],
  ['Word numbering instances', () => adv.numberingDocx(200_000), 200_000, HELD.wordNum],
  ['Word abstract numberings with a level', () => adv.abstractsDocx(200_000), 200_000, HELD.wordNum + HELD.wordLevel],
  ['one XML tag', () => adv.attrDocx(16 * MiB), 16 * MiB, HELD.tagChar],
]
it.each(SITES)('%s: the charge covers what is held', async (name, build, items, charged) => {
  const { r, held } = await memoryOf(build(), unlimited)
  expect(r.status, name).not.toBe('error')
  const measured = Math.ceil(Math.max(0, held - 8 * MiB) / items)
  expect(measured, `measured bytes an item (charged: ${charged})`).toBeLessThanOrEqual(Math.ceil(charged * 1.25))
})
// Not calibrated: a legitimate workbook that EDGE_LIMITS must still read. When a raised charge makes it fail, step 3
// stops and asks the developer (decision 1); maxHeldBytes is not raised on its own.
it('EDGE_LIMITS read 100,000 shared strings of 20 characters', async () => {
  const r = await extract(adv.sstXlsx(100_000, 0, 'abcdefghij0123456789'), { limits: EDGE_LIMITS })
  expect(r.status).not.toBe('error')
})
