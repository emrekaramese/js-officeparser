// The same pattern in every reader: what a reader holds is charged to maxHeldBytes (roadmap v2 §6.9).
import { HELD } from '../../src/core/budget.ts'
import { extract } from '../../src/index.ts'
import { asFailure, asSuccess } from '../helpers/common.ts'
import { buildXlsb } from '../helpers/xlsb.ts'
import { buildXlsx } from '../helpers/xlsx.ts'

const KiB = 1024
const LIMIT = 256 * KiB
const opts = { limits: { maxHeldBytes: LIMIT } }
/** Items of `cost` bytes that go over LIMIT, and that fit in half of it. */
const over = (cost: number): number => Math.ceil(LIMIT / cost) + 64
const fits = (cost: number): number => Math.floor(LIMIT / 2 / cost)
const exceeded = (part: string) => ({
  code: 'LIMIT_EXCEEDED',
  message: `The document makes the reader hold more than maxHeldBytes (${LIMIT} bytes); the limit was reached in part "${part}"`,
  part,
  limit: 'maxHeldBytes',
})

const NS = 'http://schemas.openxmlformats.org/spreadsheetml/2006/main'

describe('shared strings are charged in both workbook formats', () => {
  const xlsx = (n: number) =>
    buildXlsx({
      sst: `<sst xmlns="${NS}">${'<si><t>a</t></si>'.repeat(n)}</sst>`,
      sheets: [{ name: 'S', rows: [[{ t: 's', v: '0' }]] }],
    })
  const xlsb = (n: number) =>
    buildXlsb({
      sst: Array.from({ length: n }, () => 'a'),
      sheets: [{ name: 'S', rows: [{ r: 1, cells: [{ c: 1, t: 'isst', v: 0 }] }] }],
    })
  it.each([
    ['xlsx', xlsx, 'xl/sharedStrings.xml'],
    ['xlsb', xlsb, 'xl/sharedStrings.bin'],
  ] as const)('%s', async (_format, build, part) => {
    const cost = HELD.sharedString + 2
    expect(asSuccess(await extract(build(fits(cost)), opts)).text).toBe('S\n\na')
    expect(asFailure(await extract(build(over(cost)), opts)).error).toEqual(exceeded(part))
  })
  it('a longer string costs more: two bytes a character', async () => {
    const long = 'x'.repeat(1000)
    const n = Math.ceil(LIMIT / (HELD.sharedString + 2000)) + 4
    const sst = `<sst xmlns="${NS}">${`<si><t>${long}</t></si>`.repeat(n)}</sst>`
    const r = await extract(buildXlsx({ sst, sheets: [{ name: 'S', rows: [[{ t: 's', v: '0' }]] }] }), opts)
    expect(asFailure(r).error).toEqual(exceeded('xl/sharedStrings.xml'))
  })
})
