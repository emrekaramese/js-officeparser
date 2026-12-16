import { expect, it } from 'vitest'
import { classifyNumFmt, MAX_PATTERNS, parsePattern } from '../../../../src/formats/sheet/numfmt.ts'
import { GENERAL_STYLES, readStyles } from '../../../../src/formats/xlsb/styles.ts'
import { concat } from '../../../helpers/common.ts'
import { brt, pkgOf, rec, xlsbFiles } from '../../../helpers/xlsb.ts'

/** A BrtFmt: ifmt, stFmtCode. */
const fmt = (id: number, code: string) => rec(44, brt.u16(id), brt.wide(code))
/** A BrtXF (16 bytes) whose iFmt is `id`. */
const xf = (id: number) => rec(47, brt.u16(0), brt.u16(id), new Uint8Array(12))
/** readStyles of a part `st.bin` holding BrtBeginStyleSheet, `records`, BrtEndStyleSheet. */
const stylesOf = async (...records: Uint8Array[]) =>
  readStyles(await pkgOf({ 'st.bin': concat(rec(278), ...records, rec(279)) }), 'st.bin')
const kinds = (styles: { fmtOf(xf: number): unknown }, n: number) =>
  Array.from({ length: n }, (_, i) => styles.fmtOf(i))
const GENERAL = classifyNumFmt(0, undefined)

it('maps cell XFs to number formats through built-in and custom ids', async () => {
  const files = xlsbFiles({
    numFmts: [
      [164, 'yyyy-mm-dd'],
      [165, '0.0%'],
    ],
    xfs: [0, 14, 164, 10, 165],
    sheets: [],
  })
  const styles = await readStyles(await pkgOf(files), 'xl/styles.bin')
  expect(styles.fmtOf(0).kind).toBe('number')
  expect(styles.fmtOf(1).kind).toBe('date')
  expect(styles.fmtOf(2).kind).toBe('date')
  expect(styles.fmtOf(3)).toEqual({ kind: 'percent', decimals: 2 })
  expect(styles.fmtOf(4)).toEqual({ kind: 'percent', decimals: 1 })
  expect(styles.fmtOf(99)).toEqual(classifyNumFmt(0, undefined))
  expect(styles.fmtOf(99)).toBe(GENERAL)
  expect(GENERAL_STYLES.fmtOf(5)).toEqual(classifyNumFmt(0, undefined))
  expect([GENERAL_STYLES.fmtOf(0), GENERAL_STYLES.fmtOf(-1)]).toEqual([GENERAL, GENERAL])
})

it('classifies a format by its id as XLSX does: a code written for the id decides, a built-in id too; of two codes the last counts', async () => {
  const styles = await stylesOf(
    rec(615, brt.u32(3)),
    fmt(14, '0.00'),
    fmt(170, '0.00'),
    fmt(170, 'hh:mm'),
    rec(616),
    rec(617, brt.u32(4)),
    xf(14),
    xf(170),
    xf(171),
    xf(46),
    rec(618),
  )
  expect(kinds(styles, 4)).toEqual([
    { kind: 'number', decimals: 0, pattern: parsePattern('0.00') },
    { kind: 'time', decimals: 0 },
    GENERAL,
    { kind: 'duration', decimals: 0 },
  ])
})

it('reads formats only inside Fmts and XFs only inside CellXFs; cell style XFs are not cell XFs', async () => {
  const styles = await stylesOf(
    fmt(164, 'yyyy'),
    rec(615, brt.u32(0)),
    rec(616),
    rec(626, brt.u32(1)),
    xf(10),
    rec(627),
    xf(10),
    rec(617, brt.u32(1)),
    xf(164),
    rec(618),
    xf(9),
  )
  // The xf outside CellXFs is not one, so fmtOf(1) is past the end; 164 has no code in Fmts.
  expect(kinds(styles, 2)).toEqual([GENERAL, GENERAL])
  // The formats are known once the part is read: Fmts after CellXFs counts as well.
  const later = await stylesOf(rec(617), xf(164), rec(618), rec(615), fmt(164, 'yyyy'), rec(616))
  expect(kinds(later, 2)).toEqual([{ kind: 'date', decimals: 0 }, GENERAL])
})

it('reads a format written as two ACFMT blocks (BrtACBegin BrtFmt BrtACEnd), the last code counting (XLSB-1)', async () => {
  const ac = (id: number, code: string) => concat(rec(37), fmt(id, code), rec(38))
  const styles = await stylesOf(
    ac(166, 'yyyy'), // outside Fmts: not read
    rec(615, brt.u32(2)),
    ac(164, '[$-411]ggge"年"m"月"d"日";@'),
    ac(164, '[$-ja-JP-x-gannen]ggge"年"m"月"d"日";@'),
    ac(165, 'General'),
    ac(165, '[$-x-systime]h:mm:ss AM/PM'),
    rec(616),
    rec(617, brt.u32(3)),
    xf(164),
    xf(165),
    xf(166),
    rec(37),
    xf(14), // an XF inside an AC block is not a cell XF
    rec(38),
    rec(618),
  )
  expect(kinds(styles, 4)).toEqual([{ kind: 'date', decimals: 0 }, { kind: 'time', decimals: 0 }, GENERAL, GENERAL])
})

it('without a CellXFs block every cell XF is General', async () => {
  expect(kinds(await stylesOf(rec(615), fmt(164, 'yyyy'), rec(616)), 3)).toEqual([GENERAL, GENERAL, GENERAL])
  expect(kinds(await stylesOf(), 1)).toEqual([GENERAL])
})

it('tracks Fmts and CellXFs each on its own: one opened while the other is open is read', async () => {
  const styles = await stylesOf(rec(615), rec(617), fmt(164, 'yyyy'), xf(164), rec(616), xf(10), rec(618))
  expect(kinds(styles, 2)).toEqual([
    { kind: 'date', decimals: 0 },
    { kind: 'percent', decimals: 2 },
  ])
})

it.each([
  ['a second Fmts block', [rec(615), rec(616), rec(615), rec(616)], 'A BIFF12 block is opened twice'],
  ['a second CellXFs block', [rec(617), rec(618), rec(617), rec(618)], 'A BIFF12 block is opened twice'],
  ['a stray Fmts end', [rec(616)], 'A BIFF12 end record has no matching begin record'],
  ['a CellXFs end after Fmts', [rec(615), rec(618)], 'A BIFF12 end record has no matching begin record'],
  ['an unclosed CellXFs block', [rec(617), xf(14)], 'The part ends inside a BIFF12 block'],
  ['an unclosed Fmts block', [rec(615), rec(617), rec(618)], 'The part ends inside a BIFF12 block'],
])('rejects %s as CORRUPT', async (_, records, message) => {
  await expect(stylesOf(...records)).rejects.toMatchObject({
    name: 'DocError',
    code: 'CORRUPT',
    message,
    part: 'st.bin',
  })
})

it('rejects an XF cut short with the record reader’s CORRUPT', async () => {
  await expect(stylesOf(rec(617), rec(47, brt.u16(0)), rec(618))).rejects.toMatchObject({
    code: 'CORRUPT',
    message: 'A BIFF12 record field runs past the end of its record',
    part: 'st.bin',
  })
})

it('gives at most MAX_PATTERNS patterns to the custom formats of the part, as XLSX does (XP-3)', async () => {
  const fmts = [
    ...Array.from({ length: MAX_PATTERNS }, () => fmt(164, '0.00')),
    fmt(166, ';;;'),
    ...Array.from({ length: MAX_PATTERNS - 1 }, (_, i) => fmt(200 + i, `0" u${i}"`)),
    fmt(165, '#,##0.00'),
  ]
  const ids = [164, 166, 200, 200 + MAX_PATTERNS - 2, 165]
  const styles = await stylesOf(
    rec(615, brt.u32(fmts.length)),
    ...fmts,
    rec(616),
    rec(617, brt.u32(ids.length)),
    ...ids.map(xf),
    rec(618),
  )
  expect(ids.map((_, i) => styles.fmtOf(i).pattern !== undefined)).toEqual([true, false, true, true, false])
})
