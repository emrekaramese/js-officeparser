import { expect, it } from 'vitest'
import { MAX_RECORD_BYTES } from '../../../../src/formats/xlsb/records.ts'
import { lf, readSst } from '../../../../src/formats/xlsb/strings.ts'
import { concat } from '../../../helpers/common.ts'
import { brt, pkgOf, rec, xlsbFiles } from '../../../helpers/xlsb.ts'

const sstOf = async (...items: Uint8Array[]) =>
  readSst(
    await pkgOf({ 's.bin': concat(rec(159, brt.u32(items.length), brt.u32(0xffffffff)), ...items, rec(160)) }),
    's.bin',
  )
const item = (s: string) => rec(19, brt.u8(0), brt.wide(s))
/** readSst of a part `s.bin` holding exactly `records`. */
const partOf = async (...records: Uint8Array[]) => readSst(await pkgOf({ 's.bin': concat(...records) }), 's.bin')

it('stores items normalized, as the XLSX reader stores shared strings, without unescaping _xHHHH_', async () => {
  expect(await sstOf(item('  a  b  '), item('ğ😀'), item('satır\r\nsonu'), item('_x0041_'))).toEqual([
    'a b',
    'ğ😀',
    'satır\nsonu',
    '_x0041_',
  ])
})

it('reads only the base text of rich and phonetic items', async () => {
  expect(
    await sstOf(
      rec(19, brt.u8(0x03), brt.wide('漢字'), brt.u32(1), brt.u16(0), brt.u16(1), brt.wide('かんじ'), brt.u32(0)),
      rec(19, brt.u8(0x01), brt.wide('kalın'), brt.u32(2), brt.u16(0), brt.u16(1), brt.u16(2), brt.u16(2)),
    ),
  ).toEqual(['漢字', 'kalın'])
})

it('lf turns CRLF and a lone CR into LF, characters XML does not allow into U+FFFD, and nothing else', () => {
  expect(lf('a\r\nb\rc\n_x000D_')).toBe('a\nb\nc\n_x000D_')
  expect(['', '\r', '\r\n', '\r\r\n\n', 'a\n\rb', '  x\t\u2028'].map(lf)).toEqual([
    '',
    '\n',
    '\n',
    '\n\n\n',
    'a\n\nb',
    '  x\t\u2028',
  ])
  // C0 controls other than tab, LF and CR, U+FFFE, U+FFFF and a surrogate that is not half of a pair, as XLSX's
  // decoding gives them; a pair, U+FFFD, U+E000 and U+0085 stay.
  expect(
    [
      '\u0000',
      'a\u0001b',
      '\u000b\u000c',
      '\u001f\r\n\u0008',
      '\ufffe\uffff',
      '\ud800',
      'x\udc00',
      '\ud800\r\n',
      '\udbff',
    ].map(lf),
  ).toEqual([
    '\ufffd',
    'a\ufffdb',
    '\ufffd\ufffd',
    '\ufffd\n\ufffd',
    '\ufffd\ufffd',
    '\ufffd',
    'x\ufffd',
    '\ufffd\n',
    '\ufffd',
  ])
  expect(['😀', '\ud83d\ude00\ud83d', '\ufffd\ue000\u0085\u00a0', '\udc00\ud800\udc00'].map(lf)).toEqual([
    '😀',
    '😀\ufffd',
    '\ufffd\ue000\u0085\u00a0',
    '\ufffd\ud800\udc00',
  ])
})

it('stores items with the characters XML does not allow made U+FFFD before they are normalized, as XLSX does', async () => {
  // normalizeText alone would delete the NUL and make the vertical tab a space.
  expect(await sstOf(item('a\u0000b'), item('a\u000bb'), item(' \u0001 '))).toEqual(['a\ufffdb', 'a\ufffdb', '\ufffd'])
})

it('keeps empty and blank items in their places, and trusts no count', async () => {
  // cstUnique says 0xffffffff: nothing is allocated ahead; the items read are the table.
  expect(await sstOf(item(''), item(' \t '), item('b'))).toEqual(['', '', 'b'])
  expect(await partOf(rec(159, brt.u32(5), brt.u32(5)), item('tek'), rec(160))).toEqual(['tek'])
  expect(await partOf(rec(159), rec(160))).toEqual([])
  expect(await partOf()).toEqual([])
})

it('reads items only inside the SST block', async () => {
  expect(await partOf(item('önce'), rec(159), item('a'), rec(160), item('sonra'))).toEqual(['a'])
})

it.each([
  ['a second SST block (decision 15)', [rec(159), rec(160), rec(159), rec(160)], 'A BIFF12 block is opened twice'],
  ['an SST block opened inside itself', [rec(159), rec(159), rec(160)], 'A BIFF12 block is opened twice'],
  ['a stray end', [item('a'), rec(160)], 'A BIFF12 end record has no matching begin record'],
  ['an unclosed SST block', [rec(159), item('a')], 'The part ends inside a BIFF12 block'],
])('rejects %s as CORRUPT', async (_, records, message) => {
  await expect(partOf(...records)).rejects.toMatchObject({ name: 'DocError', code: 'CORRUPT', message, part: 's.bin' })
})

it('rejects an item longer than MAX_RECORD_BYTES as CORRUPT (decision 14)', async () => {
  const long = 'a'.repeat(MAX_RECORD_BYTES / 2)
  await expect(sstOf(item('a'), item(long))).rejects.toMatchObject({
    code: 'CORRUPT',
    message: 'A BIFF12 record is too large to read',
    part: 's.bin',
  })
  // Three code units shorter, the record fits: 1 flag byte, 4 for cch, 2 a code unit.
  expect((await sstOf(item(long.slice(0, -3))))[0]).toHaveLength(MAX_RECORD_BYTES / 2 - 3)
})

it('reads the shared strings part the helper builds', async () => {
  const files = xlsbFiles({ sst: ['bir', ' iki ', 'üç\r\n'], sheets: [] })
  expect(await readSst(await pkgOf(files), 'xl/sharedStrings.bin')).toEqual(['bir', 'iki', 'üç'])
})
