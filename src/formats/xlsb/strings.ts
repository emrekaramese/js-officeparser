import { HELD } from '../../core/budget'
import { StringJoiner } from '../../core/strings'
import type { OpcPackage } from '../../opc/package'
import { normalizeText } from '../../text/normalize'
import { isHigh, isLow, isPlain, REPLACEMENT_CHARACTER } from '../xlsx/strings'
import { BRT, RecordBlock, readBinPart } from './records'

const LF = 0x0a
const CR = 0x0d

/**
 * Reads the shared-string table of the part `part` of `pkg` (`sharedStrings.bin`): each
 * BrtSSTItem inside the SST block (BrtBeginSst … BrtEndSst) is one entry, in order, an empty one included. The text of
 * an entry is the XLWideString of its RichStr, after the flag byte; its formatting runs and phonetic text are not read,
 * and `_xHHHH_` is kept as written (decision 13). `cstTotal` and `cstUnique` are not read: nothing is allocated ahead.
 *
 * An entry is stored as Plan 3's SharedStringsReader stores it: its characters XML does not allow made U+FFFD (lf),
 * then normalized (normalizeText), so a whitespace-only entry is stored as ''. Each entry is charged to maxHeldBytes
 * (HELD.sharedString, plus 2 bytes a character) before it is stored: LIMIT_EXCEEDED past it. The SST block follows the
 * rules of RecordBlock (a second one is CORRUPT, decision 15); errors name `part`. Rejects with the errors of
 * readBinPart too (CORRUPT 'Part not found' when the part is missing; an entry larger than MAX_RECORD_BYTES is CORRUPT,
 * decision 14).
 */
export async function readSst(pkg: OpcPackage, part: string): Promise<readonly string[]> {
  const strings: string[] = []
  const sst = new RecordBlock(BRT.BEGIN_SST, BRT.END_SST, part)
  const held = pkg.ctx.held
  await readBinPart(
    pkg,
    part,
    (type, data) => {
      if (sst.step(type)) return true
      if (type === BRT.SST_ITEM && sst.open) {
        // normalizeText returns a flat string that owns its memory.
        const text = normalizeText(lf(data.wideString(1).text))
        held.charge(part, HELD.sharedString + 2 * text.length)
        strings.push(text)
      }
      return true
    },
    true,
  )
  sst.finish()
  return strings
}

/**
 * The text of an XLSB string as Plan 3's decodeCellText gives the text of an XLSX cell, without its `_xHHHH_` step
 * (decision 13): each CRLF and lone CR a LF, and each character XML does not allow U+FFFD (isPlain: a C0 control other
 * than tab, LF and CR, U+FFFE, U+FFFF, and a surrogate that is not half of a pair; the UTF-16 decoder already gives
 * U+FFFD for the last), so that the same workbook gives the same text in both formats. One pass over the code units,
 * with no regular expression; `text` itself when nothing changes. Nothing is trimmed.
 */
export function lf(text: string): string {
  let out: StringJoiner | undefined
  /** Where the current run of characters kept as they are starts. */
  let run = 0
  const n = text.length
  for (let i = 0; i < n; i++) {
    const c = text.charCodeAt(i)
    if (isPlain(c)) continue
    if (isHigh(c) && i + 1 < n && isLow(text.charCodeAt(i + 1))) {
      i++
      continue
    }
    out ??= new StringJoiner()
    out.append(text.slice(run, i))
    if (c !== CR) out.append(REPLACEMENT_CHARACTER)
    else {
      out.append('\n')
      if (text.charCodeAt(i + 1) === LF) i++
    }
    run = i + 1
  }
  if (out === undefined) return text
  out.append(text.slice(run))
  return out.take()
}
