import { StringJoiner } from '../../core/strings'
import type { OpcPackage } from '../../opc/package'
import { normalizeText } from '../../text/normalize'
import { BRT, RecordBlock, readBinPart } from './records'

const LF = 0x0a

/**
 * Reads the shared-string table of the part `part` of `pkg` (`sharedStrings.bin`): each
 * BrtSSTItem inside the SST block (BrtBeginSst … BrtEndSst) is one entry, in order, an empty one included. The text of
 * an entry is the XLWideString of its RichStr, after the flag byte; its formatting runs and phonetic text are not read,
 * and `_xHHHH_` is kept as written (decision 13). `cstTotal` and `cstUnique` are not read: nothing is allocated ahead.
 *
 * An entry is stored normalized (normalizeText), as Plan 3's SharedStringsReader stores it: a whitespace-only entry is
 * stored as ''. The SST block follows the rules of RecordBlock (a second one is CORRUPT, decision 15); errors name
 * `part`. Rejects with the errors of readBinPart too (CORRUPT 'Part not found' when the part is missing; an entry larger
 * than MAX_RECORD_BYTES is CORRUPT, decision 14).
 */
export async function readSst(pkg: OpcPackage, part: string): Promise<readonly string[]> {
  const strings: string[] = []
  const sst = new RecordBlock(BRT.BEGIN_SST, BRT.END_SST, part)
  await readBinPart(pkg, part, (type, data) => {
    if (sst.step(type)) return true
    // normalizeText returns a flat string that owns its memory.
    if (type === BRT.SST_ITEM && sst.open) strings.push(normalizeText(data.wideString(1).text))
    return true
  })
  sst.finish()
  return strings
}

/**
 * The text of an XLSB cell with each CRLF and lone CR made a LF, in one pass, as the second step of Plan 3's
 * decodeCellText; `text` itself when it holds no CR. Nothing else changes: no `_xHHHH_` unescaping, no trimming.
 */
export function lf(text: string): string {
  let cr = text.indexOf('\r')
  if (cr === -1) return text
  const out = new StringJoiner()
  let from = 0
  while (cr !== -1) {
    out.append(text.slice(from, cr))
    out.append('\n')
    from = text.charCodeAt(cr + 1) === LF ? cr + 2 : cr + 1
    cr = text.indexOf('\r', from)
  }
  out.append(text.slice(from))
  return out.take()
}
