import { DocError } from '../../api/errors'
import { HELD } from '../../core/budget'
import type { OpcPackage } from '../../opc/package'
import { classifyNumFmt, GENERAL, type NumFmt, patternBudget, patternBytes } from '../sheet/numfmt'
import { BRT, RecordBlock, type RecordData, readBinPart } from './records'
import { lf } from './strings'

/** The number formats of a workbook's cell styles. */
export interface XlsbStyles {
  /** The number format of the cell XF `xf` (a cell's style index); General for one the part does not have. */
  fmtOf(xf: number): NumFmt
}

/** The styles of a workbook without a styles part, or whose styles part cannot be read: every cell is General. */
export const GENERAL_STYLES: XlsbStyles = Object.freeze({ fmtOf: (): NumFmt => GENERAL })

/**
 * Reads the number formats of the cell styles of the styles part `part` of `pkg` (`styles.bin`),
 * as Plan 3's StylesReader reads `x:styleSheet`: the custom formats, each BrtFmt inside the Fmts block (BrtBeginFmts …
 * BrtEndFmts: `ifmt`, `stFmtCode`), and the format id (`iFmt`) of each BrtXF inside the CellXFs block (BrtBeginCellXFs …
 * BrtEndCellXFs), in order. The XFs of CellStyleXFs and every other record give nothing.
 *
 * A BrtFmt inside an AC block of the Fmts block ([MS-XLSB] 2.1.7.50: a format may be written as two ACFMT, each
 * BrtACBegin BrtFmt BrtACEnd) is read as one outside it; of the codes of one id the last counts.
 *
 * `fmtOf(xf)` is classifyNumFmt of the XF's format id and the code of that id: a code written for the id decides, a
 * built-in id too, of two codes for one id the last counts, and an `xf` past the CellXFs is General. As in
 * StylesReader, a custom format is classified as it is read and its code is not kept (a number whose code has a
 * pattern keeps the pattern, at most MAX_PATTERNS of them for the part), and each XF's format is found once the part
 * is read.
 *
 * Each cell XF (HELD.cellFormat), each custom format of an id not read before (HELD.numberFormat) and each pattern
 * (patternBytes) is charged to maxHeldBytes before it is stored: LIMIT_EXCEEDED past it. When the part fails with any
 * other error, what it charged is given back, as its caller skips it.
 *
 * The Fmts and CellXFs blocks follow the rules of RecordBlock, each on its own; errors name `part`. Rejects with the
 * errors of readBinPart too (CORRUPT 'Part not found' when the part is missing).
 */
export async function readStyles(pkg: OpcPackage, part: string): Promise<XlsbStyles> {
  const fmts = new RecordBlock(BRT.BEGIN_FMTS, BRT.END_FMTS, part)
  const xfs = new RecordBlock(BRT.BEGIN_CELL_XFS, BRT.END_CELL_XFS, part)
  /** The format of each id: the custom formats, then the built-in ones classified once. */
  const byId = new Map<number, NumFmt>()
  /** The patterns the custom formats of this part may still be given. */
  const patterns = patternBudget()
  /** The format id of each cell XF, in order. */
  const ids: number[] = []
  const held = pkg.ctx.held
  // What this part charged to maxHeldBytes: given back when the part is skipped.
  let charged = 0
  const charge = (bytes: number): void => {
    held.charge(part, bytes)
    charged += bytes
  }
  // A BrtFmt inside the Fmts block, in the main stream or inside an AC block.
  const format = (type: number, data: RecordData): void => {
    if (type !== BRT.FMT || !fmts.open) return
    const id = data.u16(0)
    const before = byId.get(id)
    if (before === undefined) charge(HELD.numberFormat)
    // The pattern of the format this one replaces is dropped: it is given back.
    else if (before.pattern !== undefined) patterns.left++
    // The code goes through lf as a cell's text does: a pattern writes its fixed text into the output.
    const fmt = classifyNumFmt(id, lf(data.wideString(2).text), patterns)
    if (fmt.pattern !== undefined) charge(patternBytes(fmt.pattern))
    byId.set(id, fmt)
  }
  try {
    await readBinPart(
      pkg,
      part,
      (type, data) => {
        if (fmts.step(type) || xfs.step(type)) return true
        if (type === BRT.XF && xfs.open) {
          charge(HELD.cellFormat)
          ids.push(data.u16(2))
        } else format(type, data)
        return true
      },
      true,
      (type, data) => {
        format(type, data)
        return true
      },
    )
    fmts.finish()
    xfs.finish()
  } catch (err) {
    if (!(err instanceof DocError && err.code === 'LIMIT_EXCEEDED')) held.release(charged)
    throw err
  }
  const formats = ids.map((id) => {
    let fmt = byId.get(id)
    if (fmt === undefined) {
      fmt = classifyNumFmt(id, undefined)
      byId.set(id, fmt)
    }
    return fmt
  })
  return { fmtOf: (xf) => formats[xf] ?? GENERAL }
}
