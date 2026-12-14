import type { OpcPackage } from '../../opc/package'
import { classifyNumFmt, GENERAL, type NumFmt } from '../sheet/numfmt'
import { BRT, RecordBlock, readBinPart } from './records'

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
 * `fmtOf(xf)` is classifyNumFmt of the XF's format id and the code of that id: the built-in table wins over a code, of
 * two codes for one id the last counts, and an `xf` past the CellXFs is General. As in StylesReader, a custom format
 * is classified as it is read and its code is not kept, and each XF's format is found once the part is read.
 *
 * The Fmts and CellXFs blocks follow the rules of RecordBlock, each on its own; errors name `part`. Rejects with the
 * errors of readBinPart too (CORRUPT 'Part not found' when the part is missing).
 */
export async function readStyles(pkg: OpcPackage, part: string): Promise<XlsbStyles> {
  const fmts = new RecordBlock(BRT.BEGIN_FMTS, BRT.END_FMTS, part)
  const xfs = new RecordBlock(BRT.BEGIN_CELL_XFS, BRT.END_CELL_XFS, part)
  /** The format of each id: the custom formats, then the built-in ones classified once. */
  const byId = new Map<number, NumFmt>()
  /** The format id of each cell XF, in order. */
  const ids: number[] = []
  await readBinPart(pkg, part, (type, data) => {
    if (fmts.step(type) || xfs.step(type)) return true
    if (type === BRT.FMT && fmts.open) {
      const id = data.u16(0)
      byId.set(id, classifyNumFmt(id, data.wideString(2).text))
    } else if (type === BRT.XF && xfs.open) ids.push(data.u16(2))
    return true
  })
  fmts.finish()
  xfs.finish()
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
