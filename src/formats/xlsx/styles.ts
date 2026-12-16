import { HELD, type HeldBudget } from '../../core/budget'
import { NS } from '../../xml/namespaces'
import { unexpectedRoot, type XmlAttrs, type XmlHandler, type XmlName } from '../../xml/parse'
import { classifyNumFmt, type NumFmt, patternBudget, patternBytes } from '../sheet/numfmt'

/** The largest xsd:unsignedInt, the type of a format id (ECMA-376 ST_NumFmtId). */
const MAX_UNSIGNED_INT = 4_294_967_295

/**
 * A format id: an xsd:unsignedInt (decimal digits after an optional '+', surrounding white space ignored, at most
 * 4,294,967,295); undefined when absent or not one.
 */
function formatId(value: string | undefined): number | undefined {
  if (value === undefined) return undefined
  const s = value.trim()
  let i = s.startsWith('+') ? 1 : 0
  if (i === s.length) return undefined
  let id = 0
  for (; i < s.length; i++) {
    const c = s.charCodeAt(i)
    if (c < 0x30 || c > 0x39) return undefined
    id = id * 10 + (c - 0x30)
    if (id > MAX_UNSIGNED_INT) return undefined
  }
  return id
}

/** The section of the styles part whose children are read. */
const NONE = 0
const NUM_FMTS = 1 // x:numFmts
const CELL_XFS = 2 // x:cellXfs
type Section = typeof NONE | typeof NUM_FMTS | typeof CELL_XFS

/**
 * Reads the number formats of the cell styles of a styles part (`x:styleSheet`, XLSX-04…06): the format id of each
 * `x:styleSheet/x:cellXfs/x:xf`, in order (0 when it has none or it is not a format id; `applyNumberFormat` is
 * ignored, as Excel reads the id), and the custom formats `x:styleSheet/x:numFmts/x:numFmt`. Formats elsewhere (those
 * of `x:dxfs`) and the `x:xf` of `x:cellStyleXfs` are not read.
 *
 * A custom format is classified as it is read and its code is not kept: what is held for each id is a shared NumFmt
 * constant or, for a number whose code has a pattern (at most MAX_PATTERNS for the part, each text in it at most
 * MAX_AFFIX characters), that pattern; a long format code costs nothing once read. Of numFmts with the same id the
 * last counts; one whose id is not a format id, or that has no `formatCode`, is dropped. Each cell XF
 * (HELD.cellFormat), each custom format of an id not read before (HELD.numberFormat) and each pattern (patternBytes) is
 * charged to `held` before it is stored; `heldBytes` is what the reader charged, for its caller to give back when the part is skipped. A state
 * machine over the element depth.
 */
export class StylesReader implements XmlHandler {
  readonly #part: string
  readonly #held: HeldBudget
  #heldBytes = 0
  /** The format of each id read: the custom formats, then those formats() classified once. */
  readonly #byId = new Map<number, NumFmt>()
  /** The patterns the custom formats of this part may still be given. */
  readonly #patterns = patternBudget()
  /** The format id of each `x:cellXfs/x:xf`, in order. */
  readonly #ids: number[] = []
  #depth = 0
  #section: Section = NONE

  constructor(part: string, held: HeldBudget) {
    this.#part = part
    this.#held = held
  }

  /** What this reader charged to maxHeldBytes. */
  get heldBytes(): number {
    return this.#heldBytes
  }

  #charge(bytes: number): void {
    this.#held.charge(this.#part, bytes)
    this.#heldBytes += bytes
  }

  start(name: XmlName, attrs: XmlAttrs): void {
    const depth = ++this.#depth
    if (depth === 1) {
      if (name.ns !== NS.x || name.local !== 'styleSheet') throw unexpectedRoot(name, this.#part)
      return
    }
    if (name.ns !== NS.x) return
    if (depth === 2) {
      this.#section = name.local === 'numFmts' ? NUM_FMTS : name.local === 'cellXfs' ? CELL_XFS : NONE
    } else if (depth === 3) {
      if (this.#section === CELL_XFS && name.local === 'xf') {
        this.#charge(HELD.cellFormat)
        this.#ids.push(formatId(attrs.get('numFmtId')) ?? 0)
      } else if (this.#section === NUM_FMTS && name.local === 'numFmt') {
        const id = formatId(attrs.get('numFmtId'))
        const code = attrs.get('formatCode')
        if (id !== undefined && code !== undefined) {
          const before = this.#byId.get(id)
          if (before === undefined) this.#charge(HELD.numberFormat)
          // The pattern of the format this one replaces is dropped: it is given back.
          else if (before.pattern !== undefined) this.#patterns.left++
          const fmt = classifyNumFmt(id, code, this.#patterns)
          if (fmt.pattern !== undefined) this.#charge(patternBytes(fmt.pattern))
          this.#byId.set(id, fmt)
        }
      }
    }
  }

  end(): void {
    if (this.#depth-- === 2) this.#section = NONE
  }

  text(): void {}

  /** The number format of each cell style (`x:cellXfs/x:xf`), by its index; each id is classified once. */
  formats(): NumFmt[] {
    return this.#ids.map((id) => {
      let fmt = this.#byId.get(id)
      if (fmt === undefined) {
        fmt = classifyNumFmt(id, undefined)
        this.#byId.set(id, fmt)
      }
      return fmt
    })
  }
}
