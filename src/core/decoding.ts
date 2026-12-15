import { partKey } from '../opc/part-name'
import { detach } from './strings'

/** What the XML decoder of one part could not decode (see DecodeProblem). */
export interface DecodeNote {
  readonly part: string
  readonly encoding: string | undefined
  readonly replaced: number
}

/** The most parts a log names, and the most parts of an embedded document a log under it takes. */
const MAX_PARTS = 1000

interface Outer {
  readonly log: DecodeLog
  readonly part: string
  readonly key: string
}

interface Note {
  readonly part: string
  encoding: string | undefined
  replaced: number
}

/** What the XML decoders of one extraction could not decode, part by part, in the order the parts were first read. */
export class DecodeLog {
  /** For an embedded document: the log of the extraction, and the part (and its partKey) this log reports as. */
  readonly #outer: Outer | undefined
  /** The parts reported to this log, by partKey: a part read again is not counted twice. */
  readonly #seen = new Set<string>()
  readonly #notes: Note[] = []
  /** The note of each part, by partKey (the log of the extraction only). */
  readonly #byPart = new Map<string, Note>()

  constructor(outer?: Outer) {
    this.#outer = outer
  }

  /** Keeps the first report of each part (partKey); a part read again is not counted twice. At most 1,000 parts. */
  report(part: string, encoding: string | undefined, replaced: number): void {
    const key = partKey(part)
    if (this.#seen.has(key) || this.#seen.size >= MAX_PARTS) return
    this.#seen.add(key)
    if (this.#outer === undefined) this.#add(key, part, encoding, replaced)
    else this.#outer.log.#add(this.#outer.key, this.#outer.part, encoding, replaced)
  }

  /**
   * A log for an embedded document: whatever part it is told of, it reports as `part` here; the counts add up and the
   * first encoding that is not undefined is kept. A log under such a log reports as the same `part`.
   */
  under(part: string): DecodeLog {
    return new DecodeLog(this.#outer ?? { log: this, part: detach(part), key: partKey(part) })
  }

  get notes(): readonly DecodeNote[] {
    return this.#notes
  }

  /** Adds `replaced` and `encoding` to the note of `part` (key `key`), made when there is none and room for one. */
  #add(key: string, part: string, encoding: string | undefined, replaced: number): void {
    const known = this.#byPart.get(key)
    if (known !== undefined) {
      known.replaced += replaced
      if (known.encoding === undefined && encoding !== undefined) known.encoding = detach(encoding)
      return
    }
    if (this.#notes.length >= MAX_PARTS) return
    const note: Note = { part: detach(part), encoding: encoding === undefined ? undefined : detach(encoding), replaced }
    this.#byPart.set(key, note)
    this.#notes.push(note)
  }
}
