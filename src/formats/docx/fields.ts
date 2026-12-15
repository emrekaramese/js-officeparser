import { DocError } from '../../api/errors'
import { detach } from '../../core/strings'
import { symbolChar } from './sym'

/** How much of a field's instruction its type is read from: its first word. */
const TYPE_LENGTH = 64
/** How much of a field's instruction is kept: its type, and the text a SYMBOL or MACROBUTTON field shows. */
const INSTRUCTION_LENGTH = 255
/** A SYMBOL field (ECMA-376 Part 1 §17.16.5.61): its character code, hexadecimal with `0x`, else decimal. */
const SYMBOL_CODE = /^\s*SYMBOL\s+(0[xX][0-9A-Fa-f]+|[0-9]+)/i
/** The `\f` switch of a SYMBOL field: its font, quoted or one word. */
const SYMBOL_FONT = /\\f\s*(?:"([^"]*)"|([^\s\\]+))/i
/** A MACROBUTTON field (§17.16.5.34): the text it shows, after the name of its macro, trimmed. */
const MACROBUTTON_TEXT = /^\s*MACROBUTTON\s+\S+\s+(\S[\s\S]*?)\s*$/i

/** The first word of an instruction: its first run of characters other than white space. */
const FIRST_WORD = /^\s*(\S+)/

/** An open field. */
interface Field {
  /** The first INSTRUCTION_LENGTH characters of its instruction. */
  instruction: string
  /** Whether it is in its result (after its separate), else in its instruction. */
  result: boolean
  /** Whether it hides the text (see FieldStack.visible): in its instruction, or a form field. */
  hides: boolean
  /** The state checkBox gave it. */
  checked: boolean
  /** The entry dropDown gave it. */
  entry: string
  /** The characters of text hidden while it was the outermost open field that hides the text (see FieldStack.hide). */
  hidden: number
}

/** The text that stands for a checkbox (DOCX-26): `☒` checked, `☐` not. */
export function checkBoxText(checked: boolean): string {
  return checked ? '☒' : '☐'
}

/**
 * The type of a field whose instruction is `instruction`: the first word of its first TYPE_LENGTH characters in upper
 * case, '' when they have none.
 */
function typeOf(instruction: string): string {
  return FIRST_WORD.exec(instruction.slice(0, TYPE_LENGTH))?.[1]?.toUpperCase() ?? ''
}

/**
 * The character a SYMBOL field whose instruction is `instruction` shows: its code in the font of its `\f` switch
 * (symbolChar), '' when it has no code. The other switches are not read: the code is that of a symbol font, else a
 * Unicode code point.
 */
function symbolFieldText(instruction: string): string {
  const code = SYMBOL_CODE.exec(instruction)?.[1]
  if (code === undefined) return ''
  const value = /^0x/i.test(code) ? Number.parseInt(code.slice(2), 16) : Number.parseInt(code, 10)
  const font = SYMBOL_FONT.exec(instruction)
  return symbolChar(font?.[1] ?? font?.[2], value.toString(16))
}

/** Whether a field of type `type` is a form field whose value stands for its result (DOCX-26). */
function isFormValue(type: string): boolean {
  return type === 'FORMCHECKBOX' || type === 'FORMDROPDOWN'
}

/**
 * The open complex fields of a story (`w:fldChar` begin / separate / end; DOCX-03, DOCX-26), innermost last. Only
 * the result of a field is text, and only when every field around it is in its result too: an instruction, and the
 * cached values of the fields nested in it, never are (D6). A form field gives its value at its end instead of its
 * result: a checkbox `☒`/`☐`, a dropdown its selected entry.
 *
 * A SYMBOL field that has no result gives its character at its end, a MACROBUTTON field its display text (the
 * instruction after the macro name).
 *
 * A field's type is the first word of the first 64 characters of its instruction (white space of any kind around it),
 * in any case. What is held is bounded: at most `maxDepth` fields, each with the first 255 characters of its
 * instruction and the entry it was given (StoryReader gives one bounded by the output limit). A step costs at most
 * those 255 characters; dropDown one copy of its entry. The fields of a text box are a FieldStack of their own
 * (StoryReader): the fields open around the box (`outside`) count towards `maxDepth` too, so all the stacks open at
 * once hold at most `maxDepth` fields.
 *
 * A field that never ends hides the text after it (DOCX-7): the text met while fields hide it (hide) is counted for the
 * outermost open field that hides it, and forgotten with that field when it ends; a field nested in an instruction is
 * hidden legitimately. What the fields still open and still hiding have counted is `lost`.
 */
export class FieldStack {
  readonly #maxDepth: number
  readonly #part: string
  readonly #fields: Field[] = []
  /** The number of fields open in the stacks around this one, which stay open while it is used. */
  readonly #outside: number
  /** The number of open fields that hide the text (Field.hides). */
  #hiding = 0
  /** The index of the outermost open field that hides the text; -1 when none does. */
  #outer = -1

  /**
   * `maxDepth`: limits.maxXmlDepth, the most fields open at once; `part`: the story part, for that error; `outside`:
   * the fields open in the stacks around this one (see the class).
   */
  constructor(maxDepth: number, part: string, outside = 0) {
    this.#maxDepth = maxDepth
    this.#part = part
    this.#outside = outside
  }

  /**
   * The characters of text that the open fields that still hide it have hidden (see hide): what a field that never ends
   * has hidden once its story or text box ends.
   */
  get lost(): number {
    let lost = 0
    for (const field of this.#fields) if (field.hides) lost += field.hidden
    return lost
  }

  /** The number of fields open at once in this stack and those around it. */
  get open(): number {
    return this.#outside + this.#fields.length
  }

  /**
   * Whether text is visible: every open field is in its result, and none is a FORMCHECKBOX or FORMDROPDOWN (whose
   * result is their value's cached display). True when no field is open.
   */
  get visible(): boolean {
    return this.#hiding === 0
  }

  /**
   * Opens a field, in its instruction. More than `maxDepth` open fields (this stack's and those around it) throw
   * DocError LIMIT_EXCEEDED (`maxXmlDepth`).
   */
  begin(): void {
    if (this.open >= this.#maxDepth)
      throw new DocError('LIMIT_EXCEEDED', `Fields are nested deeper than maxXmlDepth (${this.#maxDepth})`, {
        limit: 'maxXmlDepth',
        part: this.#part,
      })
    if (this.#hiding === 0) this.#outer = this.#fields.length
    this.#fields.push({ instruction: '', result: false, hides: true, checked: false, entry: '', hidden: 0 })
    this.#hiding++
  }

  /**
   * Counts `n` characters of text met while the fields hide it, for the outermost open field that hides it; nothing
   * when none does.
   */
  hide(n: number): void {
    const field = this.#fields[this.#outer]
    if (field !== undefined) field.hidden += n
  }

  /** Adds `text` to the instruction of the innermost open field, up to its first 255 characters; none: nothing. */
  instruction(text: string): void {
    const field = this.#fields.at(-1)
    if (field === undefined || field.instruction.length >= INSTRUCTION_LENGTH) return
    field.instruction = detach(field.instruction + text.slice(0, INSTRUCTION_LENGTH - field.instruction.length))
    this.#update(field)
  }

  /** Puts the innermost open field in its result; none: nothing. */
  separate(): void {
    const field = this.#fields.at(-1)
    if (field === undefined || field.result) return
    field.result = true
    this.#update(field)
  }

  /**
   * Closes the innermost open field and returns the text that stands for it: a FORMCHECKBOX `☒` or `☐` by the state
   * checkBox gave it (unchecked without one), a FORMDROPDOWN the entry dropDown gave it ('' without one); a field that
   * never came to its result, a SYMBOL its character and a MACROBUTTON its display text (the instruction after the
   * macro name, trimmed; '' without one); any other field ''. Without an open field it does nothing and returns ''.
   */
  end(): string {
    const field = this.#fields.pop()
    if (field === undefined) return ''
    if (field.hides && --this.#hiding === 0) this.#outer = -1
    const type = typeOf(field.instruction)
    if (type === 'FORMCHECKBOX') return checkBoxText(field.checked)
    if (type === 'FORMDROPDOWN') return field.entry
    if (field.result) return ''
    if (type === 'SYMBOL') return symbolFieldText(field.instruction)
    if (type === 'MACROBUTTON') return MACROBUTTON_TEXT.exec(field.instruction)?.[1] ?? ''
    return ''
  }

  /** Gives the innermost open field the state of its checkbox (the last call counts); none: nothing. */
  checkBox(checked: boolean): void {
    const field = this.#fields.at(-1)
    if (field !== undefined) field.checked = checked
  }

  /** Gives the innermost open field the selected entry of its dropdown (the last call counts); none: nothing. */
  dropDown(entry: string): void {
    const field = this.#fields.at(-1)
    if (field !== undefined) field.entry = detach(entry)
  }

  /** Closes every open field (the end of a story). */
  reset(): void {
    this.#fields.length = 0
    this.#hiding = 0
    this.#outer = -1
  }

  /** Recounts `field`, the innermost open field, after its instruction or its phase changed. */
  #update(field: Field): void {
    const hides = !field.result || isFormValue(typeOf(field.instruction))
    if (hides === field.hides) return
    field.hides = hides
    if (hides) {
      if (this.#hiding++ === 0) this.#outer = this.#fields.length - 1
    } else if (--this.#hiding === 0) this.#outer = -1
  }
}
