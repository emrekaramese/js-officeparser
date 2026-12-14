// Error codes of spreadsheet cells (BIFF8 and BIFF12), shared by the XLSB and XLS readers.

const ERROR_TEXTS: ReadonlyMap<number, string> = new Map([
  [0x00, '#NULL!'],
  [0x07, '#DIV/0!'],
  [0x0f, '#VALUE!'],
  [0x17, '#REF!'],
  [0x1d, '#NAME?'],
  [0x24, '#NUM!'],
  [0x2a, '#N/A'],
  [0x2b, '#GETTING_DATA'],
])

/**
 * The text of a BIFF8/BIFF12 error code: 0x00 '#NULL!', 0x07 '#DIV/0!', 0x0F '#VALUE!', 0x17 '#REF!',
 * 0x1D '#NAME?', 0x24 '#NUM!', 0x2A '#N/A', 0x2B '#GETTING_DATA'; any other code gives '#N/A'.
 */
export function errorText(code: number): string {
  return ERROR_TEXTS.get(code) ?? '#N/A'
}
