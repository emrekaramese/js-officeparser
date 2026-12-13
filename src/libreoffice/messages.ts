/** The converter's error messages, one place so the tests and the README can pin them. */

export const notFound = 'LibreOffice was not found. Install it, pass options.path or set JS_OFFICEPARSER_SOFFICE.'
export const noOutput = 'LibreOffice produced no output file.'
export const notRegular = 'The converted file is not a regular file.'

export const startFailed = (path: string): string => `LibreOffice could not be started (${path}).`
export const queueFull = (maxQueue: number): string => `The LibreOffice queue is full (maxQueue ${maxQueue}).`
export const exited = (code: number): string => `LibreOffice exited with code ${code}.`
export const stopped = (signal: NodeJS.Signals): string => `LibreOffice was stopped by ${signal}.`
export const timedOut = (timeoutMs: number): string =>
  `LibreOffice did not finish within ${timeoutMs} ms; the process tree was killed.`
export const tooLarge = (maxBytes: number): string => `The converted file is larger than maxBytes (${maxBytes} bytes).`
