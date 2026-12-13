import { fileURLToPath } from 'node:url'

/** The fake soffice program (added in a later task) that the process tests run instead of LibreOffice. */
export const FAKE_SOFFICE: string = fileURLToPath(new URL('./fake-soffice.mjs', import.meta.url))
