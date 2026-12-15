# PDF files

[Back to the README](../README.md)

js-officeparser does not read PDF files: `extract` gives `UNSUPPORTED_FORMAT` with `format: 'pdf'`. `detectFormat`
names a PDF from its content, so an application can send PDF files to a PDF engine and every other file to
js-officeparser:

```js
import { detectFormat, extract } from 'js-officeparser'

/** `pdfText`: your PDF engine, as a function from the bytes of a PDF file to its text. */
export async function textOf(bytes, pdfText) {
  if ((await detectFormat(bytes)) === 'pdf') return pdfText(bytes)
  const result = await extract(bytes)
  if (result.status === 'error') throw new Error(`${result.error.code}: ${result.error.message}`)
  return result.text
}
```

- The PDF engine is your choice and your dependency; js-officeparser neither bundles nor loads one.
- A scanned PDF holds pictures of pages and no text: a PDF engine returns little or nothing for it. Reading such a file
  takes OCR, which is a separate step.
- The limits, the error codes and the `partial` status described in [Limits and untrusted input](limits.md) and
  [Errors](errors.md) apply to the files js-officeparser reads, not to what the PDF engine does.
