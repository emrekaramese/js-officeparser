# Converters

[Back to the README](../README.md)

Legacy and OpenDocument files can be read through a converter that turns them into OOXML. A converter is a function
that receives the file and returns the converted file, or `null` when it cannot convert it. This example uses a fake
converter that returns a PPTX the application already has:

```js
import { readFile } from 'node:fs/promises'
import { extract } from 'js-officeparser'

// A fake converter for illustration: a real one would convert `bytes` from `from` to `to`.
const result = await extract(await readFile('slides.odp'), {
  convert: async ({ bytes, from, to, maxBytes, signal }) => (from === 'odp' ? readFile('converted.pptx') : null),
})
if (result.conversion) console.log(`read as ${result.conversion.to}, converted from ${result.conversion.from}`)
```

- **When it is called.** The detected format must be convertible (`doc`, `rtf`, `odt`, `xls`, `xlsb`, `ods`, `ppt` or
  `odp`), and the entry point must read its target: doc/rtf/odt → docx, xls/xlsb/ods → xlsx, ppt/odp → pptx. Every
  convertible format can be read this way: DOC, RTF, ODT, XLS, XLSB, ODS, PPT and ODP files. A file the entry point
  reads natively (XLSB at the root) is read natively instead: the converter is called for it only after native reading
  failed as corrupt, or first with `convertFirst: true`.
- **At most once per call.** It is never called for encrypted files, PDF, plain ZIP, unknown CFB files or unknown
  files.
- **What it returns.** For a file without a native reader, `null` gives `UNSUPPORTED_FORMAT`, and a thrown error or a
  file that is not the target format gives `CONVERSION_FAILED`. For a file the entry point reads natively, any of these
  leaves the file to the native reader (or leaves the native error as the result). A `CONVERSION_SKIPPED` warning says
  that the converter gave no file: after a `null`, and after any of these for a file the entry point reads natively.
- **The converted file is untrusted input.** It is detected again and read under the same limits. It must not be
  larger than `maxBytes` (equal to `limits.maxInputBytes`).
- **`result.conversion`.** It holds `{ from, to }` when the result was read from the converted file, and on a failed
  result whose error is the converter's (`CONVERSION_FAILED`) or came from the converted file.
- **Cancellation.** The `signal` passed to `extract` is passed on to the converter. If it aborts, `extract` rejects with
  `signal.reason` at once, even when the converter ignores the signal; the converter also receives `native`, which is
  `true` only with `convertFirst`, for a file the entry point reads natively.
- **The input bytes.** `file.bytes` may be a view of the buffer you passed to `extract`; the converter must not transfer
  or modify it. With `convertFirst` the converter gets a copy.

Without `convert`, these files give `UNSUPPORTED_FORMAT` with a message such as: "This is a legacy or OpenDocument file
(PPT). Pass options.convert to read it, for example with the LibreOffice converter from js-officeparser/libreoffice."

The official converter, `js-officeparser/libreoffice`, is described in [LibreOffice converter](libreoffice.md).

**A converter that calls a remote service sends the whole document to that service.** Whether the files of your users
may leave your system is your decision; make it deliberately.
