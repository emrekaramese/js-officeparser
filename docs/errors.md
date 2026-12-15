# Errors

[Back to the README](../README.md)

`extract` rejects only in three cases:

- a `TypeError` for a wrong input or option (a detached buffer included), or a `RangeError` for a negative or `NaN`
  limit;
- your own read error, when reading the input fails (a stream or Blob that errors);
- `signal.reason`, when the signal is aborted.

Every document problem resolves to a result with `status: 'error'` and an `error.code`:

| `error.code`          | Meaning                                                                                                                                                                                                                                                                                         |
| --------------------- | ----------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------- |
| `UNSUPPORTED_FORMAT`  | Not a format this entry point reads. `format` names what was found, such as `'pdf'`, `'odp'` without a converter, `'pptx'` at `js-officeparser/xlsx`, `'xlsb'` at a subpath entry point without a converter (the message says that the `js-officeparser` entry point reads it), or `'unknown'`. |
| `CORRUPT`             | A broken ZIP archive, malformed XML or a missing main part.                                                                                                                                                                                                                                     |
| `ENCRYPTED`           | The document is password-protected.                                                                                                                                                                                                                                                             |
| `LIMIT_EXCEEDED`      | A security limit was exceeded, or an output limit with `onOutputLimit: 'error'`. `error.limit` names it.                                                                                                                                                                                        |
| `CONVERSION_FAILED`   | The convert hook threw, or returned a file of the wrong format or a detached buffer, for a file this entry point does not read natively.                                                                                                                                                        |
| `UNSUPPORTED_RUNTIME` | The runtime lacks something the file needs: `DecompressionStream('deflate-raw')` for a compressed file when no [`inflateRaw`](environments.md#runtimes-without-decompressionstream-inflateraw) is given, or a UTF-16 `TextDecoder` for an XLSB file or a part written in UTF-16.                |
| `INTERNAL`            | A bug in js-officeparser, or an error thrown by your `inflateRaw`. Please report bugs.                                                                                                                                                                                                          |

- The underlying error of `INTERNAL` and `CONVERSION_FAILED` is in `error.cause`. That property is non-enumerable, so
  it stays out of JSON and logs.
- A failed result still has `text: ''` and `blocks: []`, so reading them needs no check.
- New codes may be added in minor releases.

`extractText` rejects with an `ExtractError`, which has the same `code`, `format`, `part` and `limit`. **Check its
`code` rather than using `instanceof ExtractError`.** An application can load the package more than once, for example
its ES module and its CommonJS build, or two installed versions. Each copy has its own `ExtractError` class, so
`instanceof` can be false for a genuine `ExtractError`.

```js
import { extractText } from 'js-officeparser'

try {
  console.log(await extractText(bytes))
} catch (err) {
  switch (err?.code) {
    case 'ENCRYPTED':
      console.error('This file is password-protected.')
      break
    case 'UNSUPPORTED_FORMAT':
      console.error(`Cannot read this file (${err.format}).`)
      break
    default:
      throw err
  }
}
```
