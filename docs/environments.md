# Runtimes

[Back to the README](../README.md)

## Supported environments

| Environment                                                                 | Status                                                                                                                                                                                                                                                                                                           |
| --------------------------------------------------------------------------- | ---------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------- |
| Node.js 22.12, 24, 26 and the current Node.js                               | Tested in CI: the test suite on all four. On 22.12 and 24 the built package reads the real-file fixtures and a corpus of real files, and the packed package is imported (ESM), required (CommonJS) and its command-line tool run.                                                                                |
| Bun, Deno 2                                                                 | Tested in CI: the packed package, imported as an ES module, and the built ES module on the real-file fixtures.                                                                                                                                                                                                   |
| CommonJS with Jest                                                          | Tested in CI: a CommonJS project with Jest uses the packed package.                                                                                                                                                                                                                                              |
| TypeScript 5.9                                                              | Tested in CI: the published types with the DOM lib, with `@types/node` only and with `@cloudflare/workers-types`; `moduleResolution` node10, node16 and bundler.                                                                                                                                                 |
| Chromium                                                                    | Tested in CI: the built ES module in headless Chrome reads the real-file fixtures from a `Uint8Array`, a `Blob` and a `ReadableStream`.                                                                                                                                                                          |
| Cloudflare Workers (workerd)                                                | Tested in CI: the built ES module in workerd reads the real-file fixtures, and an `AbortSignal.timeout` of 10 ms stops a long DOCX, XLSX, PPTX and XLSB file in the middle of the parse, also with `performance.now()` held still as on Workers. The platform's memory and CPU limits are not part of that test. |
| Firefox 113+, Safari 16.4+                                                  | Not tested.                                                                                                                                                                                                                                                                                                      |
| Runtimes without `DecompressionStream('deflate-raw')`, such as React Native | Through the [`inflateRaw`](#runtimes-without-decompressionstream-inflateraw) option.                                                                                                                                                                                                                             |
| `js-officeparser/libreoffice`                                               | Node.js 22.12+ on Linux (tested in CI with LibreOffice); macOS and Windows not tested in CI.                                                                                                                                                                                                                     |

## In a browser without a bundler

`dist/js-officeparser.min.js` is the root entry point as one minified ES module, with nothing to load beside it:

```html
<script type="module">
  import { extract } from 'https://cdn.jsdelivr.net/npm/js-officeparser@2/dist/js-officeparser.min.js'

  document.querySelector('input[type=file]').addEventListener('change', async (event) => {
    const result = await extract(event.target.files[0])
    console.log(result.status, result.text)
  })
</script>
```

With a bundler, import `js-officeparser` as usual: the bundler minifies it and can drop what you do not use.

## Runtimes without DecompressionStream: `inflateRaw`

js-officeparser decompresses with the built-in `DecompressionStream('deflate-raw')`. A runtime without it, such as
React Native (Hermes), can pass its own raw DEFLATE decoder as `inflateRaw`. With [fflate](https://github.com/101arrowz/fflate):

```js
import { inflateSync } from 'fflate'
import { extract } from 'js-officeparser'

const result = await extract(bytes, {
  inflateRaw: (compressed, declaredSize) => inflateSync(compressed, { out: new Uint8Array(declaredSize + 1) }),
})
```

- The function receives `(compressed, declaredSize, maxBytes)` and must not decompress much more than `maxBytes`
  bytes.
- js-officeparser calls it only when the part's declared size is within the limits:
  `declaredSize ≤ maxBytes`, where `maxBytes` is the smaller of `maxEntryBytes` and what is left of `maxTotalBytes`.
  The buffer allocated above therefore stays within your limits plus one byte, and fflate never writes past its end.
- A part may be decompressed more than once, and each time the function gets the same arguments.
- A result whose length differs from `declaredSize`, or is longer than `maxBytes`, makes the part corrupt. This is
  why the buffer has one spare byte: fflate stops without an error when its buffer is full, so with a buffer of
  exactly `declaredSize` bytes a part that holds more data than its header declares would come back cut to the
  declared size and be read as sound.
- An error thrown by the function gives an `INTERNAL` result, with the error as its `cause`.
- When the option is given, it is used for every compressed part, even where `DecompressionStream` exists.
- A call cannot be interrupted. With a `signal`, js-officeparser checks it right before and right after each call, so
  a timeout can take effect up to one call late: the time your function takes to decompress the largest part.
- `detectFormat` takes `inflateRaw` too. Without it, in a runtime without `DecompressionStream('deflate-raw')`, it
  rejects with the message of the `UNSUPPORTED_RUNTIME` error when it has to read a compressed part.

**Memory:** `DecompressionStream` decodes a part chunk by chunk, but `inflateRaw` decompresses each part into memory
all at once. Peak memory then grows by the size of the largest part read. Keep `maxEntryBytes` and `maxTotalBytes` at
values your runtime can hold.
