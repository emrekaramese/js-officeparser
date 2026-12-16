# Limits and untrusted input

[Back to the README](../README.md)

Every extraction runs under limits: six security limits (input size, ZIP entries, decompressed bytes per part and in
total, XML depth, memory held while reading) and four output limits (characters, blocks, table cells, table rows). Any
of them can be changed: pass the ones to change in `options.limits`, and the rest keep their defaults. `Infinity` turns
a limit off.

| Limit                                                                                                                                                                                      | Kind     | `DEFAULT_LIMITS` | `EDGE_LIMITS` |
| ------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------ | -------- | ---------------- | ------------- |
| `maxInputBytes`: the size of the input                                                                                                                                                     | security | 100 MiB          | 16 MiB        |
| `maxEntries`: entries in the ZIP archive, and in the Word documents embedded in a DOCX file                                                                                                | security | 10 000           | 10 000        |
| `maxEntryBytes`: the decompressed size of one part                                                                                                                                         | security | 128 MiB          | 16 MiB        |
| `maxTotalBytes`: the decompressed size of all parts read                                                                                                                                   | security | 256 MiB          | 64 MiB        |
| `maxXmlDepth`: XML nesting depth; in a DOCX file also style chains, numbering style links and field nesting                                                                                | security | 512              | 512           |
| `maxHeldBytes`: what the reader holds in memory besides the output while it reads, as it estimates it: shared strings, cell formats, Word styles and numbering, SmartArt data, one XML tag | security | 64 MiB           | 8 MiB         |
| `maxOutputChars`: characters of `text`, and the characters table cells have in `rows` but not in `text`                                                                                    | output   | 20 000 000       | 2 000 000     |
| `maxBlocks`: blocks                                                                                                                                                                        | output   | 1 000 000        | 100 000       |
| `maxCells`: table cells in the output (rows × columns of each table as it is output, empty cells included)                                                                                 | output   | 5 000 000        | 500 000       |
| `maxRows`: table rows in the output, all tables together                                                                                                                                   | output   | 2 000 000        | 200 000       |

- **Security limits.** Going over one fails the extraction with `LIMIT_EXCEEDED`, and `error.limit` names the limit. A
  PPTX file whose slide list has more than 1,024 entries or 65,536 characters of relationship ids, or an XLSX file whose
  sheet list has more than 1,024 sheets or 65,536 characters of sheet names and relationship ids, has its presentation
  or workbook part decompressed and parsed a second time but counted once.
- **Work and memory.** The time an extraction takes grows with the bytes it decompresses, which `maxTotalBytes` bounds;
  what it holds in memory is bounded by `maxHeldBytes` and by the output limits. The repository's adversarial inputs
  (`test/budget`) are measured for every release, on Node.js 24: none takes more than 140 ms for a decompressed MiB;
  with `DEFAULT_LIMITS` none holds more than 310 MiB of live memory and each finishes in a process with a 512 MB heap;
  with `EDGE_LIMITS` none holds more than 40 MiB and each finishes in a 128 MB heap.
- **Output limits.** Going over one truncates the output by default. The result keeps the blocks produced so far, with
  `status: 'partial'` and an `OUTPUT_TRUNCATED` warning. The cut is made between blocks, and inside a table between
  rows. With `onOutputLimit: 'error'`, an output limit fails with `LIMIT_EXCEEDED` too. A Word document embedded in a
  DOCX file (altChunk) is read ahead within these limits, and a cut made while it is read ahead names `maxOutputChars`,
  or `maxBlocks` for its blocks and its table cells alike. An XLSX or XLSB cell whose own text (an inline string or the
  text result of a formula) is longer than `maxOutputChars` + 1 characters fits no output: it is not kept, and its
  sheet's table stops before its row with an `OUTPUT_TRUNCATED` warning, which names `maxOutputChars` unless another
  limit cut the table first. A hidden cell that is left out (`include.hidden` off) cuts nothing.
- **Merged ranges.** An XLSX sheet's merged ranges are held until the sheet ends, 16 bytes each, at most `maxCells` +
  16,384 of them (in a list that grows by doubling), so a sheet with millions of merged ranges holds up to about 134 MB
  at the default limits (briefly up to about 200 MB while the list grows), even when it has little text. A DOCX or PPTX
  table follows its vertical merges in the first `maxCells` + 1 columns of a row, and at least in the first 1,024; past
  them, a cell that a merge from above would cover is read as a cell of its own. A row that wide does not fit
  `maxCells`, so the output stops before its table, with a warning, unless it is a DOCX table flattened into text
  (inside a cell of a table or inside a text box): that table is written with the text of such a cell.
- **Metadata.** The output limits do not count `metadata`. Instead, each of its text properties keeps at most its
  first 65,536 characters, without a warning.

For files you trust, for example your own documents, every limit can be turned off:

```js
import { DEFAULT_LIMITS, extract } from 'js-officeparser'

const unlimited = Object.fromEntries(Object.keys(DEFAULT_LIMITS).map((key) => [key, Infinity]))
const result = await extract(file, { limits: unlimited })
```

What remains is the memory of the machine, the runtime's own limits (such as the longest string it allows) and a few
fixed checks no real document reaches: an XML element with more than 4,096 attributes, for example, makes its part
count as corrupt (Office writes a few dozen at most). In the same way, a relationship whose target is longer than
1,024 characters leads to a part that is not found, and the relationships of a part whose own name is longer than that
are not read (the part names Office writes have a few dozen characters).

For untrusted files, pass lower limits and a time limit:

```js
import { EDGE_LIMITS, extract } from 'js-officeparser'

const result = await extract(file, { limits: EDGE_LIMITS, signal: AbortSignal.timeout(5_000) })
```

- **Timeouts.** An aborted `signal` makes `extract` reject with `signal.reason` (a `TimeoutError` for
  `AbortSignal.timeout`). With or without a signal, the library gives the event loop a turn after every 50 ms of parsing
  and checks the signal then, so a timer can fire during a long extraction. Three steps cannot be interrupted and are
  bounded by the limits instead: reading one XML tag (`maxHeldBytes`), building one table of a DOCX or PPTX file
  (`maxCells`) and joining the final text (`maxOutputChars`). On the adversarial inputs the longest gap is 60 ms with
  `EDGE_LIMITS` and 120 ms with `DEFAULT_LIMITS`.
- **Cloudflare Workers.** `performance.now()` does not advance during CPU-only work there, so the library also gives the
  event loop a turn after every 1,024 steps of work while the clock stands still. An `AbortSignal.timeout` therefore
  fires in the middle of a parse there too (tested in CI in workerd with `performance.now()` held still); the platform's
  CPU time limit and the byte and output limits (`EDGE_LIMITS`) still bound the work.
- **Node.js servers.** The most robust setup runs each extraction in a worker thread with a memory cap and a deadline.
  The thread is terminated when the deadline passes, even in the middle of CPU-bound work.

<details>
<summary>Recipe: each extraction in a worker thread, with a memory cap and a deadline</summary>

```js
// extract-worker.mjs
import { parentPort, workerData } from 'node:worker_threads'
import { EDGE_LIMITS, extract } from 'js-officeparser'

parentPort.postMessage(await extract(workerData, { limits: EDGE_LIMITS }))
```

```js
// extract-in-worker.mjs
import { Worker } from 'node:worker_threads'

export function extractInWorker(bytes, timeoutMs = 10_000) {
  return new Promise((resolve, reject) => {
    const worker = new Worker(new URL('./extract-worker.mjs', import.meta.url), {
      workerData: bytes, // copied into the worker
      resourceLimits: { maxOldGenerationSizeMb: 256 },
    })
    const timer = setTimeout(() => {
      worker.terminate()
      reject(new Error(`extraction took longer than ${timeoutMs} ms`))
    }, timeoutMs)
    worker.once('message', (result) => {
      clearTimeout(timer)
      resolve(result)
    })
    worker.once('error', (err) => {
      clearTimeout(timer)
      reject(err)
    })
    worker.once('exit', (code) => {
      clearTimeout(timer)
      reject(new Error(`the extraction worker stopped with exit code ${code}`))
    })
  })
}
```

A promise settles only once: after a result or a timeout, the `reject` in the `exit` handler does nothing.

</details>

What the library does and does not do with a file:

- It never uses the network and never follows links to external files, templates or images.
- It never evaluates code and does not touch global objects.
- An XML part that contains `<!DOCTYPE` is treated as corrupt, so no entity is ever expanded.
- A ZIP file with data in front of its first entry (a polyglot) is rejected as corrupt.
- The CRC-32 of every part that is read is checked; a part that does not match it is corrupt.
- Bytes after the end of the ZIP archive are ignored. A name that two entries share is refused when a part is read
  by it.

**`detectFormat` is not a malware scanner.** It names a format from the file's content (never from its name) and reads
only enough of the file to do so:

```js
import { detectFormat } from 'js-officeparser'

const format = await detectFormat(bytes) // 'pptx', 'docx', 'xlsx', 'pdf', 'doc', 'odp', 'zip', 'unknown', …
```

A file that `detectFormat` calls `'pptx'` may still be broken, oversized or malicious. Use `extract`, with limits, to
read it. In a runtime without `DecompressionStream('deflate-raw')`, pass `inflateRaw` to `detectFormat` too. To report a
vulnerability, see [SECURITY.md](../SECURITY.md).
