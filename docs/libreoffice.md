# The LibreOffice converter

[Back to the README](../README.md)

`js-officeparser/libreoffice` runs LibreOffice as a child process and turns legacy and OpenDocument files into OOXML,
for the [`convert` hook](convert.md). Its types resolve under TypeScript's `node10`, `node16` (`nodenext`) and `bundler`
resolutions; the code runs in Node.js only (the `node` export condition). **LibreOffice must be installed on the machine
that runs your code, such as your server.** It is not available in browsers or edge runtimes; there, use a converter
that calls your own server, as described in [Converters](convert.md).

```js
import { readFile } from 'node:fs/promises'
import { extract } from 'js-officeparser'
import { libreOffice } from 'js-officeparser/libreoffice'

const convert = libreOffice() // finds LibreOffice at the first conversion
const result = await extract(await readFile('report.doc'), { convert })
```

Files that need LibreOffice:

| Files                                        | How                                                                                                    |
| -------------------------------------------- | ------------------------------------------------------------------------------------------------------ |
| Word: DOC, DOT, RTF, ODT                     | Through the hook.                                                                                      |
| Word: OTT                                    | With `convertWithLibreOffice`, as in [the two-step recipe](#reading-other-files-in-two-steps).         |
| Excel: XLS, XLT, ODS                         | Through the hook.                                                                                      |
| Excel: OTS                                   | In two steps.                                                                                          |
| PowerPoint: PPT, PPS, POT, ODP               | Through the hook.                                                                                      |
| PowerPoint: OTP                              | In two steps.                                                                                          |
| Word 6.0 and Word 95                         | Through the hook: the converter tries the Word 97, Word 95 and Word 6.0 import filters in turn.        |
| Excel 5.0/95 and earlier                     | Through the hook (the Excel 97, Excel 95 and Excel 5.0/95 filters are tried in turn), or in two steps. |
| Works, WordPerfect, Word 2.0, BIFF2 to BIFF4 | In two steps.                                                                                          |
| PowerPoint 95 and earlier                    | LibreOffice does not read them either.                                                                 |

`libreOffice(options)` checks its options at once and throws a `TypeError` or `RangeError` for a wrong one. All are
optional:

| Option        | Default                   | Meaning                                                                                                                                                 |
| ------------- | ------------------------- | ------------------------------------------------------------------------------------------------------------------------------------------------------- |
| `path`        | found at first conversion | The `soffice` to run; when given, no search is made.                                                                                                    |
| `timeoutMs`   | `120000`                  | The time one conversion may take, in milliseconds; after it the whole process tree is killed.                                                           |
| `concurrency` | `1`                       | How many conversions run at once.                                                                                                                       |
| `maxQueue`    | `16`                      | How many conversions may wait for a free slot; one more is rejected at once.                                                                            |
| `tempDir`     | `os.tmpdir()`             | The folder that holds the temporary folder of each conversion.                                                                                          |
| `mode`        | `'always'`                | `'always'` converts every file the hook is called with; `'fallback'` returns `null` when `file.native` is true, which happens only with `convertFirst`. |

## Speed and concurrency

Every conversion starts a LibreOffice process, so it costs far more than reading a file natively. Measured on
2026-12-16 with LibreOffice 26.2.7.3, on the Linux machine the package is developed on: a small DOCX file is
read natively in about 2 ms; a small DOC, XLS or PPT file takes about 430 ms through the converter.

Create one converter and share it across the application. The queue belongs to the converter that `libreOffice()`
returns: `concurrency` conversions run at a time, `maxQueue` more wait, and one beyond that fails at once with
`CONVERSION_FAILED`. A converter created for each request has a queue of its own, so nothing limits how many
LibreOffice processes run at the same time.

On Debian and Ubuntu, this installs what the converter needs; it is what the CI of this package installs:

```sh
apt-get install --no-install-recommends libreoffice-writer libreoffice-calc libreoffice-impress
```

## Behavior

- **Failures.** A conversion that fails gives `CONVERSION_FAILED`; the reason is the `cause` of the error. It is a
  message such as: "LibreOffice was not found. Install it, pass options.path or set JS_OFFICEPARSER_SOFFICE.", "The
  LibreOffice queue is full (maxQueue 16).", "LibreOffice could not be started (path).", "LibreOffice did not finish
  within 120000 ms; the process tree was killed.", "LibreOffice exited with code 1." (or "LibreOffice was stopped by
  SIGSEGV.", for a signal), "LibreOffice produced no output file.", "The converted file is larger than maxBytes (...
  bytes)." and "The converted file is not a regular file." For the timeout, exit-code and no-output errors, the `cause`
  of that error holds the end of LibreOffice's stderr; "could not be started" carries the error of the failed start.
  Other errors, such as a missing `tempDir`, can also reach you.
- **`'always'` and `'fallback'`.** The entry point reads a file it can read natively before it calls the hook, so
  without `convertFirst` the two modes behave alike. With `convertFirst: true`, `'always'` converts every file and
  `'fallback'` leaves natively readable files alone. When LibreOffice fails for a natively readable file, the file is
  read natively and the `CONVERSION_SKIPPED` warning carries LibreOffice's message.
- **Cancellation.** Aborting the `signal` of `extract` kills the LibreOffice process tree and removes its temporary
  folder; `extract` rejects with `signal.reason`. LibreOffice runs in its own process group, so a Ctrl-C in the
  terminal does not reach it. To stop conversions when your process stops, abort their signal on SIGINT and SIGTERM, as
  the CLI does.

## Where LibreOffice is searched

`findLibreOffice()` resolves to the path of `soffice`, or to `undefined`. It looks, in this order, at:

1. the `JS_OFFICEPARSER_SOFFICE` environment variable;
2. the folders of `PATH` (`soffice` and `libreoffice`; on Windows `soffice.exe` and `libreoffice.exe`), leaving out
   `/snap/` folders;
3. the usual install paths: on macOS `/Applications/LibreOffice.app/Contents/MacOS/soffice`; on Windows
   `LibreOffice\program\soffice.exe` under `ProgramFiles` and `ProgramFiles(x86)`; on Linux `/usr/bin/soffice`,
   `/usr/bin/libreoffice`, then the newest `/opt/libreoffice*/program/soffice`.

`options.path` skips the search.

## Reading other files in two steps

Files the hook never sees can be converted first: Works, WordPerfect and Word 2.0 files, and files whose content is
not what their name says, such as a CSV file or an HTML table saved with an `.xls` name. The conversion lets
LibreOffice detect the file type; `extension` is a hint for it.

LibreOffice opens a file it does not recognize as plain text. A damaged or unknown file can therefore come back as a
document of meaningless text with status `ok`: use the recipe for files whose type you know, and check the result.

```js
import { readFile } from 'node:fs/promises'
import { extract } from 'js-officeparser'
import { convertWithLibreOffice } from 'js-officeparser/libreoffice'

const docx = await convertWithLibreOffice(await readFile('letter.wps'), { to: 'docx', extension: 'wps' })
const result = await extract(docx)
```

`convertWithLibreOffice` rejects when the conversion fails. It takes `path`, `timeoutMs` and `tempDir` like the hook,
and `to` (`'docx'`, `'xlsx'` or `'pptx'`), `extension`, `signal` and `maxBytes`.

## Security

- Each conversion runs in its own temporary folder, with its own LibreOffice profile. The folder is removed when the
  conversion ends. If the application exits while a conversion runs (process.exit, an uncaught exception, a signal it
  does not handle), the folder, which holds a copy of the document, stays, and a LibreOffice process that is still
  running is not stopped: abort the conversions before the application exits.
- Macros are turned off, and links and linked content are not updated.
- The environment is minimal: the environment variables of your application do not reach LibreOffice.
- No shell is used.
- LibreOffice is a large attack surface. For files you do not trust, run it in a container or sandbox, as a separate,
  unprivileged operating-system user.

## Platforms

- On Linux, CI tests the converter with a real LibreOffice. On macOS it is not tested in CI.
- On Windows the code path exists (`taskkill` ends the process tree) but is not tested. A LibreOffice process left
  behind after a successful conversion is not killed there, because Node.js has no Job Objects and killing by pid
  after the exit could hit an unrelated process; timeouts and aborts still kill the tree.
- On Bun and Deno it is not tested.
- LibreOffice installed with snap is not found automatically; pass `path` and a `tempDir` under `$HOME`.

On the command line, [`--libreoffice[=path]`](cli.md) does the same.
