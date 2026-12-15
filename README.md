# js-officeparser

Text extraction for Office documents: Word, Excel and PowerPoint, in plain JavaScript with zero dependencies.

[![npm](https://img.shields.io/npm/v/js-officeparser)](https://www.npmjs.com/package/js-officeparser)
[![CI](https://github.com/emrekaramese/js-officeparser/actions/workflows/ci.yml/badge.svg?branch=main)](https://github.com/emrekaramese/js-officeparser/actions/workflows/ci.yml)
[![types](https://img.shields.io/npm/types/js-officeparser)](https://www.npmjs.com/package/js-officeparser)
[![dependencies](https://img.shields.io/badge/dependencies-0-brightgreen)](package.json)
[![node](https://img.shields.io/node/v/js-officeparser)](package.json)
[![license](https://img.shields.io/npm/l/js-officeparser)](LICENSE)

js-officeparser reads Word (DOCX), Excel (XLSX, XLSB) and PowerPoint (PPTX) files and returns their plain text, together
with a structured list of headings, paragraphs, list items and tables, each with its source. It is for applications
that take documents from users, for example to index, search or summarize them.

Independent project; not affiliated with officeparser.

## At a glance

```sh
npm install js-officeparser
```

`review.pptx` is a two-slide deck: a title slide, then a slide with a title, three bullets, a small table and a
speaker note.

```js
import { readFile } from 'node:fs/promises'
import { extract } from 'js-officeparser'

const result = await extract(await readFile('review.pptx'))
console.log(result.status)
console.log(result.text)
console.log(result.blocks.find((block) => block.kind === 'table'))
```

It prints, on Node.js 24:

```text
ok
Quarterly review

Sales team, Q3 2026

Highlights

Revenue up 12%

Two new markets

Churn below 3%

Region | Revenue
North | 4.2M
South | 3.1M

Thank the regional leads.
{
  kind: 'table',
  text: 'Region | Revenue\nNorth | 4.2M\nSouth | 3.1M',
  path: [ 'Highlights' ],
  source: { format: 'pptx', slide: 2, hidden: false, part: 'slide' },
  rows: [ [ 'Region', 'Revenue' ], [ 'North', '4.2M' ], [ 'South', '3.1M' ] ]
}
```

The other seven blocks are the two slide titles as headings, the subtitle and the speaker note as paragraphs, and the
three bullets as list items. [Result shape](docs/result.md#result-shape) describes the result.

Word documents and Excel workbooks are read with the same call. A workbook gives, for each sheet, its name as a heading,
one table of its cells and the text of its drawing; see [Per-sheet text](docs/result.md#per-sheet-text).

## Why js-officeparser

- **Zero runtime dependencies.** Installing it adds one package and runs no install scripts.
- **One codebase for many runtimes.** The same code is written for Node.js 22.12+, Bun, Deno, browsers and edge
  runtimes, and its core imports no Node.js modules. [Supported environments](docs/environments.md) says which of
  them are tested.
- **Structured output.** Each block records where it came from (the slide, speaker notes or footer of a deck; the body,
  a footnote, endnote, comment, header or footer of a Word document; the sheet of a workbook, with the Excel row and
  column numbers of its table), and the result also holds the document metadata, warnings and a summary of hidden
  content.
- **Document problems are results, not exceptions.** With `extract`, a broken, encrypted, unsupported or oversized file
  resolves to `status: 'error'` with an error code; it rejects only for a wrong argument, an input stream or Blob that
  fails to read, or an abort.
- **Limits on every call.** By default, every call caps the input size, the number of ZIP entries, the decompressed
  bytes per part and in total, the XML nesting depth and the size of the output. For untrusted files, pass the lower
  `EDGE_LIMITS` and an `AbortSignal` timeout; see [Limits and untrusted input](docs/limits.md).
- **Small and typed.** At most 66 kB minified and gzipped per entry point, shipped as ES modules and CommonJS with
  TypeScript types.
- **A command-line tool.** `npx js-officeparser report.docx` prints the text; `--json` prints the whole result.

## Supported formats

| Format                                  | Status                                                                                                                                                                                                                                                             |
| --------------------------------------- | ------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------ |
| DOCX                                    | Supported: documents and templates (docx, docm, dotx, dotm)                                                                                                                                                                                                        |
| XLSX                                    | Supported: workbooks and templates (xlsx, xlsm, xltx, xltm)                                                                                                                                                                                                        |
| PPTX                                    | Supported                                                                                                                                                                                                                                                          |
| DOC, RTF, ODT, XLS, XLSB, ODS, PPT, ODP | Through the [`convert` hook](docs/convert.md): bring your own converter to DOCX, XLSX or PPTX. The official converter, `js-officeparser/libreoffice`, is described in [LibreOffice converter](docs/libreoffice.md); XLSB is read natively by the root entry point. |

[What is read from each file](docs/formats.md) says what each reader extracts and lists what it leaves out.
Other formats, such as PDF, resolve to an `UNSUPPORTED_FORMAT` error; [PDF files](docs/pdf.md) shows how to send
them to a PDF engine.

## Contents

- [Install](#install)
- [Quick start](#quick-start)
- [Documentation](#documentation)
- [Versioning and changelog](#versioning-and-changelog)
- [Security](#security)
- [License](#license)

## Install

```sh
npm install js-officeparser
```

Use `pnpm add`, `yarn add` or `bun add` in the same way; Deno imports `npm:js-officeparser`. On Node.js, version 22.12
or later is required.

The package ships ES modules and CommonJS with TypeScript types, and has no runtime dependencies. Installed, the
package takes 1,535.8 kB unpacked, in 45 files (a 453.6 kB download), as `npm pack` reports: both builds, unminified
and with their types, the command-line tool, this README, the changelog, the security policy and the pages of `docs/`.

What an import adds to a bundle, measured with size-limit (ESM, minified and gzipped):

| Import                        | Size     |
| ----------------------------- | -------- |
| `js-officeparser`             | 65.14 kB |
| `js-officeparser/docx`        | 47.14 kB |
| `js-officeparser/pptx`        | 35.24 kB |
| `js-officeparser/xlsx`        | 41.29 kB |
| `js-officeparser/libreoffice` | 4.76 kB  |

(Node.js only; the size leaves out the Node.js built-in modules it imports)

The command-line tool adds 3.10 kB on top of the root and libreoffice entries it imports.

## Quick start

```js
import { openAsBlob } from 'node:fs'
import { extract, extractText } from 'js-officeparser'

const result = await extract(await openAsBlob('deck.pptx'))
if (result.status === 'error') {
  console.error(`${result.error.code}: ${result.error.message}`)
} else {
  console.log(result.text)
}

// Only the text; rejects with an ExtractError when the file cannot be read.
const text = await extractText(await openAsBlob('deck.pptx'))
```

`extract` never rejects because of the document: a broken, encrypted, unsupported or oversized file resolves to
`status: 'error'`. See [Errors](docs/errors.md) for the few cases that reject.

`extractText` is a lossy shortcut. It returns the text of a successful result and drops everything else: the `partial`
status, the truncation warning and the hidden-content summary. A truncated or partly unreadable file therefore looks
complete. Use `extract` when completeness matters.

`js-officeparser/docx`, `js-officeparser/xlsx` and `js-officeparser/pptx` export the same `extract` and `extractText`,
limited to DOCX, to XLSX and to PPTX. `detectFormat`, the constants and `ExtractError` are exported by `js-officeparser`
only.

### Options

All options are optional.

| Option                                  | Default          | Effect                                                                                                           |
| --------------------------------------- | ---------------- | ---------------------------------------------------------------------------------------------------------------- |
| `include.notes`                         | `true`           | Speaker notes.                                                                                                   |
| `include.headersFooters`                | `true`           | DOCX headers and footers, and PPTX slide footers; each distinct text once.                                       |
| `include.hidden`                        | `false`          | Hidden text, slides, sheets, rows, columns and shapes; see [Hidden content](docs/result.md#hidden-content).      |
| `include.footnotes`, `include.comments` | `true`, `false`  | DOCX footnotes and endnotes; DOCX comments.                                                                      |
| `limits`                                | `DEFAULT_LIMITS` | Overrides for some of the limits; see [Limits and untrusted input](docs/limits.md).                              |
| `onOutputLimit`                         | `'truncate'`     | `'error'` fails instead of truncating when an output limit is reached.                                           |
| `tableText`                             | `'pipe'`         | `'tab'`, `'pipe'` or `'csv'`: how a table row is written in `text`; see [Tables in the text](docs/tables.md).    |
| `signal`                                | none             | An `AbortSignal` that cancels the call; see [Limits and untrusted input](docs/limits.md).                        |
| `convert`                               | none             | A converter for DOC, RTF, ODT, XLS, XLSB, ODS, PPT and ODP files; see [Converters](docs/convert.md).             |
| `convertFirst`                          | `false`          | Calls `convert` before the native reader; see [Converters](docs/convert.md).                                     |
| `inflateRaw`                            | none             | A raw DEFLATE decoder; see [`inflateRaw`](docs/environments.md#runtimes-without-decompressionstream-inflateraw). |

## Documentation

- [What is read from each file](docs/formats.md): what each reader extracts, the entry points, known limitations.
- [The result](docs/result.md): what you can pass in, every field, hidden content, text per slide and per sheet.
- [Tables in the text](docs/tables.md): how the `tableText` option writes a table row as a line.
- [Limits and untrusted input](docs/limits.md): the limits, timeouts, the worker-thread recipe.
- [Errors](docs/errors.md): the error codes and what rejects.
- [Converters](docs/convert.md): reading files without a native reader through `options.convert`.
- [The LibreOffice converter](docs/libreoffice.md): the converter for Node.js that runs LibreOffice.
- [PDF files](docs/pdf.md): combining a PDF engine with js-officeparser.
- [Runtimes](docs/environments.md): tested environments, `inflateRaw`.
- [Command line](docs/cli.md): the `js-officeparser` command.

## Versioning and changelog

js-officeparser follows [semantic versioning](https://semver.org/). Changes are listed in the
[changelog](CHANGELOG.md), which also ships in the package.

- **The output has its own version.** `EXTRACTOR_VERSION`, the result's `version` field, is the version of the output
  rules; the changelog names the release that raised it each time. A release that changes the output for a document
  is at least a minor release: it raises `EXTRACTOR_VERSION` and lists the change under "Output changes" in the
  changelog. Patch releases never change the output.
- **Lists that may grow in minor releases:** the error codes, the warning codes and the formats `detectFormat` names.

## Security

To report a vulnerability, use GitHub's private vulnerability reporting as described in [SECURITY.md](SECURITY.md),
not a public issue. How the library handles untrusted files is described in
[Limits and untrusted input](docs/limits.md).

## License

[MIT](LICENSE) © Emre Karameşe
