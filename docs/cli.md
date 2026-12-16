# Command line

[Back to the README](../README.md)

```sh
npx js-officeparser report.docx
npx js-officeparser sales.xlsx --table-text=csv
npx js-officeparser deck.pptx --json > result.json
npx js-officeparser *.docx --format=jsonl > results.jsonl
cat deck.pptx | npx js-officeparser -
```

```text
js-officeparser [options] <file|->...
js-officeparser --help | --version
```

| Option                 | Effect                                                                                                                                                                                                                                                                                                                                        |
| ---------------------- | --------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------- |
| `-`                    | Read one file from stdin.                                                                                                                                                                                                                                                                                                                     |
| `--format`             | `--format=text` (default) prints the text; `--format=json` the whole result of one file as JSON, for a failed extraction too; `--format=jsonl` one JSON line per file.                                                                                                                                                                        |
| `--json`               | The same as `--format=json`.                                                                                                                                                                                                                                                                                                                  |
| `--table-text`         | `--table-text=tab` (default), `pipe` or `csv`: how the cells of a table row are joined in the text; see [Tables in the text](tables.md).                                                                                                                                                                                                      |
| `--hidden`             | Include hidden text, slides, sheets, rows, columns and shapes.                                                                                                                                                                                                                                                                                |
| `--comments`           | Word documents: include comments.                                                                                                                                                                                                                                                                                                             |
| `--no-footnotes`       | Leave out DOCX footnotes and endnotes.                                                                                                                                                                                                                                                                                                        |
| `--no-notes`           | Leave out PPTX speaker notes.                                                                                                                                                                                                                                                                                                                 |
| `--no-headers-footers` | Leave out DOCX headers and footers and PPTX slide footers.                                                                                                                                                                                                                                                                                    |
| `--limits`             | `--limits=default` (default), `edge` (the lower `EDGE_LIMITS`) or `none` (no limits: only for files you trust); see [Limits and untrusted input](limits.md).                                                                                                                                                                                  |
| `--timeout`            | `--timeout=<ms>`: give up on a file after that many milliseconds (1 to 2147483647); it counts as a document error, and the next file is read.                                                                                                                                                                                                 |
| `--on-output-limit`    | `--on-output-limit=error`: fail instead of truncating when an output limit is reached.                                                                                                                                                                                                                                                        |
| `--strict`             | Exit with 3 when a file was read only in part (status `partial`).                                                                                                                                                                                                                                                                             |
| `--libreoffice`        | `--libreoffice` or `--libreoffice=<path>`: convert legacy and OpenDocument files with [LibreOffice](libreoffice.md), found automatically or at the path: those without a native reader, and those the native reader finds corrupt. LibreOffice is looked up when the first file needs it; a file that has a native reader is read without it. |
| `--`                   | Treat every argument after it as a file, so that a file name can start with a dash.                                                                                                                                                                                                                                                           |
| `-h`, `--help`         | Print the usage.                                                                                                                                                                                                                                                                                                                              |
| `--version`            | Print the package version.                                                                                                                                                                                                                                                                                                                    |

- **Output.** The text goes to stdout, so it can be piped. Warnings, errors and the note on left-out hidden content
  (for example `note: 1 hidden slide skipped; use --hidden`) go to stderr. With `--format=json` or `--format=jsonl`,
  the warnings and the `hidden` summary are part of the JSON on stdout instead. Control characters in the text of a
  document, other than tabs and line breaks, are written as U+FFFD in text mode; the JSON formats escape them.
- **Several files.** The files are read in the order given. In text mode the text of each file follows a line
  `==> name <==`, and each line on stderr names its file. A file that fails does not stop the ones after it.
- **Limits.** The default limits apply to each file; `--limits` changes them, and `--timeout` bounds the time a file's
  extraction may take (reading the file or stdin is not timed).

| Exit code | When                                                                                                                         |
| --------- | ---------------------------------------------------------------------------------------------------------------------------- |
| `0`       | Every file was read (status `ok`, `partial` or `empty`).                                                                     |
| `1`       | A document error or a timeout.                                                                                               |
| `2`       | A usage error, a file that cannot be read, output that cannot be written, or LibreOffice not found for a file that needs it. |
| `3`       | With `--strict`: a file was read only in part.                                                                               |

With several files the exit code is 2 if any file had an I/O error, else 1 if any had a document error, else 3 or 0.

A file without a native reader names the format to convert it to; a failed conversion shows its cause.

Ctrl-C (SIGINT), SIGTERM or SIGHUP stops a running LibreOffice conversion and removes its temporary folder; then the
command ends by that signal, as it does without `--libreoffice` (a shell reports 130, 143 or 129).

A failed write stops the output and is reported in one error line (in text mode the warnings and the note still
follow on stderr); it gives `2` even for a document error. When a pipe's reader stops early (`| head`), the rest is
dropped quietly and no more files are read; the exit code is that of the files read.
