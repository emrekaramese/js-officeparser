# Command line

[Back to the README](../README.md)

```sh
npx js-officeparser report.docx
npx js-officeparser sales.xlsx
npx js-officeparser deck.pptx
npx js-officeparser deck.pptx --json > result.json
cat deck.pptx | npx js-officeparser -
```

```text
js-officeparser <file|-> [--json] [--hidden] [--comments] [--no-footnotes] [--no-notes] [--no-headers-footers] [--on-output-limit=error] [--libreoffice[=path]]
js-officeparser --help | --version
```

| Option                    | Effect                                                                                                                                                                                                                         |
| ------------------------- | ------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------ |
| `-`                       | Read the file from stdin.                                                                                                                                                                                                      |
| `--json`                  | Print the whole result as JSON, for a failed extraction too.                                                                                                                                                                   |
| `--hidden`                | Include hidden text, slides, sheets, rows, columns and shapes.                                                                                                                                                                 |
| `--comments`              | Word documents: include comments.                                                                                                                                                                                              |
| `--no-footnotes`          | Leave out DOCX footnotes and endnotes.                                                                                                                                                                                         |
| `--no-notes`              | Leave out PPTX speaker notes.                                                                                                                                                                                                  |
| `--no-headers-footers`    | Leave out DOCX headers and footers and PPTX slide footers.                                                                                                                                                                     |
| `--on-output-limit=error` | Fail instead of truncating when an output limit is reached.                                                                                                                                                                    |
| `--libreoffice[=path]`    | Convert legacy and OpenDocument files with [LibreOffice](libreoffice.md), found automatically or at `path`; needs LibreOffice installed; used for files without a native reader and for files the native reader finds corrupt. |
| `-h`, `--help`            | Print the usage.                                                                                                                                                                                                               |
| `--version`               | Print the package version.                                                                                                                                                                                                     |

- **Output.** The text goes to stdout, so it can be piped. Warnings, errors and the note on left-out hidden content
  (for example `note: 1 hidden slide skipped; use --hidden`) go to stderr. With `--json`, the warnings and the
  `hidden` summary are part of the JSON on stdout instead.
- **Limits.** The default limits apply.

| Exit code | When                                                                                                |
| --------- | --------------------------------------------------------------------------------------------------- |
| `0`       | The file was read (status `ok`, `partial` or `empty`).                                              |
| `1`       | A document error.                                                                                   |
| `2`       | A usage error, a file that cannot be read, output that cannot be written, or LibreOffice not found. |

Ctrl-C (SIGINT), SIGTERM or SIGHUP stops a running LibreOffice conversion and removes its temporary folder; then the
command ends by that signal, as it does without `--libreoffice` (a shell reports 130, 143 or 129).

A failed write stops the output and is reported in one error line (in text mode the warnings and the note still
follow on stderr); it gives `2` even for a document error. When a pipe's reader stops early (`| head`), the rest is
dropped quietly and the exit code stays as it would have been.
