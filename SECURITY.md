# Security Policy

## Supported versions

Security fixes are released for the latest minor release of the current major version. Older releases get no fixes;
update to the latest release.

## Reporting a vulnerability

Report a vulnerability privately through GitHub Security Advisories: open the repository's **Security** tab and choose
**Report a vulnerability** (https://github.com/emrekaramese/js-officeparser/security/advisories/new).

Do not open a public issue with the details of a suspected vulnerability: public issues are visible to everyone before
a fix is available. If you cannot use GitHub's private reporting, open a public issue that says only that you have a
security report, without any detail, and a private channel is arranged from there.

Helpful details: the affected version, a minimal input file or a description of how to build one, the options passed
to `extract` or `extractText` or the command line you ran, the LibreOffice version for a report on
`js-officeparser/libreoffice`, and what you observed (crash, hang, excessive memory, wrong output).

## What to expect

A first answer within 7 days. A confirmed report is fixed in a patch release, and the advisory is published with it;
the reporter is credited unless they ask not to be.

## Scope

In scope, for a file given to `extract`, `extractText` or `detectFormat` under the default limits or lower ones:

- a crash of the process or an exception that the documented results do not cover;
- processing time or memory far beyond what the limits allow: decompression bombs, deeply nested or repeated
  structures, work that grows faster than the input;
- access to the network, the file system or global objects by the core entry points;
- output that holds content from outside the file.

Also in scope:

- what the command-line tool does while it reads a file: control characters of a document that reach the terminal,
  output other than what [the command-line page](docs/cli.md) describes, a wrong exit code, and a `--timeout` that does
  not stop the extraction;
- the code of `js-officeparser/libreoffice` itself: how it starts the LibreOffice process (its arguments and its
  environment), how it isolates it (its own profile, macros off, links not updated) and its temporary folders and
  files, which hold a copy of the document.

Out of scope:

- LibreOffice itself. `js-officeparser/libreoffice` starts LibreOffice as a child process; a vulnerability in
  LibreOffice's own file import is LibreOffice's. [The LibreOffice converter](docs/libreoffice.md) describes how the
  converter isolates it.
- A converter or an `inflateRaw` function that the application passes.
- Limits that the application turned off with `Infinity`.
- Wrong or incomplete text from a well-formed file: that is a bug; open a normal issue.
