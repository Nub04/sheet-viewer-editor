# Security policy

## Supported versions

Only the latest release gets security fixes. Releases are listed at https://github.com/Nub04/sheet-viewer-editor/releases.

## Reporting a vulnerability

Please report it privately, not in a public issue. On GitHub, open this repository's Security tab and choose "Report a vulnerability". Include the version of the extension, your VS Code version and operating system, and the steps or the file that cause the problem. A fix goes into a new release, and the changelog says what was fixed.

## What counts

It opens files that may come from anyone (spreadsheets, Word, PowerPoint, EPUB, archives) and reads them inside VS Code. Its views run under a content security policy. A file that runs code, reaches the network, reads or writes files other than the one being opened or saved, or hangs or crashes VS Code is a vulnerability.
