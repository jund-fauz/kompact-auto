# kompact-auto

[![License](https://img.shields.io/badge/license-MIT-blue)](LICENSE)
[![Google Apps Script](https://img.shields.io/badge/Google%20Apps%20Script-library-4285F4?logo=googleappsscript&logoColor=white)](#installation)

English | [Bahasa Indonesia](README.id.md)

A Google Apps Script library for automating Google Sheets and Google Drive: Sheets API batch requests, ranges and columns, Drive files and permissions, script storage, UI dialogs and caching. The JavaScript utilities (`initArray`, `initObject`, `initDate`, comparison, math, logging) come from [j-kompact](https://jsr.io/@jund-fauz/j-kompact).

## Versioning

This library follows [Semantic Versioning](https://semver.org). Every release is a version of the Apps Script project, named after the version (`v2.0.0`).

The `v0.*` and `v1.*` versions were private and were never released publicly (the versions before `v1.0.0` count as `v0.*`). `v2.0.0` is the first public release: the library is rebuilt on TypeScript and uses j-kompact for its JavaScript utilities.

## Installation

1. In your Apps Script project, click `+` next to **Libraries** in the editor.
2. Paste the script ID:

   ```
   1PVBNwZcg2GcKBJefV8OW1Ej-GyfkjpHpmVksmKEhKy7gW2sLBAJlIbpE
   ```

3. Click **Look up**, choose a version and set an identifier, e.g. `MASTER`.

```js
function main() {
  MASTER.test()                                   // logs 'MASTER STATUS: Connected✅'
  const fileId = MASTER.getFileIdByName('Report')
  const names = MASTER.initArray(['Ana', 'Budi', 'Ana'], { unique: true })
  MASTER.toast(names.readableJoin())              // 'Ana dan Budi'
}
```

A library only exposes its top-level functions and `var`s, not its classes: use the `init*` and `create*` functions (`MASTER.initArray(...)`, `MASTER.createRequest(...)`), not the classes (`MASTER.KArray.init(...)` does not work).

The project must use the **V8 runtime**. The library uses the advanced services **Drive** (v3) and **Sheets** (v4).

## Files

The prefix of a file name tells its platform.

| Prefix | Platform |
|---|---|
| `DS` | Drive Spreadsheet (Google Sheets) |
| `F` | File (Google Drive) |
| `GAS` | Google Apps Script |
| `JS` | JavaScript (from j-kompact) |
| `T` | Test |
| `Z` | Types and constants |

| File | Contents |
|---|---|
| `Cache` | `getGlobalCache`, `addToGlobalCache`, `resetCache`: a cache kept for the run of the script |
| `DS-Color` | `toSheetsAPIColor`: a color for the Sheets API |
| `DS-Column` | `getColumnLetter`, `getColumnNum`, `getColumnIndex`: column letters and numbers |
| `DS-Date` | `toSpreadsheetDate`: a date as a spreadsheet date number |
| `DS-Event` | `getEventDetail`, `getRemoteEventDetail`: the details of an edit event |
| `DS-Formula` | `formula`: builds spreadsheet formulas |
| `DS-Payload` | `buildPayload`: payloads for the Sheets API |
| `DS-Range` | `editRange`, `toA`: ranges and A1 notation |
| `DS-Request Builder` | `createRequest`: builds and sends Sheets API batch requests |
| `DS-Session` | `me`: the active user |
| `DS-UI` | `toast`, `alert`, `show`, `templating`: dialogs and HTML templates |
| `F-Drive` | `getFolderIdFromPath`, `getFileIdByName`, `getFileIdsIn`: Drive files and folders |
| `F-Permission` | `syncRoles`: copies the permissions of a file |
| `GAS-API` | `response`, `successResponse`, `failResponse`, `getPayload`: web app responses |
| `GAS-Storage` | `initStorage`: script and user properties |
| `JS-*` | The j-kompact utilities; `initString` adds `searchFile()` (the Drive ID of a file name) |
| `T-Connection` | `test`: checks that the library is connected |
| `Z Type` | Constants: request types, Sheets API options, filter conditions, `Regex`, ... |

`A-Docs.js` holds the writing conventions of the library.

## Reporting issues

Found a bug, have an idea, or spotted a mistake in the docs? [Open an issue](https://github.com/jund-fauz/kompact-auto/issues/new).

Before opening one:

1. Search the [existing issues](https://github.com/jund-fauz/kompact-auto/issues?q=is%3Aissue) to avoid duplicates.
2. Check that the problem still happens with the latest version.
3. For a bug, include the smallest code snippet that reproduces it and the full error message.

Issues can be written in English or Bahasa Indonesia.

## Development

This section is for working on kompact-auto itself.

```bash
git clone https://github.com/jund-fauz/kompact-auto.git
cd kompact-auto
bun install
bun run test       # the test suite (Vitest)
bun run typecheck  # the types of src/ and tests/
bun run build      # the Apps Script files in dist/
```

The source is TypeScript in `src/`. `bun run build` downloads the source of the installed j-kompact version from JSR and builds both into one folder of Apps Script files.

| GitHub Action | Runs |
|---|---|
| `push-gas.yml` | On a push to `main` that changes the source: the checks, the build, `clasp push` to the Apps Script project, then a version named after the `version` of `package.json`, once per version. Needs the `GAS_SCRIPT_ID` and `CLASPRC_JSON` (a `.clasprc.json` from `clasp login`) secrets |

## AI-assisted development

This library is developed with AI assistance (for tests, documentation and some bug fixes). All changes are reviewed and maintained by the author, and the library is released under the [MIT](LICENSE) license.
