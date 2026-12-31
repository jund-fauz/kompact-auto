# kompact-auto

[![License](https://img.shields.io/badge/license-MPL--2.0-blue)](LICENSE)
[![Google Apps Script](https://img.shields.io/badge/Google%20Apps%20Script-library-4285F4?logo=googleappsscript&logoColor=white)](#installation)

English | [Bahasa Indonesia](README.id.md)

A Google Apps Script library for automating Google Sheets and Google Drive: Sheets API batch requests, ranges and columns, formulas, Drive files and permissions, script storage, web app responses, UI dialogs and caching. The JavaScript utilities (`initArray`, `initObject`, `initDate`, comparison, math, logging) come from [j-kompact](https://jsr.io/@jund-fauz/j-kompact).

Runs in Google Apps Script (V8 runtime) as a library that you build and put in your own Apps Script project: see [Installation](#installation).

## Why

Spreadsheet automation keeps doing the same Apps Script chores: find a file in Drive, turn a column number into a letter, send a batch of changes to the Sheets API.

Before, with plain Apps Script:

```js
const files = DriveApp.getFilesByName('Sales 2026')
let fileId = null
while (files.hasNext()) {
  const file = files.next()
  if (file.getMimeType() === MimeType.GOOGLE_SHEETS && !file.isTrashed()) {
    fileId = file.getId()
    break
  }
}

let column = 28, letter = ''
while (column > 0) {
  letter = String.fromCharCode(65 + (column - 1) % 26) + letter
  column = Math.floor((column - 1) / 26)
}                                                    // 'AB'
```

After, with kompact-auto (identifier `MASTER`):

```js
MASTER.getFileIdByName('Sales 2026')  // the ID of the spreadsheet: Drive API, retried, cached for the run
MASTER.getColumnLetter(28)            // 'AB'
```

- [Background](#background)
- [Installation](#installation)
- [Request Builder](#request-builder)
- [Payload](#payload)
- [Range](#range)
- [Column](#column)
- [Spreadsheet date and color](#spreadsheet-date-and-color)
- [Formula](#formula)
- [Events and session](#events-and-session)
- [UI](#ui)
- [Drive](#drive)
- [Permissions](#permissions)
- [Web app responses](#web-app-responses)
- [Storage](#storage)
- [Cache](#cache)
- [j-kompact](#j-kompact)
- [Connection test](#connection-test)
- [Constants](#constants)
- [Files](#files)
- [Reporting issues](#reporting-issues)
- [Development](#development)
- [AI-assisted development](#ai-assisted-development)

## Background

kompact-auto is the Google Apps Script library I use for spreadsheet and Drive automation. Its general JavaScript part (arrays, objects, strings and dates) was split into [j-kompact](https://jsr.io/@jund-fauz/j-kompact), a package that also runs outside Apps Script. kompact-auto keeps what needs Apps Script (`SpreadsheetApp`, `DriveApp`, the Sheets and Drive APIs, `PropertiesService`, `CacheService`, `HtmlService`) and includes j-kompact in its build, so one library gives both.

Design decisions:

- **One file per category.** The built files keep a prefix that tells their platform (`DS-`, `F-`, `GAS-`, `JS-`), like the files of an Apps Script project. See [Files](#files).
- **TypeScript source, plain Apps Script output.** Written in TypeScript and built into Apps Script files without modules, with the types written as JSDoc.
- **j-kompact inside.** The build downloads the source of the installed j-kompact version from JSR and puts its functions into the `JS-` files.

Scope: this library contains generic tooling only. It holds no business rules, data or credentials from any project that uses it.

Timeline (from the git history): repository created on 2026-06-11, rebuilt on TypeScript with j-kompact on 2026-12-20.

## Installation

There is no public Apps Script project of kompact-auto yet: build it and put it in your own Apps Script project.

1. Install [Bun](https://bun.sh), then build the library:

   ```bash
   git clone https://github.com/jund-fauz/kompact-auto.git
   cd kompact-auto
   bun install
   bun run build      # creates dist/*.js and dist/appsscript.json
   ```

2. Create a new project on [script.google.com](https://script.google.com) (**New project**), name it e.g. `kompact-auto`, and copy its script ID from **Project Settings**.
3. Push the build to that project with [clasp](https://github.com/google/clasp). Turn on the Apps Script API first at [script.google.com/home/usersettings](https://script.google.com/home/usersettings).

   ```bash
   bunx @google/clasp login
   cd dist
   echo '{"scriptId":"<your script ID>","rootDir":"."}' > .clasp.json
   bunx @google/clasp push --force
   ```

4. In that project, click **Deploy → New deployment**, choose the type **Library** and deploy: this creates a version that other projects can pick.
5. In the Apps Script project that uses the library, click `+` next to **Libraries** in the editor, paste the script ID of step 2, click **Look up**, choose the version and set an identifier, e.g. `MASTER`.

To update, pull the repository, run `bun run build` and `clasp push --force` again, then create a new version.

```js
function main() {
  MASTER.test()                                   // logs that the library is connected
  const fileId = MASTER.getFileIdByName('Report')
  const names = MASTER.initArray(['Ana', 'Budi', 'Ana'], { unique: true })
  MASTER.toast(names.readableJoin())              // 'Ana dan Budi'
}
```

An Apps Script library only exposes its top-level functions and `var`s, not its classes: use the `init*` and `create*` functions (`MASTER.initArray(...)`, `MASTER.createRequest(...)`), not the classes (`MASTER.KArray.init(...)` does not work).

The project must use the **V8 runtime**. The library uses the advanced services **Drive** (v3) and **Sheets** (v4); `appsscript.json` of the build turns them on.

## Request Builder

`createRequest()` returns a `SpreadsheetManipulation`: an object that reads a spreadsheet with the Sheets API (advanced service **Sheets**) and collects changes as requests. Most methods only **queue** a request and return the object, so they can be chained; `run()` sends every queued request in batches. A few methods run at once: they say so in the tables below.

```js
function main() {
  const request = MASTER.createRequest('Sales Report 2026', 'JAN', { withLog: false })

  request.column('Total')                // 5 (the column number of the header 'Total' in row 1)
  request.column(['Name', 'Total'], { isLetter: true }) // ['B', 'E']
  request.value('B2')                    // 'Ana' (one cell, trimmed)
  request.values('B2:B4')                // ['Ana', 'Budi', 'Cici'] (every cell, flat)
  request.values([2, 'Name', { endColumn: 'Total', untilLastRow: true }], { isAll: true, stack: MASTER.Vertical })
                                         // [['Ana', ..., 150000], ['Budi', ..., 98000], ...] (rows)
  request.search(2, 'Name', 'Budi', MASTER.Row) // 3 (the row of the first cell 'Budi' in column 'Name')

  request
    .setValues('F1', 'Checked')          // queued
    .setColor('A1:F1', '#ffd966', MASTER.Background)
    .resize('A', 200)
    .protect({ range: 'A1:F1', description: 'Header' })
    .run()                               // sends the queued requests, returns the replies
}
```

An Apps Script library only exposes its top-level functions and `var`s: call `MASTER.createRequest(...)`, not the class `SpreadsheetManipulation`. The methods below are methods of the object that `createRequest()` returns.

A method that takes options reads them from an object given as its **last** argument. Every key is optional; the tables give the default of every key.

### Creating: `createRequest(spreadsheetIdOrTitle = null, sheet = null, options = {})`

| Argument | Result |
|---|---|
| `spreadsheetIdOrTitle` | `null`: the active spreadsheet (`SpreadsheetApp.getActiveSpreadsheet().getId()`; in a project without an active spreadsheet this call fails first). A string **with a space** is the exact name of a Google Sheets file, searched in Drive with `getFileIdByName()` (the error of that function is thrown when no file has that name). A string without a space is used as the spreadsheet ID |
| `sheet` | The sheets to work on, given to [`selectSheet()`](#selecting-sheets). `null` selects the placeholder name `'INITIALIZATION'`, which is not a real sheet: call `selectSheet()` before a method that uses the selected sheets |

| Option | Default | Effect |
|---|---|---|
| `requests` | `null` | Requests (Sheets API `Request` objects) already in the queue of `run()`. `null` starts with an empty queue |
| `valueRequests` | `null` | Value updates (`{ range, values }` objects) already in the queue of `run()`. `null` starts with an empty queue |
| `customRequests` | `null` | An object of extra jobs for `run()`; `null` becomes `{}`. `run()` only knows the key `grant` (see [`grant()`](#running-the-requests)) |
| `except` | `null` | Sheet names removed from the selection, given to `selectSheet()` |
| `batch` | `1000` | The largest number of requests (or ranges to clear, or value updates) sent in one API call by `run()` |
| `withoutRetry` | `false` | `true`: `batchUpdate()` tries once instead of `3` times |
| `afterRun` | `null` | A function called by `run()` after every batch of requests, with the number of requests still in the queue, then the arguments of `run()`: `afterRun(remaining, ...params)` |
| `withLog` | `true` | Logs the details: the sheet IDs, the resolved ranges, the queued requests, the options of `values()`, the result of `column()`, ... `false` keeps only the main logs |
| `headerRow` | empty `KObject` | The header row of each sheet, `{ sheetName: rowNumber }` (a plain object or a `KObject`). A sheet that is not in it uses row `1`. See also `setHeaderRow()` |

Throws `Tidak ada spreadsheet yang sedang aktif saat ini.` (`There is no active spreadsheet right now.`) when the resolved spreadsheet ID is empty.

The first time a spreadsheet is used, the titles and IDs of its sheets are read (retried up to 3 times) and kept in the global cache (the script cache, for 6 hours), so the next objects for the same spreadsheet do not read them again.

### Ranges

The `range` / `ranges` argument of most methods is resolved on **every selected sheet** (or on the sheets of the `sheet` option): one range becomes one range per sheet, sheets first (`Sheet1!A1`, `Sheet2!A1`, ...).

| Input | Result |
|---|---|
| A1 string: `'A1:C5'`, `'B:B'`, `'2:2'` | Prefixed with each sheet: `'Sheet1!A1:C5'`. A string that already has a sheet name keeps it for that sheet; for the other sheets the name is replaced (only a name made of letters and the digits `1`–`9`; another name is kept as it is) |
| A string with any character other than `A`–`Z`, digits, `:` and `!` (lower case, a space, `_`, ...) | The name of a **named range**: it becomes the A1 notation of the named range with its sheet name, then works like an A1 string. An unknown name is skipped |
| `[row, column, options]` | A range made from a start row and a start column. `row` is a row number and `column` a column number, both starting at 1; `0` throws `Tidak valid. Baris dan kolom dimulai dari 1. Untuk sampai baris / kolom terakhir, pakai untilLastRow / untilLastColumn.` (`Not valid. Rows and columns start at 1. Use untilLastRow / untilLastColumn to reach the last row / column.`). `column` can also be a **header name** (searched in the header row of the sheet), or an array of them (one range per column). A string is always a header name, not a column letter |
| `[[row, column, options], [row, column, options]]` | Several ranges of that form |
| An array of objects | `GridRange` objects: each one is copied for every sheet with the `sheetId` of that sheet |

Options of `[row, column, options]`:

| Option | Default | Effect |
|---|---|---|
| `endColumn` | `null` | The end column: a number (`0` throws the same error), a header name, or an array with one end column per start column |
| `endRow` | `null` | The end row (`0` throws the same error) |
| `untilLastRow` | `false` | `true`: the range has no end row number (`'B2:E'`), so it goes to the last row. Throws when `untilLastColumn` is `true` too |
| `untilLastColumn` | `false` | `true`: the range has no end column letter (`'B2:4'`), so it goes to the last column; `endColumn` and `columnCount` are then not used. Throws when `untilLastRow` is `true` too |
| `isLastHeader` | `false` | `true`: a header name is the **last** column with that name |
| `rowCount` | `null` | The end row is `row + rowCount - 1` |
| `columnCount` | `null` | Without `endColumn`, the end column is `column + columnCount - 1` |
| `headerRow` | the header row of the sheet, else `1` | The row where the header names are searched (used when the sheet has no header row set with the `headerRow` option or `setHeaderRow()`) |
| `headerOrder` | `1` | A header name is the `headerOrder`-th column with that name |

Without any end option the result is one cell (`'Sheet1!B2'`). The end row is: no number with `untilLastRow`, else `row + rowCount - 1` with `rowCount`, else `endRow`, else `row`. The end column is: no letter with `untilLastColumn`, else `endColumn`, else from `columnCount`, else the start column.

The header row is only read when one of the start columns or `endColumn`s is a string. A header name that is not found logs `Sheet <sheet> tidak memiliki kolom <column> . Range dilewati` (`Sheet <sheet> has no column <column>. The range is skipped`) and the range is skipped. Throws `Tidak valid. Jumlah endColumns lebih banyak dari startColumns.` (`Not valid. There are more endColumns than startColumns.`) when `column` and `endColumn` are both arrays and `endColumn` is longer, and `Range terbuka hanya bisa salah satu: untilLastRow (sampai baris terakhir) / untilLastColumn (sampai kolom terakhir)` (`Open range can only set for one of: untilLastRow / untilLastColumn`) when both options are `true`.

Header rows and sheet sizes read to resolve ranges are kept in the object, so they are read once per object, and again after the object deletes, inserts or moves rows, columns or cells (`delete()`, `insertAfter()`, `insertCell()` and `move()`).

### Selecting sheets

| Method | Result |
|---|---|
| `selectSheet(sheet, except = null)` | Sets the selected sheets and returns the object. `sheet`: `MASTER.Daily` (`'1'` to `'31'`), `MASTER.DailyHelper` (`'H1'` to `'H31'`), `MASTER.Monthly` (the `shortMonths` array of j-kompact: `'JAN'` to `'DES'`, or `'JAN'` to `'DEC'` after `setLanguage('en')`; the selection is a copy of that array, so `except` does not change `shortMonths`), `MASTER.Active` (the name of the active sheet of the active spreadsheet), `MASTER.All` (every sheet of the spreadsheet), or one or more sheet names: a string (split by `', '`), a number, or an array; the names become strings, empty ones and duplicates are removed. `except`: sheet names (a string is split by `', '`) removed from the selection. Logs `Menuju sheet <sheet>` (`Going to sheet <sheet>`). A selected name that is not a sheet of the spreadsheet logs `Sheet <names> tidak ada. SKIP.` (`Sheet <names> does not exist. SKIP.`) and is left out of the selection; before that, the sheets are read again, so a sheet made after they were cached is found. The same goes for the names in the `sheet` option of the other methods. When no name is left, the methods send nothing. With `withLog`, also logs the sheet IDs (the first time) and the names that exist |
| `setHeaderRow(headerRow)` | Sets the header row of **every** selected sheet (in the `headerRow` property) and returns the object |
| `selectedSheet()` | The active sheet (`SpreadsheetApp.getActiveSheet()`), kept in the object after the first call |
| `selectedItems()` | An object of the active range of the active sheet: `{ sheet, range, startColumn, endColumn, startRow, endRow, value }`. `range` is the A1 notation; `startColumn` and `endColumn` are both the letter of the **first** column; `endRow` is the last row; `value` is the value of the top-left cell |
| `selectedItem(options = {})` | An object of the active cell: `{ sheet, range, column, row, value }`. Option `columnInNumber` (default `false`): `true` gives `column` as a number instead of a letter |

### Reading

| Method | Result |
|---|---|
| `get(options = {})` | `Sheets.Spreadsheets.get()` of the spreadsheet: the `Spreadsheet` resource, with `sheets` and `namedRanges` as `KArray`s. Options: `ranges` (default `null`; ranges resolved like [above](#ranges) on the `sheet` option); `sheet` (default the selected sheets; without `ranges`, the request is limited to these sheets; `null` reads every sheet); `fields` (default none; a `fields` string, or a builder from [`fields()`](#payload), built with `buildPayload()`). Every other key is passed to `Sheets.Spreadsheets.get()` as it is (e.g. `includeGridData`). Without `fields` and `ranges`, logs the warning `WARNING! Ini akan me-load semua data spreadsheet!` (`WARNING! This will load all the data of the spreadsheet!`) |
| `value(range, options = {})` | The value of one cell: the first cell of the first resolved range (`Sheets.Spreadsheets.Values.get()`), trimmed; `undefined` when it is empty or when the range is skipped (an unknown named range or header). Options: `vro` (default `MASTER.AsFormatted`; the value render option: `MASTER.AsFormatted`, `MASTER.AsUnformatted` or `MASTER.AsFormula`); `sheet` (default the first selected sheet; the sheet name). Every other key is passed to `Values.get()` (e.g. `dateTimeRenderOption`) |
| `values(ranges, options = {})` | The values of one or more ranges with `Sheets.Spreadsheets.Values.batchGet()`, trimmed. See [`values()`](#values) |
| `headers(options = {})` | A `KArray` of the header row of a sheet, after `unshiftCounts` empty strings, so that with the default the index is the column number (`headers()[1]` is column A). Options: `headerRow` (default the header row of the sheet, else `1`); `unshiftCounts` (default `1`; the number of `''` put first); `sheet` (default the first selected sheet). The row is kept in the global cache (6 hours) per spreadsheet, sheet and row: after changing the headers, call `resetCache()` (`delete()`, `insertAfter()`, `insertCell()` and `move()` already do) |
| `column(columnName, options = {})` | The column of one or more header names. One name gives a number (or a letter); two or more give an array. Throws `Kolom dengan judul <name> tidak ada pada sheet <sheet>. Spreadsheet: <id>` (`There is no column titled <name> in the sheet <sheet>. Spreadsheet: <id>`) when a name is not found. Options: `headerRow` (default the header row of the sheet, else `1`); `isLastHeader` (default `false`; `true` takes the last column with that name); `headerOrder` (default `1`; takes the n-th column with that name); `lastHeaders` (default `null`; more names, always searched as the last column with that name); `isLetter` (default `false`; `true` gives letters); `unshiftCounts` (default `1`; given to `headers()`: with `0`, column A is index `0` and is reported as not found); `withHeader` (default `false`; `true` returns a `KObject` with the name, in lower case then camel case, as key: `{ total: 5, unitPrice: 6 }`); `prefix` (default `''`; with `withHeader`, put before the key of the `columnName` names: `prefix: 'col'` → `colTotal`); `lastHeaderPrefix` (default `''`; the same for the `lastHeaders` names); `sheet` (default the first selected sheet). The option `assignKeyWith` is accepted but not used. With `withLog`, logs the headers and the result |
| `max(type, options = {})` | The number of columns (`MASTER.Column`) or rows (`MASTER.Row`) of the grid of a sheet. Another `type` gives `undefined`. Options: `isLetter` (default `false`; with `MASTER.Column`, `true` gives the column letter); `sheet` (default the first selected sheet). The sizes of the sheets selected at the first call are kept in the object |
| `timezone()` | The time zone of the spreadsheet (`'Asia/Jakarta'`), kept in the object |
| `namedRanges()` | The named ranges of the spreadsheet (a `KArray`, or `undefined` when there is none), kept in the object |
| `getVisibleRows(options = {})` | Reads which rows of the first sheet are hidden by the filter and returns a list of `[from, to]` pairs: one pair for every visible row, `[the first row of the hidden rows just before it, or 0, the row]`, then, when the sheet ends with hidden rows, `[the first of them, the last row]`. Options: `sheet` (default the selected sheets); `range` (default `null`; passed to `Sheets.Spreadsheets.get()` as an option named `range`, it does not limit the rows); `addition` (default `0`; added to every row number) |
| `search(startRowOrRow, startColumnOrColumn, searchValues, type, options = {})` | The row of a value. With `type` `MASTER.Row`, searches the column from the cell (`startColumnOrColumn` is a column number or a header name) down to the last row; with `MASTER.Column`, searches the row from the cell to the last column. Another `type` returns `defaultValue`. `searchValues` is one value or an array: they are tried in order until one is found. A value searches the first cell that contains it (`createTextFinder()`); `MASTER.NotEmpty` gives the row of the **last** cell that is not empty (`0` when every cell is empty); an empty value (`''`, `null`) gives the row **after** the last cell that is not empty. Returns the **row** number (`getRow()`), also with `MASTER.Column`, or `defaultValue` when nothing is found. Options: `sheet` (default the first selected sheet); `headerRow` (default the header row of the sheet, else `1`); `defaultValue` (default `0`); `matchEntire` (default `false`; the whole cell must match); `matchCase` (default `false`); `regex` (default `false`; the values are regular expressions); `includeFormula` (default `false`; also searches the formula text); and the options of [ranges](#ranges) (`endColumn`, `endRow`, `untilLastRow`, `untilLastColumn`, `isLastHeader`, `rowCount`, `columnCount`, `headerOrder`), but `MASTER.Column` sets `endColumn` to `0` and `MASTER.Row` sets `untilLastRow` to `true` (so it throws with `untilLastColumn`). Opens the spreadsheet with `SpreadsheetApp.openById()`. With `withLog`, logs the header row and `Hasil pencarian ke-<n>: <row>` (`Search result #<n>: <row>`) |

### Values

`values(ranges, options = {})` reads every range in one `batchGet` call. Every range is first filled with empty rows up to its number of rows (when its A1 notation has an end row); an empty range gives one empty row. When **one** of the string ranges already has a sheet name (`'Sheet1!A1:B2'`), none of them is resolved: they are sent as they are.

| Option | Default | Effect |
|---|---|---|
| `isAll` | `false` | `false`: every cell of every range in one flat list (one column per range is the usual use); with `fillEmpty`, an empty row gives `''`. `true`: rows (arrays of cells), joined as `stack` says |
| `stack` | `MASTER.Horizontal` | With `isAll`. `MASTER.Vertical`: the rows of the ranges one after the other. `MASTER.Horizontal`: the ranges side by side: row n is row n of every range joined. With `fillEmpty`, each range is filled with `''` up to its number of columns. A range without an end column (`'A2:4'`) is as wide as its longest row, or, with `assignKeyWith: MASTER.Header`, goes to the last header |
| `fillEmpty` | `true` | Fills the missing cells with `''` (see `isAll` and `stack`) |
| `vro` | `MASTER.AsFormatted` | The value render option: `MASTER.AsFormatted`, `MASTER.AsUnformatted` or `MASTER.AsFormula` |
| `notFiltered` | `false` | `true`: removes the rows hidden by the filter of the sheet of the first range (the n-th item is removed when the n-th row is hidden); an error while reading the hidden rows is ignored and nothing is removed. With `filterViewName`, removes the rows hidden by that filter view instead |
| `filterViewName` | `null` | With `notFiltered`: the name of a filter view. A row is hidden when a cell of a filtered column contains one of the hidden values of the view, or when the view has a visible background color and the red, green or blue of the cell differs (a missing component counts as `0`). Needs rows (`isAll: true`) |
| `withRows` | `false` | With `notFiltered`: returns `{ values, rows }`, where `rows` are the `[first, last]` row numbers of each group of visible rows |
| `dateFormat` | `''` | Formats the items that are `Date` objects with `KDate.format(dateFormat)`. The Sheets API returns strings, numbers and booleans, so this does not change the values read here |
| `assignKeyWith` | `null` | Returns a `KObject` instead of a list. `MASTER.Sheet`: one key per range, the sheet name; `MASTER.Range`: the A1 notation without the sheet (`'A1:B5'`); `MASTER.RangeAndSheet`: `'Sheet1!A1:B5'`. The value of a key is the flat list of the cells of the range, or its rows with `isAll`. `MASTER.Header`: one key per column, the header name in camel case (the header row of the first selected sheet, or the `headerRow` option of `[row, column, options]` ranges), and the value is the list of the cells of that column (one value when there is one row); needs rows (`isAll: true`) |
| `sheet` | the selected sheets | The sheets on which the ranges are resolved |

Every other key is passed to `Sheets.Spreadsheets.Values.batchGet()` (e.g. `majorDimension`, `dateTimeRenderOption`). When `options` is empty (`{}`), the object of the `valuesOption` property is used instead. With `withLog`, logs `Options: <options>`. The result goes through `trim()`; no value gives `[]`.

```js
const request = MASTER.createRequest(null, ['JAN', 'FEB'])
request.values('A2:A3')                                     // ['Ana', 'Budi', 'Cici', 'Dodi'] (JAN, then FEB)
request.values('A2:A3', { assignKeyWith: MASTER.Sheet })    // KObject { JAN: ['Ana', 'Budi'], FEB: ['Cici', 'Dodi'] }
MASTER.createRequest(null, 'JAN').values('A1:B10', { isAll: true, stack: MASTER.Vertical, notFiltered: true, withRows: true })
                                                            // { values: [[...], ...], rows: [[1, 2], [5, 10]] } (rows 3 and 4 are hidden)
```

### Sheets and structure

| Method | Result |
|---|---|
| `duplicateSheet(newName)` | **Runs at once.** Copies every selected sheet into the same spreadsheet (`Sheets.Spreadsheets.Sheets.copyTo()`), selects the copies, then renames them in one request. `newName` is a string when exactly one sheet is selected, or a function `(sheetName) => newName` called for each selected sheet: `duplicateSheet(name => name + ' copy')`. Throws before anything is copied when `newName` is a string and more than one sheet is selected, when two sheets get the same new name (`Nama baru <name> dipakai untuk lebih dari satu sheet.`, `The new name <name> is used for more than one sheet.`), or when another sheet already has that name (`Nama baru <name> sudah dipakai sheet lain.`, `The new name <name> is already used by another sheet.`); upper and lower case count as the same. When the rename itself fails, the copies stay selected under the names Sheets gave them (`Copy of ...`). Does nothing when no sheet is selected. Returns the object |
| `renameSheet(newName)` | **Runs at once.** Renames every selected sheet in one request (through temporary names when a new name is still used by another selected sheet, so names can be swapped), clears the global cache (`resetCache()`), then selects the sheets by their new names, so `renameSheet('New').setValues('A1', 1)` writes to `New`; their header rows (`headerRow` option, `setHeaderRow()`) move along. When the request fails, the selection keeps the old names. Values and ranges queued before the rename still use the old names: call `run()` first. `newName` is a string or a function `(sheetName) => newName`, with the same rules and errors as in `duplicateSheet()`, except that the names of the selected sheets may be used again. Does nothing when no sheet is selected. Returns the object |
| `changeSheetPosition(position)` | **Runs at once.** Moves the selected sheets to the **one-based** position `position`, in the order of the selection (the next sheets take the next positions). When `position` is too far to the right, they become the last sheets. Without a selected sheet, sends nothing. Returns the object |
| `placeSheetBefore(sheet)` | **Runs at once.** Reads the positions of the sheets, then moves the selected sheets before the sheet named `sheet` (a string or a number), in the order of the selection. `sheet` itself is not moved when it is selected. When it does not exist, logs `Sheet <sheet> tidak ada. SKIP.` (`Sheet <sheet> does not exist. SKIP.`) and moves nothing. Returns the object |
| `delete(type, options = {})` | Deletes on the selected sheets. `type`: `MASTER.Sheet` **runs at once** without retry (deletes the sheets, then `resetCache()`); `MASTER.Protection` queues deleting the protected ranges, logging `Menghapus proteksi <id>` (`Deleting the protection <id>`) for each one; `MASTER.Filter` queues clearing the basic filter, then also logs the message below; `MASTER.Row` / `MASTER.Column` **runs at once** without retry (deletes the rows or columns, then `resetCache()`). Options: `include` (default `null`; only these sheet names); `except` (default `null`; not these sheet names); `include` and `except` change the **selection of the object** too, and both together log `WARNING! Sintaks redundan. Pilih antara 'include' ataupun 'except'` (`WARNING! Redundant syntax. Choose either 'include' or 'except'`); `number` (default `null`; with `Row` / `Column`, one one-based number or `[first, last]`, both included); `key` (default `null`; with `Protection`, only the protections with this description); `range` (default `null`; with `Protection`, reads the protections of the sheets of these ranges). A `type` that is not one of these, or `Row` / `Column` without `number`, logs `Nomor baris belum didefinisikan atau tipe tidak valid. Skip` (`The row number is not defined or the type is not valid. Skip`) and does nothing more. Returns the object |
| `toggleView(type, view, options = {})` | Queues showing (`view` `true`) or hiding (`false`): `MASTER.Sheet` the selected sheets; `MASTER.Row` / `MASTER.Column` rows or columns of every selected sheet. Another `type` logs `Tipe <type> tidak valid. Proses hide diskip.` (`Type <type> is not valid. Hiding is skipped.`). Options: `columnOrRow` (default `null`; the first row or column, one-based; a column can be a **header name**, searched with `column()` in each sheet, which throws when it is not found; a string is never a column letter: use `getColumnNum('B')`; needed with `Row` / `Column`); `count` (default `1`; how many rows or columns); `except` (default `null`; with `Sheet`, sheet names that are not changed); for a header name: `headerRow` (default the header row of the sheet, else `1`), `headerOrder` (default `1`; takes the n-th column with that name) and `isLastHeader` (default `false`; `true` takes the last column with that name, and `headerOrder` is not used) |
| `insertAfter(columnOrRow, type, options = {})` | **Runs at once**, without retry. Inserts rows (`MASTER.Row`) or columns (`MASTER.Column`) after the one-based row or column `columnOrRow` (a column can be a **header name**, searched with `column()` in each sheet, which throws when it is not found; a string is never a column letter: use `getColumnNum('B')`) on every selected sheet, then `resetCache()`. Options: `count` (default `1`; how many); `inherit` (default `true`; the new ones take the format of the one before); for a header name: `headerRow` (default the header row of the sheet, else `1`), `headerOrder` (default `1`; takes the n-th column with that name) and `isLastHeader` (default `false`; `true` takes the last column with that name, and `headerOrder` is not used). Throws `Tipe <type> tidak valid` (`The type <type> is not valid`) for another `type`, and `Baris <row> tidak valid` (`The row <row> is not valid`) for a string row. Returns the object |
| `move(columnOrRow, type, to, options = {})` | **Runs at once**, without retry. Moves rows (`MASTER.Row`) or columns (`MASTER.Column`), then `resetCache()`. Requests queued before it are sent later, on `run()`, with the positions from before the move: call `run()` first. A **number** is a **zero-based** index; a string is a **header name**, searched with `column()` in each sheet, which throws when it is not found (never a column letter: use `getColumnIndex('B')`). `to` is the zero-based index of the destination, or a header name: the columns are put before that column. Positions are counted before the move. Options: `sheet` (default the selected sheets; an array of sheet names); `count` (default `1`; how many rows or columns); for a header name (`headerRow` for both names, the others for `columnOrRow`): `headerRow` (default the header row of the sheet, else `1`), `headerOrder` (default `1`; takes the n-th column with that name) and `isLastHeader` (default `false`; `true` takes the last column with that name, and `headerOrder` is not used); `toHeaderOrder` (default `1`) and `isToLastHeader` (default `false`): the same as `headerOrder` and `isLastHeader`, for a header name in `to`. Throws `Tipe <type> tidak valid` (`The type <type> is not valid`) for another `type`, and `Baris <row> tidak valid` (`The row <row> is not valid`) for a string row or `to`. Returns the object |
| `insertCell(range, type)` | **Runs at once**, without retry. Inserts empty cells at the range on the selected sheets and shifts the cells right (`MASTER.Column`) or down (`MASTER.Row`), then `resetCache()`. Logs the requests. Throws `Tipe belum didefinisikan` (`The type is not defined`) without `type` and `Tipe <type> tidak valid.` (`The type <type> is not valid.`) for another `type` |
| `resize(columns, sizeInPixel, options = {})` | Queues setting the width in pixels of the columns (one-based numbers or header names, one or an array; a string is split by `', '`; a header name is searched with `column()` in each sheet, which throws when it is not found) on every selected sheet. Options for a header name: `headerRow` (default the header row of the sheet, else `1`), `headerOrder` (default `1`; takes the n-th column with that name) and `isLastHeader` (default `false`; `true` takes the last column with that name, and `headerOrder` is not used) |
| `filter(ranges, column, criteria, options = {})` | Queues a basic filter on each resolved range. `column`: a header name or an array of them (searched with `column()` in each sheet, using the `headerRow` and `isLastHeader` of the range options; default header row: the one set for the selected sheets joined by `', '`, else `1`), or a column number or an array of them (one-based). `criteria`: a Sheets API `FilterCriteria` object, used for every column. Options: `resetFilter` (default `true`; queues clearing the basic filter of the sheet first); `headerRow` and `isLastHeader` (default those of the range options; used in place of them for `column`); `headerOrder` (default `1`; takes the n-th column with that name for `column`; the `headerOrder` of the range options is only for the range). Logs `Filter Range: <ranges>` |
| `copyEditorFrom(otherSpreadsheetName, options = {})` | **Runs at once** and returns nothing. Copies the permissions of the spreadsheet with that exact name (searched in Drive) to this spreadsheet, except the owner and the emails that already have access (logs `Skip (Akses sudah memadai): <email> [<role>]` (`Skip (access is already enough): <email> [<role>]`) for each), with one batch request to the Drive API, without notification email. Logs `Berhasil mensinkronkan email antar spreadsheet` (`Synced the emails between the spreadsheets`). Option `asViewer` (default `false`; `true` gives every email the role `reader`). Throws `copyRoles dibatalkan: sourceId="…", targetId="…"` (`copyRoles cancelled: …`) when an ID is empty and `Response code: <code>` with the detail when the batch request fails |

### Formatting

| Method | Result |
|---|---|
| `setValues(range, values, options = {})` | Queues writing values; see [below](#writing-values) |
| `alignHorizontal(range, alignment, options = {})` | Queues the horizontal alignment `MASTER.Left`, `MASTER.Center` or `MASTER.Right` on the range. Option `sheet` (default the selected sheets; an array of sheet names) |
| `setColor(range, color, type, options = {})` | Queues the text color (`MASTER.Text`) or the background color (`MASTER.Background`) of the range. `color`: a hex string (`'#ffd966'`, `'f00'`, converted with `toSheetsAPIColor()`) or a Sheets API `Color` object (`{ red, green, blue, alpha }`, values from `0` to `1`); `alpha` `1` is added when it is missing; an empty object `{}` removes the color. Option `sheet` (default the selected sheets; an array of sheet names). Another `type` logs `Tipe: <type> tidak valid. SKIP.` (`Type: <type> is not valid. SKIP.`) and queues nothing |
| `formatDate(range, format)` | Queues the date number format `format` (a Sheets pattern, e.g. `'dd/mm/yyyy'`) on the range of every selected sheet |
| `merge(range, type = MASTER.MergeAll)` | Queues merging every resolved range: `MASTER.MergeAll`, `MASTER.MergeVertically` (`'MERGE_COLUMNS'`) or `MASTER.MergeHorizontally` (`'MERGE_ROWS'`) |
| `unmerge(range)` | Queues unmerging every resolved range |
| `addConditionalFormatting(range, type, rule)` | Queues one conditional format rule per resolved range. `type`: `MASTER.BooleanRule` or `MASTER.GradientRule`; `rule`: the Sheets API `BooleanRule` or `GradientRule` object. The `ranges` of the rule is the `GridRange` object of the range |
| `autoFill(range)` | Queues an auto fill of the range on every selected sheet (`useAlternateSeries: false`): the cells are filled from the data already in the range |
| `replace(options = {})` | Queues a find and replace (like Ctrl+H). Options: `find` (default `''`; nothing is queued when it is empty); `replace` (default `''`); `range` (default `null`; without it, the whole sheets, or every sheet when `sheet` is `MASTER.All`); `matchEntire` (default `false`); `matchCase` (default `false`); `regex` (default `false`; `find` is a regular expression); `includeFormula` (default `false`; also searches the formulas); `sheet` (default the selected sheets); `except` (default `null`; sheet names left out). `regex` with `matchEntire` logs `Pemberitahuan: Variabel matchEntire Anda tidak akan digunakan karena Anda sudah memakai regex` (`Notice: your matchEntire option will not be used because you already use a regex`); `matchEntire` is still sent |
| `copyPaste(range, options = {})` | Queues copying the range of a source sheet to the target sheets. Options: `pasteType` (default `MASTER.PasteNormal`; also `PasteValues`, `PasteFormula`, `PasteFormat`, `PasteDataValidation`, `PasteConditionalFormatting`, `PasteNoBorders`); `sourceSheet` (the sheet to copy from; default the first selected sheet, or every selected sheet with `targetRange`); `targetSheet` (the sheets to paste into, a name or an array; default the other selected sheets, or every selected sheet with `targetRange` and without `sourceSheet`); `targetRange` (the range to paste into; default `null`: the same range as `range`). So with only `targetRange`, `range` is copied to `targetRange` within each selected sheet. When there are as many source as target ranges, they are paired in order; otherwise the source ranges are used again in turn. When the source and target sheets are the same, there is more than one source range (counted over all the sheets) and the counts differ, logs `Jumlah target range & sumber range tidak sama. SKIP.` (`Count of target range(s) and source range(s) is different. SKIP.`) and queues nothing. With header names in `range`, every selected sheet must have the header: a sheet without it is skipped as a source, and when only one source range is left, the `targetRange` of that sheet is filled from another sheet |

### Protection

| Method | Result |
|---|---|
| `protect(options = {})` | Queues protecting each resolved `range`, or every selected sheet as a whole. Options: `range` (default `null`; without it, the whole sheets); `unprotectedRange` (default `null`; ranges left editable inside the protected sheets, only without `range`); `description` (default `''`; the description of the protection); `editors` (default the email of the active user, `Session.getActiveUser().getEmail()`; one email or an array: who can edit; one without `@` is taken as a Gmail address, so `'budi'` becomes `'budi@gmail.com'`, and an address of another domain must be written in full); `deleteOldProtection` (default `true`; reads the protected ranges of the selected sheets once until the next `run()`, and queues deleting, before the new ones, the protections inside the new range, or the protections of the whole sheet). Logs `Mengunci range / sheet <range>` (`Locking the range / sheet <range>`) for each |
| `rangeProtection(description, action, options = {})` | Works on the protected ranges of the selected sheets whose description is `description` (an empty `description` means the ones without a description). `action`: `MASTER.Get` returns a `KArray` of them (`protectedRangeId`, `description`, `editors`, and `sheet`: the sheet title); `MASTER.Add` queues adding the `editors`; `MASTER.Update` queues replacing the editors with `editors`; `MASTER.Delete` queues removing the `editors`, or, without `editors`, deleting the protections (this reads the spreadsheet without `fields`, so `get()` logs its warning). Option `editors` (default `[]`; the emails to add, set or remove). Returns the object, except with `Get`. Selected sheets without protected ranges are skipped |

### Writing values

`setValues(range, values, options = {})` queues the values; `run()` writes them with `Sheets.Spreadsheets.Values.batchUpdate()`.

| `values` | Result |
|---|---|
| One value | Every cell of each resolved range: `setValues('A1:B2', 0)` → `[[0, 0], [0, 0]]`. An open range is filled up to the last row (`'A2:C'`) or the last column (`'A2:4'`) of the sheet that has content, see below |
| An array, one range | One row, written on every row of the range: `setValues('A1:B2', [1, 2])` → `[[1, 2], [1, 2]]` |
| An array, several ranges | Item n for range n, on every row of that range, the same in every sheet: `setValues(['A2', 'B2'], ['p', 'q'])` writes `p` in A2 and `q` in B2 of each selected sheet. A range skipped because its header does not exist does not shift the items of the others |
| A 2D array, one range | Written as it is |
| A 2D array, several ranges | Item n for range n, the same in every sheet: a 2D item as it is, a row on every row of the range |
| A function | Called once per resolved range with `(sheetName, startColumnLetter, startRow)`. It returns a 2D array (written as it is), an array (one row, on every row of the range) or one value (every cell) |

A `formula()` object (`KFormula`) inside `values` is replaced by the result of its `build()` method. The size of a range comes from its A1 notation: a range without an end row (`'A2:C'`) goes to the last row of the sheet with content (`getLastRow()`), and one without an end column (`'A2:4'`) to the last column with content (`getLastColumn()`), with at least one row or column; both open the spreadsheet with `SpreadsheetApp.openById()`. The empty rows and columns after them are not filled. Several ranges means an array of strings, of `[row, column, options]` arrays, or of objects. Options: the options of the resolved ranges, `sheet` (default the selected sheets), `except` (default `null`; sheet names left out), `includeInvalid` (default `false`; `true` keeps the skipped ranges), `withoutSheet` (default `false`; `true` sends the ranges without sheet name); and `isRaw` (default `false`), which is read but not used: call `inputAsRaw()`. Throws `Jumlah value dan range yang dimasukkan sebagai parameter tidak sama.` (`The number of values and ranges given as parameters is not the same.`) when `range` is an array of strings, `values` is a 2D array, and their lengths are not the same.

| Method | Result |
|---|---|
| `empty(ranges, options = {})` | Queues clearing the values of the ranges (`Values.batchClear()`, the format stays). Options: `sheet` (default the selected sheets); `except` (default `null`; sheet names left out); `includeInvalid` (default `false`; `true` keeps the skipped ranges); `withoutSheet` (default `false`; `true` sends the ranges without sheet name) |
| `append(range, values, options = {})` | **Runs at once** and returns nothing. Appends the 2D array `values` after the table of the first resolved range (`Values.append()`). Options: `isRaw` (default `false`; `true` sends the values as `RAW`, otherwise `USER_ENTERED`); `overwrite` (default `false`; `true` writes over the rows after the table (`OVERWRITE`), otherwise inserts rows (`INSERT_ROWS`)); `sheet`, `except`, `includeInvalid`, `withoutSheet` (as in `empty()`) |
| `updateDate(date)` | Queues `date.year` in row 1 and `date.month` in row 2 of the **last column** of every selected sheet. `date` is a `KDate` (`MASTER.initDate()`) |
| `inputAsRaw()` | The values of `run()` are sent as `RAW` (not parsed by Sheets: `'=A1'` stays text) instead of `USER_ENTERED`. Returns the object |
| `moveFocus(to)` | Selects the range `to` (resolved on the active sheet) in the active sheet. Returns the object |

### Running the requests

| Method | Result |
|---|---|
| `run(...params)` | Sends the queues, in this order: removes the invalid items (empty objects, and ranges to clear that are not strings); clears the ranges of `empty()` (`Values.batchClear()`); sends the requests (`Sheets.Spreadsheets.batchUpdate()`, with retry) and the value updates (`Values.batchUpdate()`), the requests first, or the values first when the property `updateValueFirst` is `true`. Each queue is sent in batches of `batch` and emptied, so the object can be used again. After every batch of requests, calls `afterRun(remaining, ...params)`. Logs `Mengeksekusi <n> request` (`Executing <n> request`), `Kurang <n> request lagi.` (`Remaining: <n> more request(s).`), then `Berhasil mengeksekusi <total> request pada spreadsheet <spreadsheet>` (`Executed <total> request(s) on the spreadsheet <spreadsheet>`) or `Request kosong, tidak ada yang perlu dieksekusi` (`No request, nothing to execute`). Then runs `grant()` when it was called. Returns the `responses` property: the replies of every request sent by this object |
| `addRequests(...requests)` | Adds Sheets API `Request` objects (one, several, or arrays of them; flattened) to the queue. Returns the object |
| `batchUpdate(options = {})` | **Runs at once** (not queued): `Sheets.Spreadsheets.batchUpdate()` with the requests, retried with `retry()`, and returns the response. Options: `requests` (default `[]`); `attempts` (default `3`); `withoutRetry` (default the `withoutRetry` option of the object; `true` tries once). Every other key is sent in the request body (`includeSpreadsheetInResponse`, `responseRanges`, ...); a `spreadsheetId` key is sent there too, it does not choose the spreadsheet. With `withLog`, logs the requests. Throws `Tidak ada request yang dikirim. Objek 'requests' kosong` (`No request was sent. The 'requests' object is empty`) when `requests` is empty |
| `grant(range = null)` | Marks the `IMPORTRANGE` permissions to grant at the end of `run()`; returns the object. Without `range`, `run()` finds every formula with `IMPORTRANGE` in the spreadsheet and takes the spreadsheet IDs (or URLs) of their first argument; with `range`, the cells of those ranges are the source spreadsheet IDs. For each source, `run()` posts to the `addimportrangepermissions` URL of Google Sheets with the OAuth token of the script (`UrlFetchApp`), logs one line per source (the ID, and the response code and content when it fails), then `grantAllImportrange selesai — Berhasil: <n>, Gagal: <n>, Total: <n>` (`grantAllImportrange done — Succeeded: <n>, Failed: <n>, Total: <n>`). No source logs `Tidak ditemukan IMPORTRANGE dalam file ini.` (`No IMPORTRANGE found in this file.`) |
| `toGridRange(sheet, range)` | A Sheets API `GridRange` of a range. `sheet`: a sheet name or a sheet ID; `range`: an A1 string, or a range resolved on that sheet. Throws `Anda lupa mencantumkan sheet id` (`You forgot to give the sheet id`) when `sheet` is `null` |

The methods `processRange()`, `processSheet()`, `processEdit()`, `processRequest()`, `addValueRequests()`, `addEmptyValueRequests()`, `deleteInvalidRequest()` and `isRangesAnArray()` are internal helpers.

### Properties

| Property | Content |
|---|---|
| `spreadsheet` | The first argument of `createRequest()` (or the ID of the active spreadsheet) |
| `spreadsheetId` | The ID of the spreadsheet |
| `sheet` | A `KArray` of the names of the selected sheets |
| `sheetId` | A `KObject` `{ sheetName: sheetId }` of every sheet of the spreadsheet |
| `headerRow` | A `KObject` `{ sheetName: headerRow }` |
| `requests` / `valueRequests` / `emptyValueRequests` | The queues: the requests, the value updates and the ranges to clear |
| `customRequests` | The extra jobs of `run()` (`grant`) |
| `responses` | The replies of the requests sent by `run()` |
| `batch` / `withoutRetry` / `withLog` / `afterRun` | The options of `createRequest()` |
| `vio` | The value input option of `run()`: `'USER_ENTERED'`, or `'RAW'` after `inputAsRaw()` |
| `valuesOption` | The options used by `values()` when it gets an empty options object (default `{}`) |
| `updateValueFirst` | Default `false`; `true` makes `run()` send the value updates before the requests |
| `cache` | What the object keeps: the active sheet, the time zone, the named ranges, the sizes and the headers of the sheets |

### Other functions

| Function | Result |
|---|---|
| `createRequest(spreadsheetIdOrTitle = null, sheet = null, options = {})` | A new `SpreadsheetManipulation`; see [above](#creating-createrequestspreadsheetidortitle--null-sheet--null-options--) |
| `isSheetProtection(gridRange)` | `true` when the `GridRange` has none of `startRowIndex`, `startColumnIndex`, `endRowIndex` and `endColumnIndex`, so it covers the whole sheet |
| `spreadsheet` (a `var`) | The advanced service `Sheets.Spreadsheets` |

The constants used by `createRequest()` are listed in [Constants](#constants).

## Payload

`fields()` builds the `fields` parameter of the Sheets API (the parts of the response to return) with methods, and `buildPayload()` turns it, an array or a `KObject` into the `fields` string. The builder is experimental.

```js
const fields = MASTER.fields().sheets().protectedRange().id().description().then().properties().title()

MASTER.buildPayload(fields)                       // 'sheets(protectedRanges(protectedRangeId,description),properties(title))'
MASTER.createRequest(null, MASTER.All).get({ fields }) // get() builds it itself

MASTER.buildPayload(['properties.title', 'namedRanges']) // 'properties.title,namedRanges'
MASTER.buildPayload(MASTER.initObject({ sheets: MASTER.initObject({ properties: ['title', 'sheetId'] }) }))
                                                  // 'sheets(properties(title,sheetId))'
```

| Function | Result |
|---|---|
| `buildPayload(payload)` | The `fields` string. A builder from `fields()`: its whole chain, from `sheets`. A `KObject`: `key(content)` for each key, joined by `','`, where the content (a `KObject` or an array) is built the same way; any key works, also one named like a `KObject` member (`map`, `keys`, `get`, ...). An array: its items joined by `','`, a `KObject` item built first. A plain object or a string as a value is not supported (it throws a `TypeError`) |
| `fields()` | A new builder. Its method `sheets()` starts the `sheets` part |

Methods of the builder:

| Method | Result |
|---|---|
| `sheets()` | The `sheets` part. Has `properties()` and `protectedRange()` |
| `properties()` | The `properties` part of `sheets`. Has `title()` (adds `title`) and `then()` |
| `protectedRange()` | The `protectedRanges` part of `sheets`. Has `id()` (adds `protectedRangeId`), `description()` (adds `description`), `range()` (adds `range`), `editors()` (adds `editors(users)`) and `then()` |
| `then()` | Closes the part and returns the `sheets` part, to add another part: `.protectedRange().id().then().properties().title()` |

The methods of a part return the part, so they can be chained. A finished chain is given to `buildPayload()` or as the `fields` option of `get()`.

## Range

`editRange()` reads a range in A1 notation (with or without a sheet name) and returns a `KRange`, whose methods give its columns, its rows and its `GridRange` for the Sheets API. `toA1Notation()` does the opposite:

```js
const range = MASTER.editRange('Sheet1!B2:D10')

range.sheet                                  // 'Sheet1'
range.partialRange                           // ['B2', 'D10']
range.column()                               // 2           (one-based)
range.column({ withLastColumn: true })       // [2, 4]
range.column({ isLetter: true })             // 'B'
range.column({ zeroBased: true })            // 1
range.columnCount()                          // 3
range.row()                                  // 2
range.row({ withLastRow: true })             // [2, 10]
range.rowCount()                             // 9
range.toGrid(0)                              // { sheetId: 0, startColumnIndex: 1, endColumnIndex: 4, startRowIndex: 1, endRowIndex: 10 }

MASTER.editRange('A2:C').rowCount()      // Infinity
MASTER.editRange('A2:4').columnCount()   // Infinity
MASTER.editRange('A2:C').toGrid(0)                        // { sheetId: 0, startColumnIndex: 0, endColumnIndex: 3, startRowIndex: 1 }

MASTER.toA1Notation('Sheet 1', { startColumnIndex: 1, endColumnIndex: 4, startRowIndex: 1, endRowIndex: 10 }) // "'Sheet 1'!B2:D10"
MASTER.toA1Notation('MEI', { startColumnIndex: 1, endColumnIndex: 2, startRowIndex: 1, endRowIndex: 2 })      // 'MEI!B2'
MASTER.toA1Notation('Data', { startColumnIndex: 0, endColumnIndex: 3 })                                       // 'Data!A:C'
```

The column letters are read only in **upper case** at the start of each part (`/^[A-Z]+/`), and the row number only at the end of each part (`/[0-9]+$/`): `'b2'` has no column (`column()` → `undefined`). A part without a row number gives `NaN` in `row()`.

| Function | Result |
|---|---|
| `editRange(a1N)` | A new `KRange` of the A1 notation `a1N` (`'B2'`, `'B2:D10'`, `'A:C'`, `'2:5'`, `'Sheet1!B2:D10'`). Nothing is checked: an invalid notation gives `undefined` / `NaN` in the methods below |
| `toA1Notation(sheet, gridRange)` | The A1 notation of a `GridRange` of the Sheets API. Logs the `gridRange` and then the notation without the sheet with `Logger.log()`. The start cell is the letter of `startColumnIndex + 1` and the number `startRowIndex + 1`; the end cell is the letter of `endColumnIndex` and the number `endRowIndex` (both exclusive in the API, so they are the last column / row). A missing key is left out: `{ startColumnIndex: 0, endColumnIndex: 3 }` → `'A:C'`, `{ startRowIndex: 1 }` → `'2'`. When the start and end cells are the same, one cell is written (`'B2'`, not `'B2:B2'`); when one of them is empty, only the other one. A `sheet` that has any character other than `a-z` / `A-Z` (a space, a digit, …) is put between single quotes (`'Sheet 1'`, `'Sheet1'`), otherwise not (`MEI`). With an empty `sheet`, the result starts with `!` (`'!B2:D10'`) and an empty `gridRange` gives `''`; a `sheet` with an empty `gridRange` gives `'Data!'`. An `endColumnIndex` of `0` throws the error of [`getColumnLetter()`](#column) |

A `KRange` has these properties, set when it is created:

| Property | Result |
|---|---|
| `a1N` | The A1 notation as it was given |
| `withSheet` | Whether `a1N` has a `!` (a sheet name) |
| `sheet` | The text before the `!`, as it is (quotes are kept: `"'MEI 2026'!B2"` → `"'MEI 2026'"`), or `''` without a sheet |
| `partialRange` | The range without the sheet, split by `:`: `['B2', 'D10']`, or one item for one cell (`['B2']`) |

| Method | Result |
|---|---|
| `column({ withLastColumn = false, zeroBased = false, isLetter = false })` | The column of the first part of the range, as a **one-based** number (`'B2:D10'` → `2`). Options: `withLastColumn` (default `false`): `true` gives an array with the column of every part, `[2, 4]` (`[2]` for one cell); `zeroBased` (default `false`): `true` subtracts `1` from every number (`'B2'` → `1`), it does nothing with `isLetter`; `isLetter` (default `false`): `true` gives the letter instead of the number (`'B'`, or `['B', 'D']` with `withLastColumn`). A part without a column letter gives `undefined` |
| `columnCount()` | The number of columns: the absolute difference between the last and the first column, plus `1` (`'B2:D10'` → `3`, `'D2:B10'` → `3`). Gives `1` when the range has one part (`'B2'`), and `Infinity` when the first or the last part has no column letter (`'B2:4'`, `'2:5'`) |
| `row({ withLastRow = false })` | The row number of the first part (`'B2:D10'` → `2`). Option `withLastRow` (default `false`): `true` gives an array with the row of every part, `[2, 10]`. A part without a row number gives `NaN` (`'A:C'` → `NaN`) |
| `rowCount()` | The number of rows: the absolute difference between the last and the first row, plus `1` (`'B2:D10'` → `9`). Gives `1` when the range has one part (`'B2'`), and `Infinity` when the first or the last part has no row number (`'A2:C'`, `'A:C'`) |
| `toGrid(sheetId)` | A `GridRange` object for the Sheets API, made without any call: `{ sheetId, startColumnIndex, endColumnIndex, startRowIndex, endRowIndex }` (zero-based starts, exclusive ends). The sheet name in `a1N` is not used. A key is left out when the range has no such limit: `'A:C'` → `{ sheetId, startColumnIndex: 0, endColumnIndex: 3 }`, `'2:5'` → `{ sheetId, startRowIndex: 1, endRowIndex: 5 }`, `'A2:C'` has no `endRowIndex`, `'B2:4'` has no `endColumnIndex`. One cell gives a range of one cell (`'B2'` → `startColumnIndex: 1, endColumnIndex: 2, startRowIndex: 1, endRowIndex: 2`). Throws `Anda lupa mencantumkan sheet id` (`You forgot to give the sheet id`) when `sheetId` is `null`; a missing `sheetId` (`undefined`) does not throw and gives `sheetId: undefined` |

## Column

Converts between the column numbers (one-based) and the column letters of a sheet:

```js
MASTER.getColumnLetter(28)    // 'AB'
MASTER.getColumnLetter(26)    // 'Z'
MASTER.getColumnLetter(703)   // 'AAA'
MASTER.getColumnLetter('AB')  // 'AB'  (a string is returned as it is)
MASTER.getColumnNum('AB')     // 28
MASTER.getColumnNum('ab')     // 28
MASTER.getColumnIndex('AB')   // 27   (zero-based)
```

| Function | Result |
|---|---|
| `getColumnLetter(columnNumber)` | The letter of a one-based column number: `1` → `'A'`, `27` → `'AA'`, `28` → `'AB'`. A decimal number is rounded down first (`28.9` → `'AB'`). A string is returned as it is, without any check. Throws `Parameter tidak valid: Input harus berupa bilangan bulat lebih besar dari 0.` (`Invalid parameter: the input must be an integer greater than 0.`) when the value is not a number or is lower than `1` after rounding down (`0`, `0.5`, `-3`, `null`). `NaN` does not throw and gives `''` |
| `getColumnNum(columnLetter)` | The one-based number of a column letter, in upper or lower case: `'A'` → `1`, `'AB'` → `28`. `''` gives `0`. Nothing is checked: a character that is not a letter gives a meaningless number |
| `getColumnIndex(columnLetter)` | `getColumnNum(columnLetter) - 1`: the zero-based index (`'A'` → `0`, `'AB'` → `27`), e.g. for a `GridRange` or an array of a row |

## Spreadsheet date and color

`toSpreadsheetDate()` gives the date serial number of a spreadsheet; `toSheetsAPIColor()` gives a color for the payloads of the Sheets API:

```js
MASTER.toSpreadsheetDate('2026-07-01')                            // 46204
MASTER.toSpreadsheetDate(new Date('2026-07-01T12:00:00Z'))        // 46204.5
MASTER.toSpreadsheetDate(new Date('2026-07-01T12:00:00Z'), true)  // 46204

MASTER.toSheetsAPIColor('#336699')  // { red: 0.2, green: 0.4, blue: 0.6 }
MASTER.toSheetsAPIColor('f00')      // { red: 1, green: 0, blue: 0 }
```

| Function | Result |
|---|---|
| `toSpreadsheetDate(input, dateOnly = typeof input === 'string' && input.length === 10)` | The number of days from 30 December 1899 (midnight UTC) to `input`, the date serial number of a spreadsheet. `input` is a `Date` or a date string (read with `new Date()`). `dateOnly` is `true` by default only for a string of 10 characters (`'2026-07-01'`): then `'T00:00:00Z'` is added to the string (midnight UTC) and the result is rounded down to a whole number. Otherwise the result keeps the time as a fraction of a day, counted in UTC (`12:00 UTC` → `.5`). `dateOnly: true` with a `Date` rounds it down; with a string that already has a time (`'2026-07-01T06:00:00Z'`) the string becomes invalid and the result is `NaN`. An unreadable string gives `NaN`; nothing throws |
| `toSheetsAPIColor(color)` | A `Color` object of the Sheets API, `{ red, green, blue }`, every part from `0` to `1` (the byte divided by `255`), from a hex color with or without `#` (every `#` is removed). Three characters are doubled first (`'f00'` → `'ff0000'`). The text is read with `parseInt(color, 16)` without any check: a value that is not hex gives `{ red: 0, green: 0, blue: 0 }` (`'xyz'`), and with more than six characters only the last six count |

## Formula

`formula()` returns a `KFormula`, a small builder of spreadsheet formulas. The formula is kept in `payload` without `=`; `toString()` gives it with `=`, so it can be put in a template string or passed to `setFormula()`:

```js
MASTER.formula().date(2026, 7, 1).toString()                          // '=DATE(2026, 7, 1)'
`${MASTER.formula().date({ year: 2026, month: 'JULI', date: 1 })}`    // '=DATE(2026, 7, 1)'
MASTER.formula().date(2026, 'JUL', 1).payload                         // 'DATE(2026, 7, 1)'
MASTER.formula().set('SUM(A1:A3)').toString()                         // '=SUM(A1:A3)'
MASTER.formula().toString()                                           // '='

sheet.getRange('B2').setFormula(MASTER.formula().date(2026, 7, 1).toString())
```

| Function | Result |
|---|---|
| `formula()` | A new `KFormula` with an empty `payload` (`''`) |

| Member | Result |
|---|---|
| `payload` | The formula without `=` (a property) |
| `date(...data)` | A **new** `KFormula` whose payload is `DATE(year, month, date)` (the one-based month), from a date read with j-kompact's `initDate(...data)` in the time zone of the script. `data` is one of: nothing (today); `year, month, date?` (the month is one-based, a number, a numeric string or a month name such as `'JULI'` / `'JUL'`; a missing day is `1`); one number (a **timestamp** in milliseconds, not a year); a date string (`new Date(string)`); a `Date` or a `KDate`; or an object `{ year, month, date }`, where `year` (default: the current year), `month` (default: the current month; one-based, a number or a month name) and `date` (default: today's day of the month) can each be left out. The `KFormula` it is called on is not changed |
| `set(newPayload)` | A **new** `KFormula` whose payload is `newPayload` (written without `=`). The `KFormula` it is called on is not changed |
| `toString()` | `'=' + payload`: `'=DATE(2026, 7, 1)'`. An empty payload gives `'='` |
| `build()` | The formula with `=`, the same as `toString()` (used by `setValues()`) |

## Events and session

`getEventDetail()` turns the event object of an `onEdit(e)` trigger into a plain object and logs the edit; `me()` gives the email of the user who runs the script:

```js
function onEdit(e) {
  const detail = MASTER.getEventDetail(e)
  // logs: Range: Sheet1!B2
  //       Value: 10
  //       Edited by: user@example.com
  detail // { sheet: 'Sheet1', range: 'Sheet1!B2', column: 2, row: 2, user: 'user@example.com', value: '10', oldValue: '5' }

  MASTER.getEventDetail(e, { columnInLetter: true }).column  // 'B'
  MASTER.getRemoteEventDetail(e).spreadsheetId               // the ID of the spreadsheet of the event
}

MASTER.me() // 'user@example.com'
```

| Function | Result |
|---|---|
| `getEventDetail(e, { columnInLetter = false })` | A plain object of the edit event `e`, which must have `range`, `user`, `value` and `oldValue`: `sheet` (the name of the sheet of `e.range`), `range` (`'<sheet>!<A1 notation>'`, the sheet name without quotes), `column` (the first column of `e.range`, one-based), `row` (its first row), `user` (`e.user.getEmail()`), `value` (`e.value`) and `oldValue` (`e.oldValue`), as they are in `e`. Option `columnInLetter` (default `false`): `true` gives `column` as a letter (`'B'`) with [`getColumnLetter()`](#column). Before returning, it logs one line with j-kompact's `log()`: `Range: <sheet>!<A1 notation>`, `Value: <value>` and `Edited by: <email>`, each on its own line |
| `getRemoteEventDetail(e, { columnInLetter = false })` | The object of `getEventDetail(e, { columnInLetter })` (with the same log), with the key `spreadsheetId` first: the ID of the spreadsheet `e.source` (`e.source.getId()`). Option `columnInLetter` (default `false`): the same as in `getEventDetail()` |
| `me()` | The email of the user who runs the script, as `Session.getActiveUser().getEmail()` returns it |

## UI

Toasts, alerts and HTML dialogs of the spreadsheet the script is bound to. `ui()`, `Button()` and `ButtonSet()` give the `Ui` of `SpreadsheetApp` and its enums:

```js
MASTER.toast('Done')                          // a toast with the message 'Done'
MASTER.toast('Saved 12 rows', 'Import', 5)    // message, title, seconds

MASTER.alert({ status: 'ok' })                // shows '{"status":"ok"}'
MASTER.alert([[1, 2], [3, 4]], { title: 'Values' })
// shows: [
//        	[1,2],
//        [3,4]
//        	]

const answer = MASTER.alert('Delete the rows?', { buttonSet: MASTER.ButtonSet().YES_NO, title: 'Confirm' })
if (answer === MASTER.Button().YES) deleteRows()

// Invoice.html can read <?= customer ?>, <?= total ?> and <?= isPrintMode ?>
MASTER.show(HtmlService.createTemplateFromFile('Invoice'), { customer: 'Ana', total: 150000 }, { isPrint: true, width: 800, height: 600 })
const html = MASTER.templating(HtmlService.createTemplateFromFile('Report'), ['a', 'b']) // the template reads <?= data ?>
```

| Function | Result |
|---|---|
| `toast(...params)` | `SpreadsheetApp.getActiveSpreadsheet().toast(...params)`: the arguments are those of `Spreadsheet.toast()` of Apps Script, in that order: the message, then optionally the title, then optionally the number of seconds it stays (strings or numbers). Returns nothing |
| `show(template, data, { isPrint = false, title = '', width = 100, height = 100 })` | Fills an `HtmlTemplate`, evaluates it and shows it in a modal dialog. When `data` is a plain object (or a `KObject`, see `isObject()`), every key becomes a property of the template (`<?= customer ?>`); any other value (an array, a string, `undefined`) is put in `template.data`. `template.isPrintMode` is always set to `isPrint`. Options: `isPrint` (default `false`): `true` makes the title of the dialog `Proses Cetak Berjalan...` (`Printing...` in English) and `title` is not used; `title` (default `''`): the title of the dialog when `isPrint` is `false`; `width` (default `100`) and `height` (default `100`): the size of the dialog in pixels (`setWidth()` / `setHeight()`). Returns nothing |
| `templating(template, data = null)` | Fills an `HtmlTemplate` like `show()` (the keys of a plain object as properties, any other value in `template.data`) and returns `template.evaluate()`, an `HtmlOutput`, without showing it. A falsy `data` (`null`, `0`, `''`, `false`) is not set. `isPrintMode` is not set |
| `alert(content, { buttonSet = ButtonSet().OK, title = '' })` | Shows an alert dialog and returns the `Button` the user clicked (compare it with `Button().OK`, `Button().YES`, …). A `content` that is not a string is written with `JSON.stringify()`. When the text has both `[` and `]`, line breaks are added for 2D arrays: `[[` → `[`, a new line, a tab and `[`; `],[` → `],`, a new line and `[`; `]]` → `]`, a new line, a tab and `]`. Options: `buttonSet` (default `ButtonSet().OK`): the buttons of the dialog, a value of `ButtonSet()` (`OK`, `OK_CANCEL`, `YES_NO`, `YES_NO_CANCEL`); `title` (default `''`): the title of the dialog |
| `ui()` | `SpreadsheetApp.getUi()` |
| `Button()` | `SpreadsheetApp.getUi().Button`: the enum of the buttons, for the result of `alert()` |
| `ButtonSet()` | `SpreadsheetApp.getUi().ButtonSet`: the enum of the button sets, for the option `buttonSet` of `alert()` |

## Drive

These functions find Google Drive folders and files with the advanced Drive service (API v3), in My Drive, in the files shared with you and in shared drives. The ids found by `getFolderIdFromPath()` and `getFileIdByName()` are kept in the [cache](#cache) for 6 hours, so a file that is moved, renamed or deleted keeps its old id until the cache expires or `resetCache()` is called:

```js
MASTER.getFolderIdFromPath('/Finance/2026')                          // '1AbC...' (the id of the folder 2026)
MASTER.getFolderIdFromPath('/Finance/2026', { isSharedAccount: true, withLog: false })
MASTER.getFolderIdFromPath('/Finance/Missing')                       // null

MASTER.getFileIdByName('Sales 2026')                                 // '1XyZ...' (a Google Sheets file)
MASTER.getFileIdByName('Sales 2026', MimeType.GOOGLE_DOCS, { folderPath: '/Finance/2026' })
MASTER.getFileIdByName('Draft', MASTER.Spreadsheet, { folderId: '1AbC...', notRequiredToFound: true }) // null when there is none

MASTER.getFileIdsIn('/Finance/2026')                                 // KArray ['1XyZ...', '1Pqr...']
MASTER.getFileIdsIn('/Finance/2026', { withName: true })             // KObject { 'Sales 2026': '1XyZ...', 'Costs 2026': '1Pqr...' }
MASTER.getFileIdsIn('1AbC...', { ownedBy: 'ana@example.com' })       // the items of a folder id owned by Ana
```

Drive searches every drive (`supportsAllDrives` and `includeItemsFromAllDrives`) and never the trash. When several items match, Drive's first one is taken.

| Function | Result |
|---|---|
| `getFolderIdFromPath(path, options = {})` | The id of the folder at `path`: folder names separated by `/` (`'/Finance/2026'`; empty parts are skipped). Each folder is looked for by its exact name, as a folder inside the previous one. Options: `isSharedAccount` (default `false`: the first folder must be in the root of My Drive; `true`: the first folder is looked for anywhere you can see it, e.g. shared with you), `withLog` (default `true`: logs `Function: getFolderIdFromPath` with the value of `isSharedAccount`, the query of each folder and the result; `false` logs nothing). Returns `null` for a path without folder names (`'/'`) and when a folder is not found: each Drive call is tried 3 times (logging `Retry 1/3: …` with the error, waiting 3 then 6 seconds), then the id becomes `null`, so the following folders are not found either (and are each tried 3 times too). Does not throw. A found id is cached under the path; a `null` is searched again on the next call |
| `getFileIdByName(name, type = Spreadsheet, options = {})` | The id of the file whose name is exactly `name` and whose MIME type is `type` (default [`Spreadsheet`](#constants), Google Sheets; any `MimeType` value, e.g. `MimeType.GOOGLE_DOCS`). Options: `folderId` (default `''`: the file must be directly in this folder; wins over `folderPath`), `folderPath` (default `''`: a path for `getFolderIdFromPath()`, called with `isSharedAccount` and with its own `withLog` default `true`; when that folder is not found the file is searched in all of Drive), `isSharedAccount` (default `false`; only passed to `getFolderIdFromPath()`), `withLog` (default `true`: logs `Function: getFileIdByName` with the query, then the result; `false` logs nothing), `notRequiredToFound` (default `false`; `true` returns `null` instead of throwing when no file is found). Without `folderId` and `folderPath` the file is searched in all of Drive. A failing Drive call is tried 3 times (waiting 2 then 4 seconds). No file found: throws `Drive.Files.list return undefined` (`Drive.Files.list return null` after 3 failed calls), after logging `Function: getFileIdByName`, the error and its stack. A found id is cached under `folderPath + name`: `type` and `folderId` are not part of that key, so another call with the same name and `folderPath` returns the cached id even for another type or folder |
| `getFileIdsIn(path, options = {})` | The ids of everything directly in a folder, not in the trash: files of any type and subfolders. A `path` with a `/` is a path for `getFolderIdFromPath()` (`'/Finance/2026'`); a `path` without `/` is a folder id, so a folder name alone must be written `'/Finance'`. Options: `ownedBy` (default `null`; an email: only the items owned by that account), `withName` (default `false`; `true` returns a `KObject` of name → id, where the last of two items with the same name wins), `isSharedAccount` (default `false`) and `withLog` (default `true`), both only passed to `getFolderIdFromPath()`. Returns a `KArray` of ids, or that `KObject` with `withName`. Only the first page of Drive results is read (`nextPageToken` is not followed). Not cached. When the folder of the path is not found, the query is sent for the folder id `null`. When the Drive call fails 3 times (waiting 2 then 4 seconds), logs `Function: getFilesIn`, the error and its stack, then throws |

## Permissions

`syncRoles()` gives the people who can open one Drive file access to another file, for example the editors of a template to its copy:

```js
MASTER.syncRoles('1SourceId...', '1TargetId...')        // every editor of the source becomes an editor of the target
MASTER.syncRoles('1SourceId...', '1TargetId...', true)  // every person is added as a viewer
// log: 'Berhasil mensinkronkan email antar spreadsheet'
```

| Function | Result |
|---|---|
| `syncRoles(spreadsheetSourceId, spreadsheetTargetId, asViewer = false)` | Copies the permissions of the source file to the target file (any Drive file id, shared drives included), without notification emails. Every permission of the source except the owner is added to the target as a `user` permission of its email, with the same role (`writer`, `commenter`, `reader`, ...; `reader` when it has none), or with `reader` for everyone when `asViewer` is `true`. A permission without an email (`anyone`, `domain`) is sent as a `user` permission without an email. All permissions go in one batch request to the Drive API (`UrlFetchApp`, with the OAuth token of the script). Throws `copyRoles dibatalkan: sourceId="…", targetId="…"` (`copyRoles cancelled: sourceId="…", targetId="…"`) when an id is empty. When the batch answers 200, logs `Berhasil mensinkronkan email antar spreadsheet` (`Synced the emails between the spreadsheets`); otherwise throws `Response code: <code>` and `Detail: <response body>`. Only the answer of the whole batch is checked, not the answer of each permission. It is meant to skip the emails that already have access to the target (logging `Skip (Akses sudah memadai): <email> [<role>]` (`Skip (access is already enough): …`)), but the permissions of the target are read with their email only, without their role, so no email is skipped and every permission is sent again. When the source has no permission to copy, nothing is sent and nothing is logged. Returns nothing |

## Web app responses

For the `doGet(e)` and `doPost(e)` functions of a web app: the request body is read as JSON and the answer is written as JSON. Apps Script always answers with the HTTP status 200, so the code is a field of the body:

```js
function doPost(e) {
  try {
    const payload = MASTER.getPayload(e)                    // { name: 'Ana', qty: 2 }
    return MASTER.successResponse({ saved: payload.qty })   // {"code":200,"data":{"saved":2}}
  } catch (err) {
    return MASTER.failResponse(err.message, 400)            // {"code":400,"error":"..."}
  }
}

function doGet() {
  return MASTER.response({ status: 'ok' })                  // {"status":"ok"}
}
```

| Function | Result |
|---|---|
| `response(jsonResponse)` | A `TextOutput` of `JSON.stringify(jsonResponse)` with the MIME type JSON, to return from `doGet` / `doPost`. Give a plain object: a `KObject` is written with all its fields (see `toString()` in j-kompact) |
| `successResponse(data)` | `response({ code: 200, data })` |
| `failResponse(errorMessage, code = 500)` | `response({ code, error: errorMessage })` |
| `getPayload(e)` | `JSON.parse(e.postData.contents)`: the body of a POST request sent as JSON. Throws a `SyntaxError` when the body is not valid JSON, and a `TypeError` when the event has no `postData` (e.g. in `doGet`) |

## Storage

`initStorage()` wraps a store of `PropertiesService` (`getScriptProperties()`, `getUserProperties()` or `getDocumentProperties()`) in a `Storage`. Every value is saved as JSON and read back with `JSON.parse`, so numbers, booleans, arrays and objects keep their type. The methods that change the store return the `Storage`, so they can be chained:

```js
const storage = MASTER.initStorage(PropertiesService.getScriptProperties())

storage.set('lastRow', 120).set(['owner', 'tags'], ['ana@example.com', ['a', 'b']])
storage.get('lastRow')                // 120
storage.get('tags')                   // KArray ['a', 'b']
storage.get('lastRow', 'owner')       // KObject { lastRow: 120, owner: 'ana@example.com' }
storage.get('missing')                // null
storage.get<number>('lastRow')        // TypeScript: number | null
storage.add('tags', 'c')              // tags: ['a', 'b', 'c']
storage.add('config', { mode: 'daily' }, { defaultWrapAs: MASTER.object }) // config: { config: { mode: 'daily' } }
storage.set(MASTER.initObject({ a: 1, b: 2 }))   // a: 1, b: 2
storage.delete('owner', ['tags'])
storage.deleteAll()
```

| Method | Result |
|---|---|
| `storage` | The `Properties` store given to `initStorage()` |
| `localData` | `undefined` until `get()` is called with several keys, then the `KObject` that this `get()` returned. `set()` (and so `add()`) also writes into it with `localData.set(keys, values)` (the rules of `KObject.set()` in j-kompact); `delete()` and `deleteAll()` do not change it |
| `get(...keys)` | Reads properties, given one by one or in arrays (nested arrays are flattened; a string is not split). Each value is read with `JSON.parse`: a missing key gives `null`, and a value that is not valid JSON (e.g. written by hand without quotes) throws a `SyntaxError`. One key: its value, where a plain object becomes a `KObject` and an array a `KArray`; anything else as it is. Several keys: a `KObject` of key → value, whose values stay plain objects and arrays; this `KObject` is also kept in `localData`. In TypeScript the type of the value can be given (`get<number>('lastRow')` → `number \| null`, `get<number>('a', 'b')` → `KObject<number \| null>`); it is not checked when the script runs. Keys given in one array (`get(keys.values())`) are typed as several keys, with the value type taken from the variable: `/** @type {KObject<string>} */ datas = storage.get(keys.values())`. An array made at run time that turns out to hold one key still gives its value, and an empty one `undefined`, although the type says `KObject` |
| `set(keys, values = null)` | Saves values with `JSON.stringify`, then returns the `Storage`. `keys` can be: one key with its value (`set('lastRow', 120)`; without a value `null` is saved); an array of keys with an array of values in the same order (`set(['a', 'b'], [1, 2])`), which throws `Panjang keys dan values tidak sama.` (`keys and values do not have the same length.`) when the lengths differ; or a `KObject` (every entry is saved). A plain object throws a `TypeError` (`keys.forEach is not a function`): wrap it with `MASTER.initObject()`. An array of keys without values saves each key with its index (`set(['a', 'b'])` saves `a = 0` and `b = 1`). A string of keys is not split. When `localData` exists, `localData.set(keys, values)` is called first |
| `add(keys, values, options = {})` | Adds values to what is stored, then saves everything with `set()` and returns the `Storage`. `keys`: one key, a string of keys separated by `', '` (`'a, b'`) or an array. `values`: one value per key, in the same order; a string or a value that is not an array is put in an array first, so for one key `add('tags', 'c')` and `add('tags', ['c'])` are the same, and an array as one value is written `add('tags', [['c', 'd']])`. Option `defaultWrapAs` (default `null`; `MASTER.object` or `MASTER.array`). For each key: when **one** key is given and its stored value is an array, the value is pushed to it (`[1]` + `2` → `[1, 2]`; `[['x']]` pushes `['x']` as one item). Otherwise the stored value is replaced: by the new value, or by `{ [key]: value }` with `defaultWrapAs: object`. Because the values are saved through `KObject.set()`, an array value keeps only its **first** item: `defaultWrapAs: array` saves the value itself, and `add('n', [[1, 2]])` on a key that is not an array saves `1`. With several keys, stored arrays and objects are replaced too, not added to. With one key whose stored value is an object, that object is taken as the list of current values: the key is saved with the new value (not merged) and every key of the stored object is also saved as a property of its own |
| `delete(...keys)` | Removes the properties, given one by one or in arrays (nested arrays are flattened). Returns the `Storage` |
| `deleteAll()` | Removes every property of the store. Returns the `Storage` |

| Function | Result |
|---|---|
| `initStorage(storage)` | A new `Storage` of a `Properties` store (`PropertiesService.getScriptProperties()`, `getUserProperties()` or `getDocumentProperties()`) |

## Cache

kompact-auto keeps what it finds in one cache object of four groups: `headers` (the headers of sheets read by `createRequest()`), `folderIds` (`getFolderIdFromPath()`, by path), `fileIds` (`getFileIdByName()`, by folder path + name) and `sheetIds` (the sheet ids of each spreadsheet, read by `createRequest()`). The cache is kept in memory during the run (`globalThis._appCache`) and in the script cache (`CacheService.getScriptCache()`) under the key `MASTER_APP_CACHE`, so the next runs read it until it expires:

```js
MASTER.getGlobalCache()
// { headers: {}, folderIds: { '/Finance/2026': '1AbC...' }, fileIds: { 'Sales 2026': '1XyZ...' }, sheetIds: {} }
MASTER.addToGlobalCache('fileIds', 'Sales 2026', '1XyZ...', 1)   // saved for 1 hour
MASTER.resetCache()       // the next getFileIdByName('Sales 2026') asks Drive again
```

| Function | Result |
|---|---|
| `getGlobalCache()` | The cache object of the run. On the first call of a run it is read from the script cache (`JSON.parse`), or is a new `{ headers: {}, folderIds: {}, fileIds: {}, sheetIds: {} }` when the script cache has none (not saved yet). Later calls return the same object: changing it directly changes it only in memory, until the next `addToGlobalCache()` saves the whole object |
| `addToGlobalCache(type, cacheKey, value, duration = 6)` | Sets `cache[type][cacheKey] = value`, then saves the whole cache as JSON in the script cache for `duration` hours (`duration * 3600` seconds; Apps Script keeps a cache entry at most 6 hours and refuses a value over 100 KB). Every save renews the expiration of the whole cache. `type` is `'headers'`, `'folderIds'`, `'fileIds'` or `'sheetIds'`; another type throws a `TypeError`. Returns nothing |
| `resetCache()` | Removes `MASTER_APP_CACHE` from the script cache and empties the cache of the run (the four groups become `{}`). Returns nothing |

## j-kompact

The `JS-*` files contain [j-kompact](https://jsr.io/@jund-fauz/j-kompact@0.20.0) 0.20.0: `initArray`, `initObject`, `initDate`, `initString`, the comparison and math functions, `log` and the other helpers, called on the library (`MASTER.initArray([3, 1, 2])`). Their documentation is at [jsr.io/@jund-fauz/j-kompact@0.20.0](https://jsr.io/@jund-fauz/j-kompact@0.20.0). The messages of j-kompact and kompact-auto follow `setLanguage()` of j-kompact (Indonesian by default).

The values of a `KObject` (from `column()` with `withHeader`, `values()` with `assignKeyWith`, `getFileIdsIn()` with `withName`, `initStorage().get()`, ...) are read with `get()` or from `object`; since j-kompact 0.12.0 the keys are not properties:

```js
const columns = request.column(['Total', 'Unit Price'], { withHeader: true })
columns.get('unitPrice')    // 6
columns.object.unitPrice    // 6
columns.unitPrice           // undefined
```

kompact-auto changes one thing: `initString()` returns the `KString` of kompact-auto, which has every method of the `KString` of j-kompact plus `searchFile()`:

```js
MASTER.initString('Sales 2026').searchFile()       // '1XyZ...'
MASTER.initString('nama lengkap').toCamelCase()    // 'namaLengkap'
```

| Method | Result |
|---|---|
| `searchFile()` | `getFileIdByName(text)`: the id of the Google Sheets file named exactly like the text, with every default of [`getFileIdByName()`](#drive): searched in all of Drive, logged, cached, and throws `Drive.Files.list return undefined` when there is no such file |

| Function | Result |
|---|---|
| `initString(value)` | A new `KString` of kompact-auto of `String(value)` |

## Connection test

`test()` shows that the library is added to the project and can be called:

```js
MASTER.test()   // log: 'MASTER STATUS: Connected' and a check mark
```

| Function | Result |
|---|---|
| `test()` | Logs `MASTER STATUS: Connected` followed by a check mark with `Logger.log()`. Returns nothing |

## Constants

The constants are `var`s of the library: `MASTER.Daily`, `MASTER.AsFormula`, ... Most of them are values for the object that `createRequest()` returns. The constants of j-kompact (`array`, `object`, `kArray`, `kObject`, `Ascending`, `Descending`, `And`, `Or`, `Monthly`) are there too, see [j-kompact](#j-kompact); `array` / `object` are the values of the `defaultWrapAs` option of `Storage.add()`, and `Monthly` is also a sheet of `createRequest()` (the sheets named with the short month names).

| Constant | Value | Used by |
|---|---|---|
| `ui()` / `Button()` / `ButtonSet()` | Functions: `SpreadsheetApp.getUi()` / `ui().Button` / `ui().ButtonSet` | `alert()` (default `buttonSet: ButtonSet().OK`) and `show()`; compare the answer of `alert()` with `MASTER.Button().YES`. `SpreadsheetApp.getUi()` throws where Apps Script has no user interface (e.g. a time trigger) |
| `RangeProt` / `SheetProt` | `SpreadsheetApp.ProtectionType.RANGE` / `SpreadsheetApp.ProtectionType.SHEET` | Not used by the library: for `getProtections(type)` of `SpreadsheetApp` |
| `Spreadsheet` / `Folder` | `MimeType.GOOGLE_SHEETS` (`'application/vnd.google-apps.spreadsheet'`) / `MimeType.FOLDER` (`'application/vnd.google-apps.folder'`) | The `type` of `getFileIdByName()` (default `Spreadsheet`) / the folders of `getFolderIdFromPath()` |
| `Daily` / `DailyHelper` / `Active` / `All` | `'DAILY'` / `'DAILY_HELPER'` / `'ACTIVE'` / `'ALL'` | The sheet of `createRequest()` and `selectSheet()`: `Daily` = the sheets `'1'` to `'31'`, `DailyHelper` = `'H1'` to `'H31'`, `Active` = the active sheet, `All` = every sheet of the spreadsheet. `All` as the `sheet` option of `replace()` replaces in every sheet |
| `Horizontal` / `Vertical` | `'horizontal'` / `'vertical'` | The `stack` option of `values()` (default `Horizontal`) |
| `Left` / `Center` / `Right` | `'LEFT'` / `'CENTER'` / `'RIGHT'` | The `alignment` of `alignHorizontal()` |
| `Sheet` / `Row` / `Column` / `Protection` / `Filter` | `'SHEET'` / `'ROWS'` / `'COLUMNS'` / `'PROTECTION'` / `'FILTER'` | The `type` of `delete()` (all five), of `toggleView()` (`Sheet`, `Row`, `Column`) and of `max()`, `search()`, `insertAfter()`, `move()` and `insertCell()` (`Row`, `Column`) |
| `Header` / `Range` / `RangeAndSheet` | `'HEADER'` / `'RANGE'` / `'RANGE&SHEET'` | With `Sheet`: the `assignKeyWith` option of `values()` and `column()` |
| `NotEmpty` | `'#NOT_EMPTY#'` | A search value of `search()`: the last cell that is not empty |
| `Text` / `Background` | `'TEXT'` / `'BACKGROUND'` | The `type` of `setColor()` |
| `BooleanRule` / `GradientRule` | `'booleanRule'` / `'gradientRule'` | The `type` of `addConditionalFormatting()` |
| `Regex.Daily` | `/^([1-9]\|[12][0-9]\|3[01])$/` | Not used by the library: a day number from 1 to 31 |
| `Regex.ColumnLetter.WithNumber` / `Regex.ColumnLetter.WithoutNumber` | `/^[A-Z]+\d+/` / `/^[A-Z]+/` | `WithoutNumber`: `column()` of `editRange()`. `WithNumber` is not used by the library |
| `Regex.RowNumber` | `/[0-9]+$/` | `row()` and `rowCount()` of `editRange()` |
| `Regex.Importrange.SpreadsheetId` / `Regex.Importrange.Range` | `/(IMPORTRANGE\s*\(\s*["'])([^"']*)(["']\s*,)/gi` / `/(IMPORTRANGE\s*\(\s*["'][^"']*["']\s*,\s*["'])([^"']*)(["']\s*\))/gi` | `SpreadsheetId`: `run()` after `grant()`, to find the spreadsheets of `IMPORTRANGE` formulas. `Range` is not used by the library |
| `Regex.Invoice` | `/^[a-zA-Z]+[-_]\d+/` | Not used by the library: letters, `-` or `_`, then digits (`'INV-001'`) |
| `Regex.AllCharacterWithoutFormula` | `'(?s)^[^=].*'` (a string) | Not used by the library: a text that does not start with `=` |
| `AsFormatted` / `AsUnformatted` / `AsFormula` | `'FORMATTED_VALUE'` / `'UNFORMATTED_VALUE'` / `'FORMULA'` | The `vro` option (value render option) of `value()` and `values()` (default `AsFormatted`) |
| `Raw` / `UserEntered` | `'RAW'` / `'USER_ENTERED'` | The value input option: `UserEntered` by default, `Raw` after `inputAsRaw()` and with the `isRaw` option of `append()` |
| `InsertRows` / `Overwrite` | `'INSERT_ROWS'` / `'OVERWRITE'` | The insert data option of `append()`: `Overwrite` with the option `overwrite: true`, otherwise `InsertRows` |
| `PasteNormal` / `PasteValues` / `PasteFormat` / `PasteFormula` / `PasteDataValidation` / `PasteConditionalFormatting` / `PasteNoBorders` | `'PASTE_NORMAL'` / `'PASTE_VALUES'` / `'PASTE_FORMAT'` / `'PASTE_FORMULA'` / `'PASTE_DATA_VALIDATION'` / `'PASTE_CONDITIONAL_FORMATTING'` / `'PASTE_NO_BORDERS'` | The `pasteType` option of `copyPaste()` (default `PasteNormal`) |
| `MergeAll` / `MergeVertically` / `MergeHorizontally` | `'MERGE_ALL'` / `'MERGE_COLUMNS'` / `'MERGE_ROWS'` | The `type` of `merge()` (default `MergeAll`) |
| `White` | `{ red: 1, green: 1, blue: 1 }` | Not used by the library: white as a `Color` of the Sheets API |
| `DateBefore` / `DateAfter` / `DateOnOrBefore` / `DateOnOrAfter` / `DateEq` / `DateNotEq` / `DateBetween` / `DateNotBetween` / `DateIsValid` | `'DATE_BEFORE'` / `'DATE_AFTER'` / `'DATE_ON_OR_BEFORE'` / `'DATE_ON_OR_AFTER'` / `'DATE_EQ'` / `'DATE_NOT_EQ'` / `'DATE_BETWEEN'` / `'DATE_NOT_BETWEEN'` / `'DATE_IS_VALID'` | Not used by the library: the `type` of a `BooleanCondition` of the Sheets API, e.g. in the `criteria` of `filter()` or the rule of `addConditionalFormatting()` |
| `NumberGreater` / `NumberGreaterThanOrEqual` / `NumberLess` / `NumberLessThanOrEqual` / `NumberEq` / `NumberNotEq` / `NumberBetween` / `NumberNotBetween` | `'NUMBER_GREATER'` / `'NUMBER_GREATER_THAN_OR_EQUAL'` / `'NUMBER_LESS'` / `'NUMBER_LESS_THAN_OR_EQUAL'` / `'NUMBER_EQ'` / `'NUMBER_NOT_EQ'` / `'NUMBER_BETWEEN'` / `'NUMBER_NOT_BETWEEN'` | Same as the date conditions |
| `TextContains` / `TextNotContains` / `TextStartsWith` / `TextEndsWith` / `TextEq` / `TextIsValidEmail` / `TextIsValidUrl` | `'TEXT_CONTAINS'` / `'TEXT_NOT_CONTAINS'` / `'TEXT_STARTS_WITH'` / `'TEXT_ENDS_WITH'` / `'TEXT_EQ'` / `'TEXT_IS_VALID_EMAIL'` / `'TEXT_IS_VALID_URL'` | Same as the date conditions |
| `Blank` / `NotBlank` / `BooleanExpression` / `OneOfList` / `OneOfRange` / `NotOneOfList` / `NotOneOfRange` / `CustomFormula` | `'BLANK'` / `'NOT_BLANK'` / `'BOOLEAN_EXPRESSION'` / `'ONE_OF_LIST'` / `'ONE_OF_RANGE'` / `'NOT_ONE_OF_LIST'` / `'NOT_ONE_OF_RANGE'` / `'CUSTOM_FORMULA'` | Same as the date conditions |
| `Tomorrow` / `Today` / `Yesterday` / `PastWeek` / `PastMonth` / `PastYear` | `'TOMORROW'` / `'TODAY'` / `'YESTERDAY'` / `'PAST_WEEK'` / `'PAST_MONTH'` / `'PAST_YEAR'` | Not used by the library: the `relativeDate` of a `ConditionValue` of the Sheets API |
| `InvalidValues` | `['#REF', '#ERROR!', 'Loading...', '#VALUE!']` | Not used by the library: error and loading values of a spreadsheet cell, to compare with |
| `Get` / `Add` / `Update` / `Delete` | `'Get'` / `'Add'` / `'Update'` / `'Delete'` | The `action` of `rangeProtection()` |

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
| `DS-Get Fields` | `buildPayload`: payloads for the Sheets API |
| `DS-Range` | `editRange`, `toA`: ranges and A1 notation |
| `DS-Request Builder` | `createRequest`: builds and sends Sheets API batch requests |
| `DS-Session` | `me`: the active user |
| `DS-UI` | `toast`, `alert`, `show`, `templating`: dialogs and HTML templates |
| `F-Drive` | `getFolderIdFromPath`, `getFileIdByName`, `getFileIdsIn`: Drive files and folders |
| `F-Permission` | `syncRoles`: copies the permissions of a file |
| `GAS-API` | `response`, `successResponse`, `failResponse`, `getPayload`: web app responses |
| `GAS-Storage` | `initStorage`: script and user properties |
| `0_Big` | [big.js](https://github.com/MikeMcl/big.js), copied as it is: exact decimal numbers, used by `sum({ needPrecision: true })` of a `KArray` or `KObject` |
| `JS-*` | The j-kompact utilities; `initString` adds `searchFile()` (the Drive ID of a file name) |
| `T-Connection` | `test`: checks that the library is connected |
| `Z Type` | Constants: request types, Sheets API options, filter conditions, `Regex`, ... |

## Reporting issues

Found a bug, have an idea, or spotted a mistake in the docs? [Open an issue](https://github.com/jund-fauz/kompact-auto/issues/new).

Before opening one:

1. Search the [existing issues](https://github.com/jund-fauz/kompact-auto/issues?q=is%3Aissue) to avoid duplicates.
2. Check that the problem still happens with the latest commit of `main`.
3. For a bug, include the smallest code snippet that reproduces it and the full error message.

Issues can be written in English or Bahasa Indonesia.

## Development

This section is for working on kompact-auto itself.

```bash
git clone https://github.com/jund-fauz/kompact-auto.git
cd kompact-auto
bun install
bun run test       # the tests that need no Google service (Vitest)
bun run typecheck  # the types of src/ and tests/
bun run build      # the Apps Script files in dist/
bun run test:gas   # after the build: no type in dist/ became any and no overload got lost (TypeScript 7 and 5.9)
bun run build:live # after the build: dist.live/, the library plus the live tests
bun run test:live  # runs the live tests in the test project (needs UJI_URL and UJI_TOKEN)
```

The source is TypeScript in `src/`. `bun run build` downloads the source of the installed j-kompact version from JSR and builds both into one folder of Apps Script files. A folder in `src/` gives its files the prefix set in `PREFIX_OF` of `scripts/build-gas.ts` (`src/Spreadsheet/Range/Range.ts` becomes `DS-Range.js`); files directly in `src/` or in `src/Etc/` keep their name. The files of a folder listed in `MERGED_FOLDERS` become one file named after that folder (`src/Spreadsheet/API/Request Builder/*.ts` becomes `DS-Request Builder.js`).

| GitHub Action | Runs |
|---|---|
| `push-gas.yml` | On a push to `main` that changes the source: the checks, the build, `clasp push` to the Apps Script project (no version is created: versions are made by hand). Needs the `GAS_SCRIPT_ID` and `CLASPRC_JSON` (a `.clasprc.json` from `clasp login`) secrets. After the push, the `live` job pushes the same commit to the test project and runs the live tests there. A failed case makes the run red and is listed in its summary, but the push has already happened. A newer run stops the live tests of an older one, whose summary then shows the cases finished so far; the push itself is never stopped. Needs the `GAS_TEST_SCRIPT_ID`, `UJI_URL` and `UJI_TOKEN` secrets |

### Live tests

Everything that calls Google (Sheets, Drive, properties) is tested in Apps Script against a real spreadsheet, not against an imitation of the API. The cases are in `tests/live/`; they are never part of `dist/`.

To run them by hand, push `dist.live/` to a standalone Apps Script project used only for tests, and run `ujiSemua()` in its editor. Run it again while the log ends with `BELUM SELESAI`: Apps Script stops a run after 6 minutes, so each run continues where the last one stopped. The results are in the `HASIL` sheet of a test spreadsheet, which is created on the first run: `LULUS` (passed), `GAGAL` (failed), `BATASAN` (a known limitation) or `DILEWATI` (skipped, with the reason).

| Script Property of the test project | Use |
|---|---|
| `UJI_SPREADSHEET_ID` | The test spreadsheet. Empty: created once and saved here. Its `HASIL` sheet is cleared at every start |
| `UJI_EMAIL_KEDUA` | The email of a second account, for `copyEditorFrom()`. Empty: those cases are skipped |

GitHub Actions starts the tests through a small web app in a second project, which uses the test project as a library in development mode. It always runs the code pushed last, so it is deployed once:

1. Create two standalone projects at [script.new](https://script.new): the test project and the runner.
2. Run `bun run build && bun run build:live`. Put `{"scriptId":"<test project>","rootDir":"."}` in `dist.live/.clasp.json`, then run `bunx @google/clasp push --force` in `dist.live/`.
3. In the test project, run `ujiSemua()` once and accept the permissions. Then choose **Deploy > New deployment > Library**: a library needs one saved version.
4. In the runner, paste `tests/live/runner/Kode.js` and `tests/live/runner/appsscript.json` (show the manifest in **Project Settings**), with the script ID of the test project as `libraryId`. Add the Script Property `UJI_TOKEN` with a long random text.
5. In the runner, run `mintaIzin()` once and accept the permissions. Then choose **Deploy > New deployment > Web app**, executed as you, with access for anyone. Requests without the token are refused.
6. Add the GitHub secrets `GAS_TEST_SCRIPT_ID` (the test project), `CLASPRC_TEST_JSON` (a `.clasprc.json` from an account that can edit the test project), `UJI_URL` (the web app URL that ends in `/exec`) and `UJI_TOKEN` (the same text as in the runner).

## AI-assisted development

This library is developed with AI assistance (for tests, documentation and some bug fixes). All changes are reviewed and maintained by the author, and the library is released under the [MPL-2.0](LICENSE) license.
