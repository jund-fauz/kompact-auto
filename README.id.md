# kompact-auto

[![License](https://img.shields.io/badge/license-MPL--2.0-blue)](LICENSE)
[![Google Apps Script](https://img.shields.io/badge/Google%20Apps%20Script-library-4285F4?logo=googleappsscript&logoColor=white)](#instalasi)

[English](README.md) | Bahasa Indonesia

Library Google Apps Script untuk otomatisasi Google Sheets dan Google Drive: batch request Sheets API, range dan kolom, formula, file dan izin Drive, penyimpanan script, respons web app, dialog UI, dan caching. Utilitas JavaScript-nya (`initArray`, `initObject`, `initDate`, perbandingan, matematika, logging) berasal dari [j-kompact](https://jsr.io/@jund-fauz/j-kompact).

Berjalan di Google Apps Script (runtime V8) sebagai library yang kamu build sendiri lalu taruh di project Apps Script-mu: lihat [Instalasi](#instalasi).

## Kenapa

Otomatisasi spreadsheet terus mengulang pekerjaan Apps Script yang sama: mencari file di Drive, mengubah nomor kolom jadi huruf, mengirim sekumpulan perubahan ke Sheets API.

Sebelumnya, dengan Apps Script biasa:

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

Sesudahnya, dengan kompact-auto (identifier `MASTER`):

```js
MASTER.getFileIdByName('Sales 2026')  // ID spreadsheet-nya: lewat Drive API, dicoba ulang, di-cache selama script berjalan
MASTER.getColumnLetter(28)            // 'AB'
```

- [Latar belakang](#latar-belakang)
- [Instalasi](#instalasi)
- [Request Builder](#request-builder)
- [Payload](#payload)
- [Range](#range)
- [Kolom](#kolom)
- [Tanggal dan warna spreadsheet](#tanggal-dan-warna-spreadsheet)
- [Formula](#formula)
- [Event dan sesi](#event-dan-sesi)
- [UI](#ui)
- [Drive](#drive)
- [Izin](#izin)
- [Respons web app](#respons-web-app)
- [Penyimpanan](#penyimpanan)
- [Cache](#cache)
- [j-kompact](#j-kompact)
- [Tes koneksi](#tes-koneksi)
- [Konstanta](#konstanta)
- [File](#file)
- [Melaporkan issue](#melaporkan-issue)
- [Pengembangan](#pengembangan)
- [Pengembangan dengan bantuan AI](#pengembangan-dengan-bantuan-ai)

## Latar belakang

kompact-auto adalah library Google Apps Script yang saya pakai untuk otomatisasi spreadsheet dan Drive. Bagian JavaScript umumnya (pengolahan array, object, string, dan tanggal) dipisah menjadi [j-kompact](https://jsr.io/@jund-fauz/j-kompact), package yang juga berjalan di luar Apps Script. kompact-auto menyimpan bagian yang butuh Apps Script (`SpreadsheetApp`, `DriveApp`, Sheets API dan Drive API, `PropertiesService`, `CacheService`, `HtmlService`) dan menyertakan j-kompact di build-nya, jadi satu library memberi keduanya.

Keputusan desain:

- **Satu file per kategori.** File hasil build memakai prefix yang menunjukkan platformnya (`DS-`, `F-`, `GAS-`, `JS-`), seperti file di project Apps Script. Lihat [File](#file).
- **Source TypeScript, hasil Apps Script biasa.** Ditulis dengan TypeScript lalu di-build menjadi file Apps Script tanpa module, dengan tipe ditulis sebagai JSDoc.
- **j-kompact di dalamnya.** Build mengunduh source j-kompact versi yang terpasang dari JSR lalu menaruh function-nya di file `JS-`.

Cakupan: library ini hanya berisi tooling generik. Tidak ada aturan bisnis, data, atau kredensial dari project mana pun yang memakainya.

Linimasa (dari riwayat git): repository dibuat 2026-06-11, dibangun ulang dengan TypeScript dan j-kompact pada 2026-12-20.

## Instalasi

Belum ada project Apps Script kompact-auto yang publik: build sendiri lalu taruh di project Apps Script-mu.

1. Pasang [Bun](https://bun.sh), lalu build library-nya:

   ```bash
   git clone https://github.com/jund-fauz/kompact-auto.git
   cd kompact-auto
   bun install
   bun run build      # membuat dist/*.js dan dist/appsscript.json
   ```

2. Buat project baru di [script.google.com](https://script.google.com) (**New project**), beri nama mis. `kompact-auto`, lalu salin script ID-nya dari **Project Settings**.
3. Push hasil build ke project itu dengan [clasp](https://github.com/google/clasp). Aktifkan dulu Apps Script API di [script.google.com/home/usersettings](https://script.google.com/home/usersettings).

   ```bash
   bunx @google/clasp login
   cd dist
   echo '{"scriptId":"<script ID-mu>","rootDir":"."}' > .clasp.json
   bunx @google/clasp push --force
   ```

4. Di project itu, klik **Deploy → New deployment**, pilih tipe **Library**, lalu deploy: ini membuat versi yang bisa dipilih project lain.
5. Di project Apps Script yang memakai library ini, klik `+` di samping **Libraries** pada editor, tempel script ID dari langkah 2, klik **Look up**, pilih versinya, lalu isi identifier, mis. `MASTER`.

Untuk update, pull repository-nya, jalankan lagi `bun run build` dan `clasp push --force`, lalu buat versi baru.

```js
function main() {
  MASTER.test()                                   // mencatat bahwa library sudah tersambung
  const fileId = MASTER.getFileIdByName('Report')
  const names = MASTER.initArray(['Ana', 'Budi', 'Ana'], { unique: true })
  MASTER.toast(names.readableJoin())              // 'Ana dan Budi'
}
```

Library Apps Script hanya mengekspos function dan `var` di top-level, bukan class-nya: pakai function `init*` dan `create*` (`MASTER.initArray(...)`, `MASTER.createRequest(...)`), bukan class-nya (`MASTER.KArray.init(...)` tidak jalan).

Project harus memakai **runtime V8**. Library ini memakai advanced service **Drive** (v3) dan **Sheets** (v4); `appsscript.json` hasil build sudah mengaktifkannya.

## Request Builder

`createRequest()` mengembalikan `SpreadsheetManipulation`: object yang membaca spreadsheet lewat Sheets API (advanced service **Sheets**) dan mengumpulkan perubahan sebagai request. Kebanyakan method hanya **mengantrekan** request lalu mengembalikan object-nya, jadi bisa dirangkai; `run()` mengirim semua request yang diantrekan secara bertahap (batch). Beberapa method langsung jalan: itu disebutkan di tabel di bawah.

```js
function main() {
  const request = MASTER.createRequest('Sales Report 2026', 'JAN', { withLog: false })

  request.column('Total')                // 5 (nomor kolom header 'Total' di baris 1)
  request.column(['Name', 'Total'], { isLetter: true }) // ['B', 'E']
  request.value('B2')                    // 'Ana' (satu cell, sudah di-trim)
  request.values('B2:B4')                // ['Ana', 'Budi', 'Cici'] (semua cell, rata)
  request.values([2, 'Name', { endColumn: 'Total', untilLastRow: true }], { isAll: true, stack: MASTER.Vertical })
                                         // [['Ana', ..., 150000], ['Budi', ..., 98000], ...] (baris)
  request.search(2, 'Name', 'Budi', MASTER.Row) // 3 (baris cell 'Budi' pertama di kolom 'Name')

  request
    .setValues('F1', 'Checked')          // diantrekan
    .setColor('A1:F1', '#ffd966', MASTER.Background)
    .resize('A', 200)
    .protect({ range: 'A1:F1', description: 'Header' })
    .run()                               // mengirim request yang diantrekan, mengembalikan balasannya
}
```

Library Apps Script hanya mengekspos `function` dan `var` di top-level: panggil `MASTER.createRequest(...)`, bukan class `SpreadsheetManipulation`. Method di bawah ini adalah method object yang dikembalikan `createRequest()`.

Method yang punya opsi membacanya dari object yang dikirim sebagai argumen **terakhir**. Semua key boleh tidak diisi; tabel menyebutkan default setiap key.

### Membuat: `createRequest(spreadsheetIdOrTitle = null, sheet = null, options = {})`

| Argumen | Hasil |
|---|---|
| `spreadsheetIdOrTitle` | `null`: spreadsheet yang aktif (`SpreadsheetApp.getActiveSpreadsheet().getId()`; di project tanpa spreadsheet aktif, panggilan ini yang gagal lebih dulu). String yang **mengandung spasi** adalah nama lengkap file Google Sheets, dicari di Drive dengan `getFileIdByName()` (error fungsi itu dilempar kalau tidak ada file dengan nama itu). String tanpa spasi dipakai sebagai ID spreadsheet |
| `sheet` | Sheet yang dikerjakan, dikirim ke [`selectSheet()`](#memilih-sheet). `null` memilih nama pengganti `'INITIALIZATION'`, yang bukan sheet sungguhan: panggil `selectSheet()` sebelum method yang memakai sheet terpilih |

| Opsi | Default | Efek |
|---|---|---|
| `requests` | `null` | Request (object `Request` Sheets API) yang sudah ada di antrean `run()`. `null` mulai dengan antrean kosong |
| `valueRequests` | `null` | Update value (object `{ range, values }`) yang sudah ada di antrean `run()`. `null` mulai dengan antrean kosong |
| `customRequests` | `null` | Object berisi pekerjaan tambahan untuk `run()`; `null` jadi `{}`. `run()` hanya mengenal key `grant` (lihat [`grant()`](#menjalankan-request)) |
| `except` | `null` | Nama sheet yang dikeluarkan dari pilihan, dikirim ke `selectSheet()` |
| `batch` | `1000` | Jumlah maksimum request (atau range yang dikosongkan, atau update value) yang dikirim dalam satu panggilan API oleh `run()` |
| `withoutRetry` | `false` | `true`: `batchUpdate()` mencoba sekali saja, bukan `3` kali |
| `afterRun` | `null` | Function yang dipanggil `run()` setiap selesai satu batch request, dengan jumlah request yang masih tersisa di antrean, lalu argumen `run()`: `afterRun(remaining, ...params)` |
| `withLog` | `true` | Mencetak detail ke log: ID sheet, range yang sudah diproses, request yang diantrekan, opsi `values()`, hasil `column()`, ... `false` hanya menyisakan log utama |
| `headerRow` | `KObject` kosong | Baris header setiap sheet, `{ namaSheet: nomorBaris }` (object biasa atau `KObject`). Sheet yang tidak ada di dalamnya memakai baris `1`. Lihat juga `setHeaderRow()` |

Error `Tidak ada spreadsheet yang sedang aktif saat ini.` (`There is no active spreadsheet right now.`) kalau ID spreadsheet yang didapat kosong.

Saat sebuah spreadsheet pertama kali dipakai, judul dan ID semua sheet-nya dibaca (dicoba ulang sampai 3 kali) lalu disimpan di cache global (script cache, selama 6 jam), jadi object berikutnya untuk spreadsheet yang sama tidak membacanya lagi.

### Range

Argumen `range` / `ranges` di kebanyakan method diproses untuk **setiap sheet terpilih** (atau sheet di opsi `sheet`): satu range jadi satu range per sheet, urut per sheet (`Sheet1!A1`, `Sheet2!A1`, ...).

| Input | Hasil |
|---|---|
| String A1: `'A1:C5'`, `'B:B'`, `'2:2'` | Diberi awalan nama setiap sheet: `'Sheet1!A1:C5'`. String yang sudah punya nama sheet tetap memakainya untuk sheet itu; untuk sheet lain namanya diganti (hanya nama yang terdiri dari huruf dan angka `1`–`9`; nama lain dibiarkan apa adanya) |
| String yang berisi karakter selain `A`–`Z`, angka, `:`, dan `!` (huruf kecil, spasi, `_`, ...) | Nama **named range**: diubah jadi notasi A1 named range itu beserta nama sheet-nya, lalu diperlakukan seperti string A1. Nama yang tidak ada dilewati |
| `[row, column, options]` | Range dari baris awal dan kolom awal. `row` adalah nomor baris dan `column` nomor kolom, keduanya mulai dari 1; `0` menghasilkan error `Tidak valid. Baris dan kolom dimulai dari 1. Untuk sampai baris / kolom terakhir, pakai untilLastRow / untilLastColumn.` (`Not valid. Rows and columns start at 1. Use untilLastRow / untilLastColumn to reach the last row / column.`). `column` juga bisa berupa **nama header** (dicari di baris header sheet), atau array berisi keduanya (satu range per kolom). String selalu dianggap nama header, bukan huruf kolom |
| `[[row, column, options], [row, column, options]]` | Beberapa range dengan bentuk itu |
| Array berisi object | Object `GridRange`: masing-masing disalin untuk setiap sheet dengan `sheetId` sheet itu |

Opsi `[row, column, options]`:

| Opsi | Default | Efek |
|---|---|---|
| `endColumn` | `null` | Kolom akhir: nomor (`0` menghasilkan error yang sama), nama header, atau array berisi satu kolom akhir per kolom awal |
| `endRow` | `null` | Baris akhir (`0` menghasilkan error yang sama) |
| `untilLastRow` | `false` | `true`: range tidak punya nomor baris akhir (`'B2:E'`), jadi sampai baris terakhir. Error kalau `untilLastColumn` juga `true` |
| `untilLastColumn` | `false` | `true`: range tidak punya huruf kolom akhir (`'B2:4'`), jadi sampai kolom terakhir; `endColumn` dan `columnCount` tidak dipakai. Error kalau `untilLastRow` juga `true` |
| `isLastHeader` | `false` | `true`: nama header berarti kolom **terakhir** dengan nama itu |
| `rowCount` | `null` | Baris akhir = `row + rowCount - 1` |
| `columnCount` | `null` | Tanpa `endColumn`, kolom akhir = `column + columnCount - 1` |
| `headerRow` | baris header sheet, kalau tidak ada `1` | Baris tempat nama header dicari (dipakai kalau sheet belum punya baris header dari opsi `headerRow` atau `setHeaderRow()`) |
| `headerOrder` | `1` | Nama header berarti kolom ke-`headerOrder` dengan nama itu |

Tanpa opsi akhir apa pun hasilnya satu cell (`'Sheet1!B2'`). Baris akhirnya: tanpa nomor kalau `untilLastRow`, kalau tidak `row + rowCount - 1` kalau ada `rowCount`, kalau tidak `endRow`, kalau tidak `row`. Kolom akhirnya: tanpa huruf kalau `untilLastColumn`, kalau tidak `endColumn`, kalau tidak dari `columnCount`, kalau tidak kolom awal.

Baris header hanya dibaca kalau salah satu kolom awal atau `endColumn` berupa string. Nama header yang tidak ketemu mencetak log `Sheet <sheet> tidak memiliki kolom <column> . Range dilewati` (`Sheet <sheet> has no column <column>. The range is skipped`) dan range-nya dilewati. Error `Tidak valid. Jumlah endColumns lebih banyak dari startColumns.` (`Not valid. There are more endColumns than startColumns.`) kalau `column` dan `endColumn` sama-sama array dan `endColumn` lebih panjang, dan `Range terbuka hanya bisa salah satu: untilLastRow (sampai baris terakhir) / untilLastColumn (sampai kolom terakhir)` (`Open range can only set for one of: untilLastRow / untilLastColumn`) kalau kedua opsi itu `true`.

Baris header dan ukuran sheet yang dibaca untuk memproses range disimpan di object, jadi hanya dibaca sekali per object, lalu dibaca lagi setelah object itu menghapus, menyisipkan, atau memindahkan baris, kolom, atau cell (`delete()`, `insertAfter()`, `insertCell()`, dan `move()`).

### Memilih sheet

| Method | Hasil |
|---|---|
| `selectSheet(sheet, except = null)` | Mengatur sheet terpilih lalu mengembalikan object-nya. `sheet`: `MASTER.Daily` (`'1'` sampai `'31'`), `MASTER.DailyHelper` (`'H1'` sampai `'H31'`), `MASTER.Monthly` (array `shortMonths` dari j-kompact: `'JAN'` sampai `'DES'`, atau `'JAN'` sampai `'DEC'` setelah `setLanguage('en')`; pilihannya salinan array itu, jadi `except` tidak mengubah `shortMonths`), `MASTER.Active` (nama sheet aktif di spreadsheet yang aktif), `MASTER.All` (semua sheet di spreadsheet), atau satu atau beberapa nama sheet: string (dipecah dengan `', '`), angka, atau array; namanya diubah jadi string, yang kosong dan yang ganda dihapus. `except`: nama sheet (string dipecah dengan `', '`) yang dikeluarkan dari pilihan. Mencetak log `Menuju sheet <sheet>` (`Going to sheet <sheet>`). Nama terpilih yang bukan sheet di spreadsheet itu mencetak log `Sheet <names> tidak ada. SKIP.` (`Sheet <names> does not exist. SKIP.`) dan dikeluarkan dari pilihan; sebelumnya daftar sheet dibaca ulang, jadi sheet yang dibuat setelah daftarnya masuk cache tetap ditemukan. Hal yang sama berlaku untuk nama di opsi `sheet` pada method lain. Kalau tidak ada nama yang tersisa, method-nya tidak mengirim apa pun. Dengan `withLog`, juga mencetak ID sheet (pertama kali) dan nama yang ada |
| `setHeaderRow(headerRow)` | Mengatur baris header **semua** sheet terpilih (di properti `headerRow`) lalu mengembalikan object-nya |
| `selectedSheet()` | Sheet yang aktif (`SpreadsheetApp.getActiveSheet()`), disimpan di object setelah panggilan pertama |
| `selectedItems()` | Object berisi range aktif di sheet aktif: `{ sheet, range, startColumn, endColumn, startRow, endRow, value }`. `range` adalah notasi A1; `startColumn` dan `endColumn` sama-sama huruf kolom **pertama**; `endRow` adalah baris terakhir; `value` adalah value cell kiri atas |
| `selectedItem(options = {})` | Object berisi cell aktif: `{ sheet, range, column, row, value }`. Opsi `columnInNumber` (default `false`): `true` memberi `column` sebagai angka, bukan huruf |

### Membaca

| Method | Hasil |
|---|---|
| `get(options = {})` | `Sheets.Spreadsheets.get()` untuk spreadsheet itu: resource `Spreadsheet`, dengan `sheets` dan `namedRanges` sebagai `KArray`. Opsi: `ranges` (default `null`; range yang diproses seperti [di atas](#range) pada opsi `sheet`); `sheet` (default sheet terpilih; tanpa `ranges`, request dibatasi ke sheet ini; `null` membaca semua sheet); `fields` (default tidak ada; string `fields`, atau builder dari [`fields()`](#payload), diubah dengan `buildPayload()`). Key lain dikirim apa adanya ke `Sheets.Spreadsheets.get()` (misalnya `includeGridData`). Tanpa `fields` dan `ranges`, mencetak peringatan `WARNING! Ini akan me-load semua data spreadsheet!` (`WARNING! This will load all the data of the spreadsheet!`) |
| `value(range, options = {})` | Value satu cell: cell pertama dari range pertama yang sudah diproses (`Sheets.Spreadsheets.Values.get()`), sudah di-trim; `undefined` kalau kosong atau kalau range-nya dilewati (named range atau header yang tidak ada). Opsi: `vro` (default `MASTER.AsFormatted`; value render option: `MASTER.AsFormatted`, `MASTER.AsUnformatted`, atau `MASTER.AsFormula`); `sheet` (default sheet terpilih pertama; nama sheet). Key lain dikirim ke `Values.get()` (misalnya `dateTimeRenderOption`) |
| `values(ranges, options = {})` | Value satu atau beberapa range lewat `Sheets.Spreadsheets.Values.batchGet()`, sudah di-trim. Lihat [`values()`](#values) |
| `headers(options = {})` | `KArray` berisi baris header sebuah sheet, didahului `unshiftCounts` string kosong, jadi dengan default-nya indeks = nomor kolom (`headers()[1]` = kolom A). Opsi: `headerRow` (default baris header sheet, kalau tidak ada `1`); `unshiftCounts` (default `1`; jumlah `''` di depan); `sheet` (default sheet terpilih pertama). Barisnya disimpan di cache global (6 jam) per spreadsheet, sheet, dan baris: setelah mengubah header, panggil `resetCache()` (`delete()`, `insertAfter()`, `insertCell()`, dan `move()` sudah melakukannya) |
| `column(columnName, options = {})` | Kolom dari satu atau beberapa nama header. Satu nama menghasilkan angka (atau huruf); dua nama atau lebih menghasilkan array. Error `Kolom dengan judul <name> tidak ada pada sheet <sheet>. Spreadsheet: <id>` (`There is no column titled <name> in the sheet <sheet>. Spreadsheet: <id>`) kalau ada nama yang tidak ketemu. Opsi: `headerRow` (default baris header sheet, kalau tidak ada `1`); `isLastHeader` (default `false`; `true` mengambil kolom terakhir dengan nama itu); `headerOrder` (default `1`; mengambil kolom ke-n dengan nama itu); `lastHeaders` (default `null`; nama tambahan, selalu dicari sebagai kolom terakhir dengan nama itu); `isLetter` (default `false`; `true` menghasilkan huruf); `unshiftCounts` (default `1`; dikirim ke `headers()`: dengan `0`, kolom A berindeks `0` dan dianggap tidak ketemu); `withHeader` (default `false`; `true` mengembalikan `KObject` dengan nama header, diubah ke huruf kecil lalu camel case, sebagai key: `{ total: 5, unitPrice: 6 }`); `prefix` (default `''`; dengan `withHeader`, ditaruh di depan key untuk nama di `columnName`: `prefix: 'col'` → `colTotal`); `lastHeaderPrefix` (default `''`; sama, untuk nama di `lastHeaders`); `sheet` (default sheet terpilih pertama). Opsi `assignKeyWith` diterima tapi tidak dipakai. Dengan `withLog`, mencetak header dan hasilnya |
| `max(type, options = {})` | Jumlah kolom (`MASTER.Column`) atau baris (`MASTER.Row`) grid sebuah sheet. `type` lain menghasilkan `undefined`. Opsi: `isLetter` (default `false`; dengan `MASTER.Column`, `true` menghasilkan huruf kolom); `sheet` (default sheet terpilih pertama). Ukuran sheet yang terpilih saat panggilan pertama disimpan di object |
| `timezone()` | Zona waktu spreadsheet (`'Asia/Jakarta'`), disimpan di object |
| `namedRanges()` | Named range di spreadsheet (`KArray`, atau `undefined` kalau tidak ada), disimpan di object |
| `getVisibleRows(options = {})` | Membaca baris mana di sheet pertama yang disembunyikan filter, lalu mengembalikan daftar pasangan `[from, to]`: satu pasangan untuk setiap baris yang terlihat, `[baris pertama dari kelompok baris tersembunyi tepat sebelumnya, atau 0, baris itu]`, lalu, kalau sheet diakhiri baris tersembunyi, `[baris pertamanya, baris terakhir]`. Opsi: `sheet` (default sheet terpilih); `range` (default `null`; dikirim ke `Sheets.Spreadsheets.get()` sebagai opsi bernama `range`, tidak membatasi barisnya); `addition` (default `0`; ditambahkan ke setiap nomor baris) |
| `search(startRowOrRow, startColumnOrColumn, searchValues, type, options = {})` | Baris tempat sebuah value berada. Dengan `type` `MASTER.Row`, mencari di kolom mulai dari cell itu (`startColumnOrColumn` berupa nomor kolom atau nama header) sampai baris terakhir; dengan `MASTER.Column`, mencari di baris mulai dari cell itu sampai kolom terakhir. `type` lain mengembalikan `defaultValue`. `searchValues` berupa satu value atau array: dicoba berurutan sampai ada yang ketemu. Value biasa mencari cell pertama yang mengandungnya (`createTextFinder()`); `MASTER.NotEmpty` menghasilkan baris cell **terakhir** yang tidak kosong (`0` kalau semua kosong); value kosong (`''`, `null`) menghasilkan baris **setelah** cell terakhir yang tidak kosong. Mengembalikan nomor **baris** (`getRow()`), juga dengan `MASTER.Column`, atau `defaultValue` kalau tidak ada yang ketemu. Opsi: `sheet` (default sheet terpilih pertama); `headerRow` (default baris header sheet, kalau tidak ada `1`); `defaultValue` (default `0`); `matchEntire` (default `false`; seluruh isi cell harus cocok); `matchCase` (default `false`); `regex` (default `false`; value-nya berupa regular expression); `includeFormula` (default `false`; juga mencari di teks formula); dan opsi [range](#range) (`endColumn`, `endRow`, `untilLastRow`, `untilLastColumn`, `isLastHeader`, `rowCount`, `columnCount`, `headerOrder`), tapi `MASTER.Column` mengisi `endColumn` dengan `0` dan `MASTER.Row` mengisi `untilLastRow` dengan `true` (jadi error kalau dipakai bersama `untilLastColumn`). Membuka spreadsheet dengan `SpreadsheetApp.openById()`. Dengan `withLog`, mencetak baris header dan `Hasil pencarian ke-<n>: <row>` (`Search result #<n>: <row>`) |

### Values

`values(ranges, options = {})` membaca semua range dalam satu panggilan `batchGet`. Setiap range lebih dulu diisi baris kosong sampai jumlah barisnya (kalau notasi A1-nya punya baris akhir); range kosong menghasilkan satu baris kosong. Kalau **salah satu** range string sudah punya nama sheet (`'Sheet1!A1:B2'`), tidak ada range yang diproses: semuanya dikirim apa adanya.

| Opsi | Default | Efek |
|---|---|---|
| `isAll` | `false` | `false`: semua cell dari semua range dalam satu daftar rata (biasanya satu kolom per range); dengan `fillEmpty`, baris kosong jadi `''`. `true`: baris (array berisi cell), digabung sesuai `stack` |
| `stack` | `MASTER.Horizontal` | Dengan `isAll`. `MASTER.Vertical`: baris setiap range disusun berurutan ke bawah. `MASTER.Horizontal`: range disusun berdampingan: baris ke-n adalah gabungan baris ke-n setiap range. Dengan `fillEmpty`, setiap range diisi `''` sampai jumlah kolomnya. Range tanpa kolom akhir (`'A2:4'`) selebar baris terpanjangnya, atau, dengan `assignKeyWith: MASTER.Header`, sampai header terakhir |
| `fillEmpty` | `true` | Mengisi cell yang tidak ada dengan `''` (lihat `isAll` dan `stack`) |
| `vro` | `MASTER.AsFormatted` | Value render option: `MASTER.AsFormatted`, `MASTER.AsUnformatted`, atau `MASTER.AsFormula` |
| `notFiltered` | `false` | `true`: menghapus baris yang disembunyikan filter di sheet range pertama (item ke-n dihapus kalau baris ke-n tersembunyi); error saat membaca baris tersembunyi diabaikan dan tidak ada yang dihapus. Dengan `filterViewName`, yang dihapus adalah baris yang disembunyikan filter view itu |
| `filterViewName` | `null` | Dengan `notFiltered`: nama filter view. Sebuah baris dianggap tersembunyi kalau cell di kolom yang difilter mengandung salah satu hidden value filter view itu, atau kalau filter view punya warna background yang terlihat dan merah, hijau, atau biru cell-nya berbeda (komponen yang tidak ada dihitung `0`). Butuh baris (`isAll: true`) |
| `withRows` | `false` | Dengan `notFiltered`: mengembalikan `{ values, rows }`, dengan `rows` berisi nomor baris `[first, last]` setiap kelompok baris yang terlihat |
| `dateFormat` | `''` | Memformat item yang berupa object `Date` dengan `KDate.format(dateFormat)`. Sheets API mengembalikan string, angka, dan boolean, jadi opsi ini tidak mengubah value yang dibaca di sini |
| `assignKeyWith` | `null` | Mengembalikan `KObject`, bukan daftar. `MASTER.Sheet`: satu key per range, nama sheet-nya; `MASTER.Range`: notasi A1 tanpa sheet (`'A1:B5'`); `MASTER.RangeAndSheet`: `'Sheet1!A1:B5'`. Value setiap key adalah daftar rata cell range itu, atau barisnya kalau `isAll`. `MASTER.Header`: satu key per kolom, nama header dalam camel case (baris header sheet terpilih pertama, atau opsi `headerRow` range `[row, column, options]`), dan value-nya daftar cell kolom itu (satu value kalau hanya ada satu baris); butuh baris (`isAll: true`) |
| `sheet` | sheet terpilih | Sheet tempat range diproses |

Key lain dikirim ke `Sheets.Spreadsheets.Values.batchGet()` (misalnya `majorDimension`, `dateTimeRenderOption`). Kalau `options` kosong (`{}`), yang dipakai adalah object di properti `valuesOption`. Dengan `withLog`, mencetak `Options: <options>`. Hasilnya melewati `trim()`; kalau tidak ada value hasilnya `[]`.

```js
const request = MASTER.createRequest(null, ['JAN', 'FEB'])
request.values('A2:A3')                                     // ['Ana', 'Budi', 'Cici', 'Dodi'] (JAN, lalu FEB)
request.values('A2:A3', { assignKeyWith: MASTER.Sheet })    // KObject { JAN: ['Ana', 'Budi'], FEB: ['Cici', 'Dodi'] }
MASTER.createRequest(null, 'JAN').values('A1:B10', { isAll: true, stack: MASTER.Vertical, notFiltered: true, withRows: true })
                                                            // { values: [[...], ...], rows: [[1, 2], [5, 10]] } (baris 3 dan 4 tersembunyi)
```

### Sheet dan struktur

| Method | Hasil |
|---|---|
| `duplicateSheet(newName)` | **Langsung jalan.** Menyalin setiap sheet terpilih ke spreadsheet yang sama (`Sheets.Spreadsheets.Sheets.copyTo()`), memilih semua salinannya, lalu mengganti namanya dalam satu request. `newName` berupa string kalau sheet terpilih tepat satu, atau function `(namaSheet) => namaBaru` yang dipanggil untuk setiap sheet terpilih: `duplicateSheet(name => name + ' salinan')`. Error sebelum ada yang disalin kalau `newName` berupa string padahal sheet terpilih lebih dari satu, kalau dua sheet mendapat nama baru yang sama (`Nama baru <nama> dipakai untuk lebih dari satu sheet.`), atau kalau nama itu sudah dipakai sheet lain (`Nama baru <nama> sudah dipakai sheet lain.`); huruf besar dan kecil dianggap sama. Kalau ganti namanya sendiri yang gagal, yang terpilih tetap salinannya dengan nama dari Sheets (`Copy of ...`). Tidak melakukan apa-apa kalau tidak ada sheet terpilih. Mengembalikan object-nya |
| `renameSheet(newName)` | **Langsung jalan.** Mengganti nama setiap sheet terpilih dalam satu request (lewat nama sementara kalau nama barunya masih dipakai sheet terpilih lain, jadi nama bisa ditukar), mengosongkan cache global (`resetCache()`), lalu memilih sheet itu dengan nama barunya, jadi `renameSheet('Baru').setValues('A1', 1)` menulis ke `Baru`; baris headernya (opsi `headerRow`, `setHeaderRow()`) ikut pindah. Kalau request-nya gagal, pilihan sheet tetap memakai nama lama. Value dan range yang diantrekan sebelum ganti nama tetap memakai nama lama: panggil `run()` dulu. `newName` berupa string atau function `(namaSheet) => namaBaru`, dengan aturan dan error yang sama seperti `duplicateSheet()`, kecuali nama sheet terpilih boleh dipakai lagi. Tidak melakukan apa-apa kalau tidak ada sheet terpilih. Mengembalikan object-nya |
| `changeSheetPosition(position)` | **Langsung jalan.** Memindahkan sheet terpilih ke posisi `position` (**mulai dari 1**), sesuai urutan pilihan (sheet berikutnya mengisi posisi berikutnya). Kalau `position` terlalu jauh ke kanan, sheet itu jadi yang paling kanan. Tanpa sheet terpilih, tidak mengirim apa pun. Mengembalikan object-nya |
| `placeSheetBefore(sheet)` | **Langsung jalan.** Membaca posisi semua sheet, lalu memindahkan sheet terpilih ke sebelum sheet bernama `sheet` (string atau angka), sesuai urutan pilihan. `sheet` itu sendiri tidak dipindah kalau ikut terpilih. Kalau tidak ada, mencetak `Sheet <sheet> tidak ada. SKIP.` (`Sheet <sheet> does not exist. SKIP.`) dan tidak memindahkan apa pun. Mengembalikan object-nya |
| `delete(type, options = {})` | Menghapus di sheet terpilih. `type`: `MASTER.Sheet` **langsung jalan** tanpa retry (menghapus sheet-nya, lalu `resetCache()`); `MASTER.Protection` mengantrekan penghapusan protected range, dengan log `Menghapus proteksi <id>` (`Deleting the protection <id>`) untuk masing-masing; `MASTER.Filter` mengantrekan penghapusan basic filter, lalu juga mencetak pesan di bawah; `MASTER.Row` / `MASTER.Column` **langsung jalan** tanpa retry (menghapus baris atau kolomnya, lalu `resetCache()`). Opsi: `include` (default `null`; hanya nama sheet ini); `except` (default `null`; bukan nama sheet ini); `include` dan `except` juga mengubah **pilihan sheet object-nya**, dan kalau keduanya diisi mencetak `WARNING! Sintaks redundan. Pilih antara 'include' ataupun 'except'` (`WARNING! Redundant syntax. Choose either 'include' or 'except'`); `number` (default `null`; dengan `Row` / `Column`, satu nomor mulai dari 1 atau `[first, last]`, keduanya ikut); `key` (default `null`; dengan `Protection`, hanya proteksi dengan description ini); `range` (default `null`; dengan `Protection`, membaca proteksi di sheet range ini). `type` di luar itu, atau `Row` / `Column` tanpa `number`, mencetak `Nomor baris belum didefinisikan atau tipe tidak valid. Skip` (`The row number is not defined or the type is not valid. Skip`) dan tidak melakukan apa-apa lagi. Mengembalikan object-nya |
| `toggleView(type, view, options = {})` | Mengantrekan menampilkan (`view` `true`) atau menyembunyikan (`false`): `MASTER.Sheet` sheet terpilih; `MASTER.Row` / `MASTER.Column` baris atau kolom di setiap sheet terpilih. `type` lain mencetak `Tipe <type> tidak valid. Proses hide diskip.` (`Type <type> is not valid. Hiding is skipped.`). Opsi: `columnOrRow` (default `null`; baris atau kolom pertama, mulai dari 1; kolom boleh berupa **nama header**, dicari dengan `column()` di setiap sheet, yang error kalau tidak ketemu; string tidak pernah dianggap huruf kolom: pakai `getColumnNum('B')`; wajib diisi untuk `Row` / `Column`); `count` (default `1`; jumlah baris atau kolom); `except` (default `null`; dengan `Sheet`, nama sheet yang tidak diubah); untuk nama header: `headerRow` (default baris header sheet, kalau tidak ada `1`), `headerOrder` (default `1`; mengambil kolom ke-n dengan nama itu), dan `isLastHeader` (default `false`; `true` mengambil kolom terakhir dengan nama itu, dan `headerOrder` tidak dipakai) |
| `insertAfter(columnOrRow, type, options = {})` | **Langsung jalan**, tanpa retry. Menyisipkan baris (`MASTER.Row`) atau kolom (`MASTER.Column`) setelah baris atau kolom ke-`columnOrRow` (mulai dari 1; kolom boleh berupa **nama header**, dicari dengan `column()` di setiap sheet, yang error kalau tidak ketemu; string tidak pernah dianggap huruf kolom: pakai `getColumnNum('B')`) di setiap sheet terpilih, lalu `resetCache()`. Opsi: `count` (default `1`; jumlahnya); `inherit` (default `true`; yang baru mengikuti format yang sebelumnya); untuk nama header: `headerRow` (default baris header sheet, kalau tidak ada `1`), `headerOrder` (default `1`; mengambil kolom ke-n dengan nama itu), dan `isLastHeader` (default `false`; `true` mengambil kolom terakhir dengan nama itu, dan `headerOrder` tidak dipakai). Error `Tipe <type> tidak valid` (`The type <type> is not valid`) untuk `type` lain, dan `Baris <row> tidak valid` (`The row <row> is not valid`) untuk baris berupa string. Mengembalikan object-nya |
| `move(columnOrRow, type, to, options = {})` | **Langsung jalan**, tanpa retry. Memindahkan baris (`MASTER.Row`) atau kolom (`MASTER.Column`), lalu `resetCache()`. Request yang diantrekan sebelumnya baru dikirim saat `run()`, dengan posisi sebelum pemindahan: panggil `run()` dulu. **Angka** adalah indeks **mulai dari 0**; string adalah **nama header**, dicari dengan `column()` di setiap sheet, yang error kalau tidak ketemu (tidak pernah dianggap huruf kolom: pakai `getColumnIndex('B')`). `to` adalah indeks tujuan mulai dari 0, atau nama header: kolomnya ditaruh sebelum kolom itu. Posisi dihitung sebelum pemindahan. Opsi: `sheet` (default sheet terpilih; array nama sheet); `count` (default `1`; jumlah baris atau kolom); untuk nama header (`headerRow` untuk kedua nama, yang lain untuk `columnOrRow`): `headerRow` (default baris header sheet, kalau tidak ada `1`), `headerOrder` (default `1`; mengambil kolom ke-n dengan nama itu), dan `isLastHeader` (default `false`; `true` mengambil kolom terakhir dengan nama itu, dan `headerOrder` tidak dipakai); `toHeaderOrder` (default `1`) dan `isToLastHeader` (default `false`): sama dengan `headerOrder` dan `isLastHeader`, untuk nama header di `to`. Error `Tipe <type> tidak valid` (`The type <type> is not valid`) untuk `type` lain, dan `Baris <row> tidak valid` (`The row <row> is not valid`) untuk baris atau `to` berupa string. Mengembalikan object-nya |
| `insertCell(range, type)` | **Langsung jalan**, tanpa retry. Menyisipkan cell kosong di range itu pada sheet terpilih dan menggeser cell ke kanan (`MASTER.Column`) atau ke bawah (`MASTER.Row`), lalu `resetCache()`. Mencetak request-nya. Error `Tipe belum didefinisikan` (`The type is not defined`) tanpa `type` dan `Tipe <type> tidak valid.` (`The type <type> is not valid.`) untuk `type` lain |
| `resize(columns, sizeInPixel, options = {})` | Mengantrekan lebar kolom dalam pixel (angka mulai dari 1 atau nama header, satu atau array; string dipecah dengan `', '`; nama header dicari dengan `column()` di setiap sheet, yang error kalau tidak ketemu) di setiap sheet terpilih. Opsi untuk nama header: `headerRow` (default baris header sheet, kalau tidak ada `1`), `headerOrder` (default `1`; mengambil kolom ke-n dengan nama itu), dan `isLastHeader` (default `false`; `true` mengambil kolom terakhir dengan nama itu, dan `headerOrder` tidak dipakai) |
| `filter(ranges, column, criteria, options = {})` | Mengantrekan basic filter di setiap range yang sudah diproses. `column`: nama header atau array nama header (dicari dengan `column()` di setiap sheet, memakai `headerRow` dan `isLastHeader` dari opsi range; default baris header: yang diatur untuk sheet terpilih yang digabung dengan `', '`, kalau tidak ada `1`), atau nomor kolom atau array nomor kolom (mulai dari 1). `criteria`: object `FilterCriteria` Sheets API, dipakai untuk semua kolom. Opsi: `resetFilter` (default `true`; mengantrekan penghapusan basic filter sheet itu lebih dulu); `headerRow` dan `isLastHeader` (default sama dengan opsi range; menggantikannya untuk `column`); `headerOrder` (default `1`; mengambil kolom ke-n dengan nama itu untuk `column`; `headerOrder` di opsi range hanya untuk range-nya). Mencetak `Filter Range: <ranges>` |
| `copyEditorFrom(otherSpreadsheetName, options = {})` | **Langsung jalan** dan tidak mengembalikan apa-apa. Menyalin izin akses spreadsheet dengan nama persis itu (dicari di Drive) ke spreadsheet ini, kecuali pemilik dan email yang sudah punya akses (mencetak `Skip (Akses sudah memadai): <email> [<role>]` (`Skip (access is already enough): <email> [<role>]`) untuk masing-masing), dengan satu batch request ke Drive API, tanpa email notifikasi. Mencetak `Berhasil mensinkronkan email antar spreadsheet` (`Synced the emails between the spreadsheets`). Opsi `asViewer` (default `false`; `true` memberi semua email role `reader`). Error `copyRoles dibatalkan: sourceId="…", targetId="…"` (`copyRoles cancelled: …`) kalau salah satu ID kosong dan `Response code: <code>` beserta detailnya kalau batch request gagal |

### Format

| Method | Hasil |
|---|---|
| `setValues(range, values, options = {})` | Mengantrekan penulisan value; lihat [di bawah](#menulis-value) |
| `alignHorizontal(range, alignment, options = {})` | Mengantrekan perataan horizontal `MASTER.Left`, `MASTER.Center`, atau `MASTER.Right` di range itu. Opsi `sheet` (default sheet terpilih; array nama sheet) |
| `setColor(range, color, type, options = {})` | Mengantrekan warna teks (`MASTER.Text`) atau warna background (`MASTER.Background`) range itu. `color`: string hex (`'#ffd966'`, `'f00'`, diubah dengan `toSheetsAPIColor()`) atau object `Color` Sheets API (`{ red, green, blue, alpha }`, nilai `0` sampai `1`); `alpha` `1` ditambahkan kalau tidak ada; object kosong `{}` menghapus warnanya. Opsi `sheet` (default sheet terpilih; array nama sheet). `type` lain mencetak `Tipe: <type> tidak valid. SKIP.` (`Type: <type> is not valid. SKIP.`) dan tidak mengantrekan apa-apa |
| `formatDate(range, format)` | Mengantrekan format angka tanggal `format` (pola Sheets, misalnya `'dd/mm/yyyy'`) di range itu pada setiap sheet terpilih |
| `merge(range, type = MASTER.MergeAll)` | Mengantrekan merge setiap range yang sudah diproses: `MASTER.MergeAll`, `MASTER.MergeVertically` (`'MERGE_COLUMNS'`), atau `MASTER.MergeHorizontally` (`'MERGE_ROWS'`) |
| `unmerge(range)` | Mengantrekan unmerge setiap range yang sudah diproses |
| `addConditionalFormatting(range, type, rule)` | Mengantrekan satu aturan conditional format per range yang sudah diproses. `type`: `MASTER.BooleanRule` atau `MASTER.GradientRule`; `rule`: object `BooleanRule` atau `GradientRule` Sheets API. `ranges` aturan itu berisi object `GridRange` range tersebut |
| `autoFill(range)` | Mengantrekan auto fill range itu di setiap sheet terpilih (`useAlternateSeries: false`): cell diisi berdasarkan data yang sudah ada di range itu |
| `replace(options = {})` | Mengantrekan find and replace (seperti Ctrl+H). Opsi: `find` (default `''`; kalau kosong tidak ada yang diantrekan); `replace` (default `''`); `range` (default `null`; tanpa range, seluruh sheet, atau semua sheet kalau `sheet` berisi `MASTER.All`); `matchEntire` (default `false`); `matchCase` (default `false`); `regex` (default `false`; `find` berupa regular expression); `includeFormula` (default `false`; juga mencari di formula); `sheet` (default sheet terpilih); `except` (default `null`; nama sheet yang dilewati). `regex` bersama `matchEntire` mencetak `Pemberitahuan: Variabel matchEntire Anda tidak akan digunakan karena Anda sudah memakai regex` (`Notice: your matchEntire option will not be used because you already use a regex`); `matchEntire` tetap dikirim |
| `copyPaste(range, options = {})` | Mengantrekan penyalinan range dari sheet sumber ke sheet tujuan. Opsi: `pasteType` (default `MASTER.PasteNormal`; juga `PasteValues`, `PasteFormula`, `PasteFormat`, `PasteDataValidation`, `PasteConditionalFormatting`, `PasteNoBorders`); `sourceSheet` (sheet asal; default sheet terpilih pertama, atau semua sheet terpilih kalau `targetRange` diisi); `targetSheet` (sheet tujuan, satu nama atau array; default sheet terpilih lainnya, atau semua sheet terpilih kalau `targetRange` diisi tanpa `sourceSheet`); `targetRange` (range tujuan; default `null`: sama dengan `range`). Jadi kalau hanya `targetRange` yang diisi, `range` disalin ke `targetRange` di dalam tiap sheet terpilih. Kalau jumlah range sumber dan tujuan sama, keduanya dipasangkan berurutan; kalau tidak, range sumber dipakai lagi bergiliran. Kalau sheet asal dan tujuannya sama, range sumbernya lebih dari satu (dihitung dari semua sheet), dan jumlahnya berbeda, mencatat log `Jumlah target range & sumber range tidak sama. SKIP.` (`Count of target range(s) and source range(s) is different. SKIP.`) dan tidak mengantrekan apa pun. Kalau `range` memakai nama header, semua sheet terpilih harus punya header itu: sheet yang tidak punya dilewati sebagai sumber, dan kalau sumbernya tersisa satu, `targetRange` di sheet itu terisi data dari sheet lain |

### Proteksi

| Method | Hasil |
|---|---|
| `protect(options = {})` | Mengantrekan proteksi setiap `range` yang sudah diproses, atau setiap sheet terpilih secara utuh. Opsi: `range` (default `null`; tanpa range, seluruh sheet); `unprotectedRange` (default `null`; range yang tetap bisa diedit di dalam sheet yang diproteksi, hanya tanpa `range`); `description` (default `''`; description proteksinya); `editors` (default email user yang aktif, `Session.getActiveUser().getEmail()`; satu email atau array: siapa yang boleh mengedit; yang tidak mengandung `@` dianggap alamat Gmail, jadi `'budi'` menjadi `'budi@gmail.com'`, dan alamat di domain lain harus ditulis lengkap); `deleteOldProtection` (default `true`; membaca protected range di sheet terpilih sekali sampai `run()` berikutnya, lalu mengantrekan penghapusan proteksi yang ada di dalam range baru, atau proteksi seluruh sheet, sebelum proteksi baru). Mencetak `Mengunci range / sheet <range>` (`Locking the range / sheet <range>`) untuk masing-masing |
| `rangeProtection(description, action, options = {})` | Mengolah protected range di sheet terpilih yang description-nya `description` (`description` kosong berarti yang tidak punya description). `action`: `MASTER.Get` mengembalikan `KArray` berisi protected range itu (`protectedRangeId`, `description`, `editors`, dan `sheet`: judul sheet-nya); `MASTER.Add` mengantrekan penambahan `editors`; `MASTER.Update` mengantrekan penggantian editor dengan `editors`; `MASTER.Delete` mengantrekan penghapusan `editors`, atau, tanpa `editors`, penghapusan proteksinya (ini membaca spreadsheet tanpa `fields`, jadi `get()` mencetak peringatannya). Opsi `editors` (default `[]`; email yang ditambahkan, dijadikan editor, atau dihapus). Mengembalikan object-nya, kecuali dengan `Get`. Sheet terpilih yang tidak punya protected range dilewati |

### Menulis value

`setValues(range, values, options = {})` mengantrekan value-nya; `run()` menulisnya dengan `Sheets.Spreadsheets.Values.batchUpdate()`.

| `values` | Hasil |
|---|---|
| Satu value | Semua cell di setiap range yang sudah diproses: `setValues('A1:B2', 0)` → `[[0, 0], [0, 0]]`. Range terbuka diisi sampai baris terakhir (`'A2:C'`) atau kolom terakhir (`'A2:4'`) yang ada isinya di sheet itu, lihat di bawah |
| Array, satu range | Satu baris, ditulis di setiap baris range itu: `setValues('A1:B2', [1, 2])` → `[[1, 2], [1, 2]]` |
| Array, beberapa range | Item ke-n untuk range ke-n, di setiap baris range itu, sama untuk setiap sheet: `setValues(['A2', 'B2'], ['p', 'q'])` menulis `p` di A2 dan `q` di B2 setiap sheet terpilih. Range yang dilewati karena headernya tidak ada tidak menggeser item range lain |
| Array 2D, satu range | Ditulis apa adanya |
| Array 2D, beberapa range | Item ke-n untuk range ke-n, sama untuk setiap sheet: item 2D apa adanya, sebuah baris di setiap baris range itu |
| Function | Dipanggil sekali per range yang sudah diproses dengan `(sheetName, startColumnLetter, startRow)`. Function itu mengembalikan array 2D (ditulis apa adanya), array (satu baris, di setiap baris range itu), atau satu value (semua cell) |

Object `formula()` (`KFormula`) di dalam `values` diganti hasil method `build()`-nya. Ukuran range diambil dari notasi A1-nya: range tanpa baris akhir (`'A2:C'`) sampai baris terakhir yang ada isinya di sheet itu (`getLastRow()`), dan range tanpa kolom akhir (`'A2:4'`) sampai kolom terakhir yang ada isinya (`getLastColumn()`), minimal satu baris atau kolom; keduanya membuka spreadsheet dengan `SpreadsheetApp.openById()`. Baris dan kolom kosong setelahnya tidak diisi. Beberapa range berarti array berisi string, array `[row, column, options]`, atau object. Opsi: opsi range yang diproses, `sheet` (default sheet terpilih), `except` (default `null`; nama sheet yang dilewati), `includeInvalid` (default `false`; `true` tetap menyertakan range yang dilewati), `withoutSheet` (default `false`; `true` mengirim range tanpa nama sheet); dan `isRaw` (default `false`), yang dibaca tapi tidak dipakai: panggil `inputAsRaw()`. Error `Jumlah value dan range yang dimasukkan sebagai parameter tidak sama.` (`The number of values and ranges given as parameters is not the same.`) kalau `range` berupa array string, `values` berupa array 2D, dan panjang keduanya berbeda.

| Method | Hasil |
|---|---|
| `empty(ranges, options = {})` | Mengantrekan pengosongan value range itu (`Values.batchClear()`, formatnya tetap). Opsi: `sheet` (default sheet terpilih); `except` (default `null`; nama sheet yang dilewati); `includeInvalid` (default `false`; `true` tetap menyertakan range yang dilewati); `withoutSheet` (default `false`; `true` mengirim range tanpa nama sheet) |
| `append(range, values, options = {})` | **Langsung jalan** dan tidak mengembalikan apa-apa. Menambahkan array 2D `values` setelah tabel range pertama yang sudah diproses (`Values.append()`). Opsi: `isRaw` (default `false`; `true` mengirim value sebagai `RAW`, kalau tidak `USER_ENTERED`); `overwrite` (default `false`; `true` menimpa baris setelah tabel (`OVERWRITE`), kalau tidak menyisipkan baris (`INSERT_ROWS`)); `sheet`, `except`, `includeInvalid`, `withoutSheet` (seperti di `empty()`) |
| `updateDate(date)` | Mengantrekan `date.year` di baris 1 dan `date.month` di baris 2 pada **kolom terakhir** setiap sheet terpilih. `date` berupa `KDate` (`MASTER.initDate()`) |
| `inputAsRaw()` | Value di `run()` dikirim sebagai `RAW` (tidak diproses Sheets: `'=A1'` tetap teks), bukan `USER_ENTERED`. Mengembalikan object-nya |
| `moveFocus(to)` | Memilih range `to` (diproses pada sheet aktif) di sheet aktif. Mengembalikan object-nya |

### Menjalankan request

| Method | Hasil |
|---|---|
| `run(...params)` | Mengirim antrean dengan urutan ini: menghapus item yang tidak valid (object kosong, dan range yang dikosongkan tapi bukan string); mengosongkan range dari `empty()` (`Values.batchClear()`); mengirim request (`Sheets.Spreadsheets.batchUpdate()`, dengan retry) dan update value (`Values.batchUpdate()`), request dulu, atau value dulu kalau properti `updateValueFirst` bernilai `true`. Setiap antrean dikirim per batch sebanyak `batch` lalu dikosongkan, jadi object-nya bisa dipakai lagi. Setiap selesai satu batch request, memanggil `afterRun(remaining, ...params)`. Mencetak `Mengeksekusi <n> request` (`Executing <n> request`), `Kurang <n> request lagi.` (`Remaining: <n> more request(s).`), lalu `Berhasil mengeksekusi <total> request pada spreadsheet <spreadsheet>` (`Executed <total> request(s) on the spreadsheet <spreadsheet>`) atau `Request kosong, tidak ada yang perlu dieksekusi` (`No request, nothing to execute`). Setelah itu menjalankan `grant()` kalau sudah dipanggil. Mengembalikan properti `responses`: balasan semua request yang dikirim object ini |
| `addRequests(...requests)` | Menambahkan object `Request` Sheets API (satu, beberapa, atau array; diratakan) ke antrean. Mengembalikan object-nya |
| `batchUpdate(options = {})` | **Langsung jalan** (tidak diantrekan): `Sheets.Spreadsheets.batchUpdate()` dengan request itu, dicoba ulang dengan `retry()`, lalu mengembalikan response-nya. Opsi: `requests` (default `[]`); `attempts` (default `3`); `withoutRetry` (default opsi `withoutRetry` object-nya; `true` mencoba sekali). Key lain dikirim di body request (`includeSpreadsheetInResponse`, `responseRanges`, ...); key `spreadsheetId` juga ikut dikirim di sana, tidak memilih spreadsheet. Dengan `withLog`, mencetak request-nya. Error `Tidak ada request yang dikirim. Objek 'requests' kosong` (`No request was sent. The 'requests' object is empty`) kalau `requests` kosong |
| `grant(range = null)` | Menandai izin `IMPORTRANGE` yang diberikan di akhir `run()`; mengembalikan object-nya. Tanpa `range`, `run()` mencari semua formula berisi `IMPORTRANGE` di spreadsheet dan mengambil ID (atau URL) spreadsheet dari argumen pertamanya; dengan `range`, cell di range itu berisi ID spreadsheet sumber. Untuk setiap sumber, `run()` mengirim POST ke URL `addimportrangepermissions` Google Sheets dengan token OAuth script (`UrlFetchApp`), mencetak satu baris per sumber (ID-nya, serta kode dan isi response kalau gagal), lalu `grantAllImportrange selesai — Berhasil: <n>, Gagal: <n>, Total: <n>` (`grantAllImportrange done — Succeeded: <n>, Failed: <n>, Total: <n>`). Kalau tidak ada sumber, mencetak `Tidak ditemukan IMPORTRANGE dalam file ini.` (`No IMPORTRANGE found in this file.`) |
| `toGridRange(sheet, range)` | `GridRange` Sheets API dari sebuah range. `sheet`: nama sheet atau ID sheet; `range`: string A1, atau range yang diproses pada sheet itu. Error `Anda lupa mencantumkan sheet id` (`You forgot to give the sheet id`) kalau `sheet` bernilai `null` |

Method `processRange()`, `processSheet()`, `processEdit()`, `processRequest()`, `addValueRequests()`, `addEmptyValueRequests()`, `deleteInvalidRequest()`, dan `isRangesAnArray()` adalah helper internal.

### Properti

| Properti | Isi |
|---|---|
| `spreadsheet` | Argumen pertama `createRequest()` (atau ID spreadsheet yang aktif) |
| `spreadsheetId` | ID spreadsheet |
| `sheet` | `KArray` berisi nama sheet terpilih |
| `sheetId` | `KObject` `{ namaSheet: sheetId }` untuk semua sheet di spreadsheet |
| `headerRow` | `KObject` `{ namaSheet: barisHeader }` |
| `requests` / `valueRequests` / `emptyValueRequests` | Antreannya: request, update value, dan range yang dikosongkan |
| `customRequests` | Pekerjaan tambahan `run()` (`grant`) |
| `responses` | Balasan request yang dikirim `run()` |
| `batch` / `withoutRetry` / `withLog` / `afterRun` | Opsi `createRequest()` |
| `vio` | Value input option `run()`: `'USER_ENTERED'`, atau `'RAW'` setelah `inputAsRaw()` |
| `valuesOption` | Opsi yang dipakai `values()` kalau object opsinya kosong (default `{}`) |
| `updateValueFirst` | Default `false`; `true` membuat `run()` mengirim update value sebelum request |
| `cache` | Yang disimpan object: sheet aktif, zona waktu, named range, ukuran, dan header sheet |

### Fungsi lain

| Fungsi | Hasil |
|---|---|
| `createRequest(spreadsheetIdOrTitle = null, sheet = null, options = {})` | `SpreadsheetManipulation` baru; lihat [di atas](#membuat-createrequestspreadsheetidortitle--null-sheet--null-options--) |
| `isSheetProtection(gridRange)` | `true` kalau `GridRange` itu tidak punya `startRowIndex`, `startColumnIndex`, `endRowIndex`, maupun `endColumnIndex`, jadi mencakup seluruh sheet |
| `spreadsheet` (sebuah `var`) | Advanced service `Sheets.Spreadsheets` |

Konstanta yang dipakai `createRequest()` ada di [Konstanta](#konstanta).

## Payload

`fields()` menyusun parameter `fields` Sheets API (bagian response yang dikembalikan) dengan method, dan `buildPayload()` mengubahnya, atau array, atau `KObject`, jadi string `fields`. Builder ini masih eksperimental.

```js
const fields = MASTER.fields().sheets().protectedRange().id().description().then().properties().title()

MASTER.buildPayload(fields)                       // 'sheets(protectedRanges(protectedRangeId,description),properties(title))'
MASTER.createRequest(null, MASTER.All).get({ fields }) // get() menyusunnya sendiri

MASTER.buildPayload(['properties.title', 'namedRanges']) // 'properties.title,namedRanges'
MASTER.buildPayload(MASTER.initObject({ sheets: MASTER.initObject({ properties: ['title', 'sheetId'] }) }))
                                                  // 'sheets(properties(title,sheetId))'
```

| Fungsi | Hasil |
|---|---|
| `buildPayload(payload)` | String `fields`. Builder dari `fields()`: seluruh rangkaiannya, mulai dari `sheets`. `KObject`: `key(isi)` untuk setiap key, digabung dengan `','`, dengan isi (`KObject` atau array) disusun dengan cara yang sama; semua key bisa dipakai, termasuk yang namanya sama dengan member `KObject` (`map`, `keys`, `get`, ...). Array: item-itemnya digabung dengan `','`, item `KObject` disusun lebih dulu. Object biasa atau string sebagai value tidak didukung (menghasilkan `TypeError`) |
| `fields()` | Builder baru. Method `sheets()`-nya memulai bagian `sheets` |

Method builder:

| Method | Hasil |
|---|---|
| `sheets()` | Bagian `sheets`. Punya `properties()` dan `protectedRange()` |
| `properties()` | Bagian `properties` di `sheets`. Punya `title()` (menambahkan `title`) dan `then()` |
| `protectedRange()` | Bagian `protectedRanges` di `sheets`. Punya `id()` (menambahkan `protectedRangeId`), `description()` (menambahkan `description`), `range()` (menambahkan `range`), `editors()` (menambahkan `editors(users)`), dan `then()` |
| `then()` | Menutup bagian itu dan mengembalikan bagian `sheets`, untuk menambah bagian lain: `.protectedRange().id().then().properties().title()` |

Method sebuah bagian mengembalikan bagian itu, jadi bisa dirangkai. Rangkaian yang sudah jadi dikirim ke `buildPayload()` atau sebagai opsi `fields` di `get()`.

## Range

`editRange()` membaca range dalam notasi A1 (dengan atau tanpa nama sheet) dan mengembalikan `KRange`, yang method-nya memberikan kolom, baris, dan `GridRange`-nya untuk Sheets API. `toA1Notation()` melakukan kebalikannya:

```js
const range = MASTER.editRange('Sheet1!B2:D10')

range.sheet                                  // 'Sheet1'
range.partialRange                           // ['B2', 'D10']
range.column()                               // 2           (mulai dari 1)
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

Huruf kolom hanya dibaca dalam **huruf besar** di awal setiap bagian (`/^[A-Z]+/`), dan nomor baris hanya di akhir setiap bagian (`/[0-9]+$/`): `'b2'` tidak punya kolom (`column()` → `undefined`). Bagian tanpa nomor baris menghasilkan `NaN` di `row()`.

| Fungsi | Hasil |
|---|---|
| `editRange(a1N)` | `KRange` baru dari notasi A1 `a1N` (`'B2'`, `'B2:D10'`, `'A:C'`, `'2:5'`, `'Sheet1!B2:D10'`). Tidak ada pengecekan: notasi yang tidak valid menghasilkan `undefined` / `NaN` di method di bawah |
| `toA1Notation(sheet, gridRange)` | Notasi A1 dari `GridRange` Sheets API. Mencetak log `gridRange`, lalu notasinya tanpa sheet, dengan `Logger.log()`. Sel awal adalah huruf dari `startColumnIndex + 1` dan nomor `startRowIndex + 1`; sel akhir adalah huruf dari `endColumnIndex` dan nomor `endRowIndex` (keduanya eksklusif di API, jadi keduanya adalah kolom / baris terakhir). Key yang tidak ada dilewati: `{ startColumnIndex: 0, endColumnIndex: 3 }` → `'A:C'`, `{ startRowIndex: 1 }` → `'2'`. Kalau sel awal dan sel akhir sama, ditulis satu sel (`'B2'`, bukan `'B2:B2'`); kalau salah satunya kosong, hanya yang lain. `sheet` yang punya karakter selain `a-z` / `A-Z` (spasi, angka, …) diapit tanda kutip tunggal (`'Sheet 1'`, `'Sheet1'`), selain itu tidak (`MEI`). Dengan `sheet` kosong, hasilnya diawali `!` (`'!B2:D10'`) dan `gridRange` kosong menghasilkan `''`; `sheet` dengan `gridRange` kosong menghasilkan `'Data!'`. `endColumnIndex` bernilai `0` menghasilkan error dari [`getColumnLetter()`](#kolom) |

`KRange` punya properti berikut, yang diisi saat dibuat:

| Properti | Hasil |
|---|---|
| `a1N` | Notasi A1 apa adanya |
| `withSheet` | Apakah `a1N` punya `!` (nama sheet) |
| `sheet` | Teks sebelum `!`, apa adanya (tanda kutip tetap ada: `"'MEI 2026'!B2"` → `"'MEI 2026'"`), atau `''` kalau tanpa sheet |
| `partialRange` | Range tanpa sheet, dipecah dengan `:`: `['B2', 'D10']`, atau satu item untuk satu sel (`['B2']`) |

| Method | Hasil |
|---|---|
| `column({ withLastColumn = false, zeroBased = false, isLetter = false })` | Kolom dari bagian pertama range, sebagai angka **mulai dari 1** (`'B2:D10'` → `2`). Opsi: `withLastColumn` (default `false`): `true` menghasilkan array berisi kolom setiap bagian, `[2, 4]` (`[2]` untuk satu sel); `zeroBased` (default `false`): `true` mengurangi setiap angka dengan `1` (`'B2'` → `1`), tidak berpengaruh dengan `isLetter`; `isLetter` (default `false`): `true` menghasilkan huruf, bukan angka (`'B'`, atau `['B', 'D']` dengan `withLastColumn`). Bagian tanpa huruf kolom menghasilkan `undefined` |
| `columnCount()` | Jumlah kolom: selisih mutlak kolom terakhir dan kolom pertama, ditambah `1` (`'B2:D10'` → `3`, `'D2:B10'` → `3`). Menghasilkan `1` kalau range hanya punya satu bagian (`'B2'`), dan `Infinity` kalau bagian pertama atau terakhir tidak punya huruf kolom (`'B2:4'`, `'2:5'`) |
| `row({ withLastRow = false })` | Nomor baris dari bagian pertama (`'B2:D10'` → `2`). Opsi `withLastRow` (default `false`): `true` menghasilkan array berisi baris setiap bagian, `[2, 10]`. Bagian tanpa nomor baris menghasilkan `NaN` (`'A:C'` → `NaN`) |
| `rowCount()` | Jumlah baris: selisih mutlak baris terakhir dan baris pertama, ditambah `1` (`'B2:D10'` → `9`). Menghasilkan `1` kalau range hanya punya satu bagian (`'B2'`), dan `Infinity` kalau bagian pertama atau terakhir tidak punya nomor baris (`'A2:C'`, `'A:C'`) |
| `toGrid(sheetId)` | Object `GridRange` untuk Sheets API, dibuat tanpa panggilan apa pun: `{ sheetId, startColumnIndex, endColumnIndex, startRowIndex, endRowIndex }` (awal mulai dari 0, akhir eksklusif). Nama sheet di `a1N` tidak dipakai. Key dilewati kalau range tidak punya batas itu: `'A:C'` → `{ sheetId, startColumnIndex: 0, endColumnIndex: 3 }`, `'2:5'` → `{ sheetId, startRowIndex: 1, endRowIndex: 5 }`, `'A2:C'` tidak punya `endRowIndex`, `'B2:4'` tidak punya `endColumnIndex`. Satu sel menghasilkan range satu sel (`'B2'` → `startColumnIndex: 1, endColumnIndex: 2, startRowIndex: 1, endRowIndex: 2`). Error `Anda lupa mencantumkan sheet id` (`You forgot to give the sheet id`) kalau `sheetId` bernilai `null`; `sheetId` yang tidak diisi (`undefined`) tidak menghasilkan error dan menghasilkan `sheetId: undefined` |

## Kolom

Mengubah nomor kolom (mulai dari 1) jadi huruf kolom sheet, dan sebaliknya:

```js
MASTER.getColumnLetter(28)    // 'AB'
MASTER.getColumnLetter(26)    // 'Z'
MASTER.getColumnLetter(703)   // 'AAA'
MASTER.getColumnLetter('AB')  // 'AB'  (string dikembalikan apa adanya)
MASTER.getColumnNum('AB')     // 28
MASTER.getColumnNum('ab')     // 28
MASTER.getColumnIndex('AB')   // 27   (mulai dari 0)
```

| Fungsi | Hasil |
|---|---|
| `getColumnLetter(columnNumber)` | Huruf dari nomor kolom yang mulai dari 1: `1` → `'A'`, `27` → `'AA'`, `28` → `'AB'`. Angka desimal dibulatkan ke bawah dulu (`28.9` → `'AB'`). String dikembalikan apa adanya, tanpa pengecekan. Error `Parameter tidak valid: Input harus berupa bilangan bulat lebih besar dari 0.` (`Invalid parameter: the input must be an integer greater than 0.`) kalau nilainya bukan angka atau kurang dari `1` setelah dibulatkan ke bawah (`0`, `0.5`, `-3`, `null`). `NaN` tidak menghasilkan error dan menghasilkan `''` |
| `getColumnNum(columnLetter)` | Nomor kolom (mulai dari 1) dari huruf kolom, huruf besar atau kecil: `'A'` → `1`, `'AB'` → `28`. `''` menghasilkan `0`. Tidak ada pengecekan: karakter yang bukan huruf menghasilkan angka yang tidak bermakna |
| `getColumnIndex(columnLetter)` | `getColumnNum(columnLetter) - 1`: indeks mulai dari 0 (`'A'` → `0`, `'AB'` → `27`), misalnya untuk `GridRange` atau array satu baris |

## Tanggal dan warna spreadsheet

`toSpreadsheetDate()` menghasilkan nomor seri tanggal spreadsheet; `toSheetsAPIColor()` menghasilkan warna untuk payload Sheets API:

```js
MASTER.toSpreadsheetDate('2026-07-01')                            // 46204
MASTER.toSpreadsheetDate(new Date('2026-07-01T12:00:00Z'))        // 46204.5
MASTER.toSpreadsheetDate(new Date('2026-07-01T12:00:00Z'), true)  // 46204

MASTER.toSheetsAPIColor('#336699')  // { red: 0.2, green: 0.4, blue: 0.6 }
MASTER.toSheetsAPIColor('f00')      // { red: 1, green: 0, blue: 0 }
```

| Fungsi | Hasil |
|---|---|
| `toSpreadsheetDate(input, dateOnly = typeof input === 'string' && input.length === 10)` | Jumlah hari dari 30 Desember 1899 (tengah malam UTC) sampai `input`, yaitu nomor seri tanggal spreadsheet. `input` berupa `Date` atau string tanggal (dibaca dengan `new Date()`). Default `dateOnly` hanya `true` untuk string 10 karakter (`'2026-07-01'`): string itu ditambah `'T00:00:00Z'` (tengah malam UTC) dan hasilnya dibulatkan ke bawah jadi bilangan bulat. Selain itu hasilnya tetap menyimpan jam sebagai pecahan hari, dihitung dalam UTC (`12:00 UTC` → `.5`). `dateOnly: true` dengan `Date` membulatkannya ke bawah; dengan string yang sudah punya jam (`'2026-07-01T06:00:00Z'`) string itu jadi tidak valid dan hasilnya `NaN`. String yang tidak bisa dibaca menghasilkan `NaN`; tidak ada error |
| `toSheetsAPIColor(color)` | Object `Color` Sheets API, `{ red, green, blue }`, setiap bagian dari `0` sampai `1` (nilai byte dibagi `255`), dari warna hex dengan atau tanpa `#` (semua `#` dihapus). Tiga karakter digandakan dulu (`'f00'` → `'ff0000'`). Teksnya dibaca dengan `parseInt(color, 16)` tanpa pengecekan: nilai yang bukan hex menghasilkan `{ red: 0, green: 0, blue: 0 }` (`'xyz'`), dan kalau lebih dari enam karakter, hanya enam karakter terakhir yang dipakai |

## Formula

`formula()` mengembalikan `KFormula`, builder kecil untuk formula spreadsheet. Formula disimpan di `payload` tanpa `=`; `toString()` menghasilkannya dengan `=`, jadi bisa dimasukkan ke template string atau dikirim ke `setFormula()`:

```js
MASTER.formula().date(2026, 7, 1).toString()                          // '=DATE(2026, 7, 1)'
`${MASTER.formula().date({ year: 2026, month: 'JULI', date: 1 })}`    // '=DATE(2026, 7, 1)'
MASTER.formula().date(2026, 'JUL', 1).payload                         // 'DATE(2026, 7, 1)'
MASTER.formula().set('SUM(A1:A3)').toString()                         // '=SUM(A1:A3)'
MASTER.formula().toString()                                           // '='

sheet.getRange('B2').setFormula(MASTER.formula().date(2026, 7, 1).toString())
```

| Fungsi | Hasil |
|---|---|
| `formula()` | `KFormula` baru dengan `payload` kosong (`''`) |

| Member | Hasil |
|---|---|
| `payload` | Formula tanpa `=` (properti) |
| `date(...data)` | `KFormula` **baru** dengan payload `DATE(year, month, date)` (bulan mulai dari 1), dari tanggal yang dibaca dengan `initDate(...data)` milik j-kompact dalam zona waktu script. `data` berupa salah satu dari: tanpa argumen (hari ini); `year, month, date?` (bulan mulai dari 1, berupa angka, string angka, atau nama bulan seperti `'JULI'` / `'JUL'`; hari yang tidak diisi jadi `1`); satu angka (**timestamp** dalam milidetik, bukan tahun); string tanggal (`new Date(string)`); `Date` atau `KDate`; atau object `{ year, month, date }`, yang `year` (default: tahun sekarang), `month` (default: bulan sekarang; mulai dari 1, angka atau nama bulan), dan `date` (default: tanggal hari ini) masing-masing boleh tidak diisi. `KFormula` yang dipanggil tidak berubah |
| `set(newPayload)` | `KFormula` **baru** dengan payload `newPayload` (ditulis tanpa `=`). `KFormula` yang dipanggil tidak berubah |
| `toString()` | `'=' + payload`: `'=DATE(2026, 7, 1)'`. Payload kosong menghasilkan `'='` |
| `build()` | Formula dengan `=`, sama dengan `toString()` (dipakai `setValues()`) |

## Event dan sesi

`getEventDetail()` mengubah object event dari trigger `onEdit(e)` jadi object biasa dan mencetak log editannya; `me()` menghasilkan email user yang menjalankan script:

```js
function onEdit(e) {
  const detail = MASTER.getEventDetail(e)
  // log: Range: Sheet1!B2
  //      Value: 10
  //      Edited by: user@example.com
  detail // { sheet: 'Sheet1', range: 'Sheet1!B2', column: 2, row: 2, user: 'user@example.com', value: '10', oldValue: '5' }

  MASTER.getEventDetail(e, { columnInLetter: true }).column  // 'B'
  MASTER.getRemoteEventDetail(e).spreadsheetId               // ID spreadsheet dari event itu
}

MASTER.me() // 'user@example.com'
```

| Fungsi | Hasil |
|---|---|
| `getEventDetail(e, { columnInLetter = false })` | Object biasa dari event edit `e`, yang harus punya `range`, `user`, `value`, dan `oldValue`: `sheet` (nama sheet dari `e.range`), `range` (`'<sheet>!<notasi A1>'`, nama sheet tanpa tanda kutip), `column` (kolom pertama `e.range`, mulai dari 1), `row` (baris pertamanya), `user` (`e.user.getEmail()`), `value` (`e.value`), dan `oldValue` (`e.oldValue`), apa adanya dari `e`. Opsi `columnInLetter` (default `false`): `true` menghasilkan `column` berupa huruf (`'B'`) dengan [`getColumnLetter()`](#kolom). Sebelum mengembalikan hasil, mencetak satu log dengan `log()` milik j-kompact: `Range: <sheet>!<notasi A1>`, `Value: <nilai>`, dan `Edited by: <email>`, masing-masing di barisnya sendiri |
| `getRemoteEventDetail(e, { columnInLetter = false })` | Object dari `getEventDetail(e, { columnInLetter })` (dengan log yang sama), dengan key `spreadsheetId` di urutan pertama: ID spreadsheet `e.source` (`e.source.getId()`). Opsi `columnInLetter` (default `false`): sama seperti di `getEventDetail()` |
| `me()` | Email user yang menjalankan script, sesuai hasil `Session.getActiveUser().getEmail()` |

## UI

Toast, alert, dan dialog HTML di spreadsheet tempat script terpasang. `ui()`, `Button()`, dan `ButtonSet()` menghasilkan `Ui` dari `SpreadsheetApp` dan enum-nya:

```js
MASTER.toast('Selesai')                         // toast dengan pesan 'Selesai'
MASTER.toast('12 baris tersimpan', 'Import', 5) // pesan, judul, detik

MASTER.alert({ status: 'ok' })                  // menampilkan '{"status":"ok"}'
MASTER.alert([[1, 2], [3, 4]], { title: 'Nilai' })
// menampilkan: [
//              	[1,2],
//              [3,4]
//              	]

const answer = MASTER.alert('Hapus baris?', { buttonSet: MASTER.ButtonSet().YES_NO, title: 'Konfirmasi' })
if (answer === MASTER.Button().YES) deleteRows()

// Invoice.html bisa membaca <?= customer ?>, <?= total ?>, dan <?= isPrintMode ?>
MASTER.show(HtmlService.createTemplateFromFile('Invoice'), { customer: 'Ana', total: 150000 }, { isPrint: true, width: 800, height: 600 })
const html = MASTER.templating(HtmlService.createTemplateFromFile('Report'), ['a', 'b']) // template membaca <?= data ?>
```

| Fungsi | Hasil |
|---|---|
| `toast(...params)` | `SpreadsheetApp.getActiveSpreadsheet().toast(...params)`: argumennya sama dengan `Spreadsheet.toast()` di Apps Script, sesuai urutan: pesan, lalu judul (opsional), lalu lama tampil dalam detik (opsional), berupa string atau angka. Tidak mengembalikan apa pun |
| `show(template, data, { isPrint = false, title = '', width = 100, height = 100 })` | Mengisi `HtmlTemplate`, meng-evaluate-nya, lalu menampilkannya di dialog modal. Kalau `data` berupa object biasa (atau `KObject`, lihat `isObject()`), setiap key jadi properti template (`<?= customer ?>`); nilai lain (array, string, `undefined`) dimasukkan ke `template.data`. `template.isPrintMode` selalu diisi `isPrint`. Opsi: `isPrint` (default `false`): `true` membuat judul dialog jadi `Proses Cetak Berjalan...` (`Printing...` dalam bahasa Inggris) dan `title` tidak dipakai; `title` (default `''`): judul dialog kalau `isPrint` bernilai `false`; `width` (default `100`) dan `height` (default `100`): ukuran dialog dalam piksel (`setWidth()` / `setHeight()`). Tidak mengembalikan apa pun |
| `templating(template, data = null)` | Mengisi `HtmlTemplate` seperti `show()` (key object biasa jadi properti, nilai lain masuk ke `template.data`) dan mengembalikan `template.evaluate()`, berupa `HtmlOutput`, tanpa menampilkannya. `data` yang falsy (`null`, `0`, `''`, `false`) tidak diisi. `isPrintMode` tidak diisi |
| `alert(content, { buttonSet = ButtonSet().OK, title = '' })` | Menampilkan dialog alert dan mengembalikan `Button` yang diklik user (bandingkan dengan `Button().OK`, `Button().YES`, …). `content` yang bukan string ditulis dengan `JSON.stringify()`. Kalau teksnya punya `[` dan `]`, ditambahkan baris baru untuk array 2D: `[[` → `[`, baris baru, tab, dan `[`; `],[` → `],`, baris baru, dan `[`; `]]` → `]`, baris baru, tab, dan `]`. Opsi: `buttonSet` (default `ButtonSet().OK`): tombol dialog, salah satu nilai `ButtonSet()` (`OK`, `OK_CANCEL`, `YES_NO`, `YES_NO_CANCEL`); `title` (default `''`): judul dialog |
| `ui()` | `SpreadsheetApp.getUi()` |
| `Button()` | `SpreadsheetApp.getUi().Button`: enum tombol, untuk hasil `alert()` |
| `ButtonSet()` | `SpreadsheetApp.getUi().ButtonSet`: enum kumpulan tombol, untuk opsi `buttonSet` di `alert()` |

## Drive

Fungsi-fungsi ini mencari folder dan file Google Drive lewat advanced service Drive (API v3), di My Drive, di file yang dibagikan ke kamu, dan di shared drive. Id yang ditemukan `getFolderIdFromPath()` dan `getFileIdByName()` disimpan di [cache](#cache) selama 6 jam, jadi file yang dipindah, diganti nama, atau dihapus tetap memakai id lamanya sampai cache kedaluwarsa atau `resetCache()` dipanggil:

```js
MASTER.getFolderIdFromPath('/Finance/2026')                          // '1AbC...' (id folder 2026)
MASTER.getFolderIdFromPath('/Finance/2026', { isSharedAccount: true, withLog: false })
MASTER.getFolderIdFromPath('/Finance/Missing')                       // null

MASTER.getFileIdByName('Sales 2026')                                 // '1XyZ...' (file Google Sheets)
MASTER.getFileIdByName('Sales 2026', MimeType.GOOGLE_DOCS, { folderPath: '/Finance/2026' })
MASTER.getFileIdByName('Draft', MASTER.Spreadsheet, { folderId: '1AbC...', notRequiredToFound: true }) // null kalau tidak ada

MASTER.getFileIdsIn('/Finance/2026')                                 // KArray ['1XyZ...', '1Pqr...']
MASTER.getFileIdsIn('/Finance/2026', { withName: true })             // KObject { 'Sales 2026': '1XyZ...', 'Costs 2026': '1Pqr...' }
MASTER.getFileIdsIn('1AbC...', { ownedBy: 'ana@example.com' })       // isi folder dengan id itu yang dimiliki Ana
```

Drive mencari di semua drive (`supportsAllDrives` dan `includeItemsFromAllDrives`) dan tidak pernah di sampah. Kalau beberapa item cocok, yang diambil adalah item pertama dari Drive.

| Fungsi | Hasil |
|---|---|
| `getFolderIdFromPath(path, options = {})` | Id folder di `path`: nama-nama folder yang dipisah `/` (`'/Finance/2026'`; bagian kosong dilewati). Setiap folder dicari dengan nama yang persis sama, sebagai folder di dalam folder sebelumnya. Opsi: `isSharedAccount` (default `false`: folder pertama harus ada di root My Drive; `true`: folder pertama dicari di mana saja yang bisa kamu lihat, misalnya yang dibagikan ke kamu), `withLog` (default `true`: mencetak log `Function: getFolderIdFromPath` dengan nilai `isSharedAccount`, query setiap folder, dan hasilnya; `false` tidak mencetak apa pun). Mengembalikan `null` untuk path tanpa nama folder (`'/'`) dan kalau ada folder yang tidak ditemukan: setiap panggilan Drive dicoba 3 kali (dengan log `Retry 1/3: …` berisi error-nya, menunggu 3 lalu 6 detik), lalu id-nya jadi `null`, jadi folder-folder berikutnya juga tidak ditemukan (dan masing-masing juga dicoba 3 kali). Tidak pernah error. Id yang ditemukan di-cache dengan key path-nya; `null` dicari lagi di panggilan berikutnya |
| `getFileIdByName(name, type = Spreadsheet, options = {})` | Id file yang namanya persis `name` dan MIME type-nya `type` (default [`Spreadsheet`](#konstanta), Google Sheets; boleh nilai `MimeType` apa pun, misalnya `MimeType.GOOGLE_DOCS`). Opsi: `folderId` (default `''`: file harus langsung ada di folder ini; menang atas `folderPath`), `folderPath` (default `''`: path untuk `getFolderIdFromPath()`, dipanggil dengan `isSharedAccount` dan dengan `withLog` bawaannya sendiri, `true`; kalau folder itu tidak ditemukan, file dicari di seluruh Drive), `isSharedAccount` (default `false`; hanya diteruskan ke `getFolderIdFromPath()`), `withLog` (default `true`: mencetak log `Function: getFileIdByName` dengan query-nya, lalu hasilnya; `false` tidak mencetak apa pun), `notRequiredToFound` (default `false`; `true` mengembalikan `null`, bukan error, kalau file tidak ditemukan). Tanpa `folderId` dan `folderPath`, file dicari di seluruh Drive. Panggilan Drive yang gagal dicoba 3 kali (menunggu 2 lalu 4 detik). File tidak ditemukan: error `Drive.Files.list return undefined` (`Drive.Files.list return null` setelah 3 panggilan gagal), setelah mencetak log `Function: getFileIdByName`, error-nya, dan stack-nya. Id yang ditemukan di-cache dengan key `folderPath + name`: `type` dan `folderId` tidak termasuk key itu, jadi panggilan lain dengan nama dan `folderPath` yang sama mengembalikan id dari cache meskipun type atau folder-nya berbeda |
| `getFileIdsIn(path, options = {})` | Id semua isi langsung sebuah folder yang tidak ada di sampah: file tipe apa pun dan subfolder. `path` yang berisi `/` adalah path untuk `getFolderIdFromPath()` (`'/Finance/2026'`); `path` tanpa `/` adalah id folder, jadi nama folder saja harus ditulis `'/Finance'`. Opsi: `ownedBy` (default `null`; email: hanya item milik akun itu), `withName` (default `false`; `true` mengembalikan `KObject` nama → id, dan kalau dua item punya nama yang sama, yang terakhir menang), `isSharedAccount` (default `false`) dan `withLog` (default `true`), keduanya hanya diteruskan ke `getFolderIdFromPath()`. Mengembalikan `KArray` berisi id, atau `KObject` tadi dengan `withName`. Hanya halaman pertama hasil Drive yang dibaca (`nextPageToken` tidak diikuti). Tidak di-cache. Kalau folder dari path tidak ditemukan, query tetap dikirim dengan id folder `null`. Kalau panggilan Drive gagal 3 kali (menunggu 2 lalu 4 detik), mencetak log `Function: getFilesIn`, error-nya, dan stack-nya, lalu error |

## Izin

`syncRoles()` memberi orang-orang yang punya akses ke satu file Drive akses ke file lain, misalnya editor sebuah template ke salinannya:

```js
MASTER.syncRoles('1SourceId...', '1TargetId...')        // setiap editor sumber jadi editor target
MASTER.syncRoles('1SourceId...', '1TargetId...', true)  // setiap orang ditambahkan sebagai viewer
// log: 'Berhasil mensinkronkan email antar spreadsheet'
```

| Fungsi | Hasil |
|---|---|
| `syncRoles(spreadsheetSourceId, spreadsheetTargetId, asViewer = false)` | Menyalin izin file sumber ke file target (id file Drive apa pun, termasuk di shared drive), tanpa email notifikasi. Setiap izin di sumber kecuali owner ditambahkan ke target sebagai izin `user` untuk email-nya, dengan role yang sama (`writer`, `commenter`, `reader`, ...; `reader` kalau tidak ada role), atau `reader` untuk semua orang kalau `asViewer` bernilai `true`. Izin tanpa email (`anyone`, `domain`) dikirim sebagai izin `user` tanpa email. Semua izin dikirim dalam satu batch request ke Drive API (`UrlFetchApp`, dengan token OAuth script). Error `copyRoles dibatalkan: sourceId="…", targetId="…"` (`copyRoles cancelled: sourceId="…", targetId="…"`) kalau salah satu id kosong. Kalau batch menjawab 200, mencetak log `Berhasil mensinkronkan email antar spreadsheet` (`Synced the emails between the spreadsheets`); kalau tidak, error `Response code: <kode>` dan `Detail: <isi respons>`. Hanya jawaban batch secara keseluruhan yang dicek, bukan jawaban tiap izin. Fungsi ini dimaksudkan untuk melewati email yang sudah punya akses ke target (dengan log `Skip (Akses sudah memadai): <email> [<role>]` (`Skip (access is already enough): …`)), tapi izin target hanya dibaca email-nya, tanpa role-nya, jadi tidak ada email yang dilewati dan semua izin dikirim lagi. Kalau sumber tidak punya izin untuk disalin, tidak ada yang dikirim dan tidak ada log. Tidak mengembalikan apa pun |

## Respons web app

Untuk fungsi `doGet(e)` dan `doPost(e)` sebuah web app: body request dibaca sebagai JSON dan jawabannya ditulis sebagai JSON. Apps Script selalu menjawab dengan status HTTP 200, jadi kodenya adalah field di body:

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

| Fungsi | Hasil |
|---|---|
| `response(jsonResponse)` | `TextOutput` berisi `JSON.stringify(jsonResponse)` dengan MIME type JSON, untuk dikembalikan dari `doGet` / `doPost`. Berikan object biasa: `KObject` ditulis dengan semua field-nya (lihat `toString()` di j-kompact) |
| `successResponse(data)` | `response({ code: 200, data })` |
| `failResponse(errorMessage, code = 500)` | `response({ code, error: errorMessage })` |
| `getPayload(e)` | `JSON.parse(e.postData.contents)`: body request POST yang dikirim sebagai JSON. Error `SyntaxError` kalau body-nya bukan JSON yang valid, dan `TypeError` kalau event-nya tidak punya `postData` (misalnya di `doGet`) |

## Penyimpanan

`initStorage()` membungkus store `PropertiesService` (`getScriptProperties()`, `getUserProperties()`, atau `getDocumentProperties()`) menjadi `Storage`. Setiap nilai disimpan sebagai JSON dan dibaca lagi dengan `JSON.parse`, jadi angka, boolean, array, dan object tetap dengan tipenya. Method yang mengubah store mengembalikan `Storage`, jadi bisa di-chain:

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

| Method | Hasil |
|---|---|
| `storage` | Store `Properties` yang diberikan ke `initStorage()` |
| `localData` | `undefined` sampai `get()` dipanggil dengan beberapa key, lalu berisi `KObject` yang dikembalikan `get()` itu. `set()` (dan karena itu `add()`) juga menulis ke situ dengan `localData.set(keys, values)` (aturan `KObject.set()` di j-kompact); `delete()` dan `deleteAll()` tidak mengubahnya |
| `get(...keys)` | Membaca properti, satu per satu atau dalam array (array bersarang diratakan; string tidak dipecah). Setiap nilai dibaca dengan `JSON.parse`: key yang tidak ada menghasilkan `null`, dan nilai yang bukan JSON valid (misalnya ditulis manual tanpa tanda kutip) menghasilkan error `SyntaxError`. Satu key: nilainya, dengan object biasa jadi `KObject` dan array jadi `KArray`; selain itu apa adanya. Beberapa key: `KObject` key → nilai, dengan nilai yang tetap berupa object dan array biasa; `KObject` ini juga disimpan di `localData`. Di TypeScript, type nilainya bisa disebut sendiri (`get<number>('lastRow')` → `number \| null`, `get<number>('a', 'b')` → `KObject<number \| null>`); type itu tidak dicek saat script berjalan. Key dalam satu array (`get(keys.values())`) bertipe seperti beberapa key, dan type nilainya diambil dari variabelnya: `/** @type {KObject<string>} */ datas = storage.get(keys.values())`. Array yang disusun saat script berjalan dan ternyata berisi satu key tetap menghasilkan nilainya langsung, dan array kosong menghasilkan `undefined`, walaupun type-nya `KObject` |
| `set(keys, values = null)` | Menyimpan nilai dengan `JSON.stringify`, lalu mengembalikan `Storage`. `keys` bisa berupa: satu key dengan nilainya (`set('lastRow', 120)`; tanpa nilai yang disimpan `null`); array key dengan array nilai dengan urutan yang sama (`set(['a', 'b'], [1, 2])`), yang menghasilkan error `Panjang keys dan values tidak sama.` (`keys and values do not have the same length.`) kalau panjangnya berbeda; atau `KObject` (setiap entry disimpan). Object biasa menghasilkan error `TypeError` (`keys.forEach is not a function`): bungkus dulu dengan `MASTER.initObject()`. Array key tanpa nilai menyimpan setiap key dengan indeksnya (`set(['a', 'b'])` menyimpan `a = 0` dan `b = 1`). String key tidak dipecah. Kalau `localData` ada, `localData.set(keys, values)` dipanggil lebih dulu |
| `add(keys, values, options = {})` | Menambah nilai ke yang sudah tersimpan, lalu menyimpan semuanya dengan `set()` dan mengembalikan `Storage`. `keys`: satu key, string key yang dipisah `', '` (`'a, b'`), atau array. `values`: satu nilai per key, dengan urutan yang sama; string atau nilai yang bukan array dimasukkan ke array dulu, jadi untuk satu key `add('tags', 'c')` sama dengan `add('tags', ['c'])`, dan array sebagai satu nilai ditulis `add('tags', [['c', 'd']])`. Opsi `defaultWrapAs` (default `null`; `MASTER.object` atau `MASTER.array`). Untuk setiap key: kalau hanya **satu** key dan nilai tersimpannya array, nilainya di-push ke array itu (`[1]` + `2` → `[1, 2]`; `[['x']]` mem-push `['x']` sebagai satu item). Selain itu nilai tersimpan diganti: dengan nilai baru, atau dengan `{ [key]: value }` kalau `defaultWrapAs: object`. Karena nilai disimpan lewat `KObject.set()`, nilai berupa array hanya disimpan item **pertamanya**: `defaultWrapAs: array` menyimpan nilainya sendiri, dan `add('n', [[1, 2]])` pada key yang bukan array menyimpan `1`. Dengan beberapa key, array dan object yang tersimpan juga diganti, bukan ditambah. Dengan satu key yang nilai tersimpannya object, object itu dipakai sebagai daftar nilai saat ini: key-nya disimpan dengan nilai baru (tidak digabung) dan setiap key di object tersimpan itu juga disimpan sebagai properti tersendiri |
| `delete(...keys)` | Menghapus properti, satu per satu atau dalam array (array bersarang diratakan). Mengembalikan `Storage` |
| `deleteAll()` | Menghapus semua properti di store. Mengembalikan `Storage` |

| Fungsi | Hasil |
|---|---|
| `initStorage(storage)` | `Storage` baru dari store `Properties` (`PropertiesService.getScriptProperties()`, `getUserProperties()`, atau `getDocumentProperties()`) |

## Cache

kompact-auto menyimpan apa yang ditemukannya di satu object cache dengan empat kelompok: `headers` (judul kolom sheet yang dibaca `createRequest()`), `folderIds` (`getFolderIdFromPath()`, per path), `fileIds` (`getFileIdByName()`, per path folder + nama), dan `sheetIds` (id sheet setiap spreadsheet, dibaca `createRequest()`). Cache disimpan di memori selama eksekusi (`globalThis._appCache`) dan di script cache (`CacheService.getScriptCache()`) dengan key `MASTER_APP_CACHE`, jadi eksekusi berikutnya ikut membacanya sampai kedaluwarsa:

```js
MASTER.getGlobalCache()
// { headers: {}, folderIds: { '/Finance/2026': '1AbC...' }, fileIds: { 'Sales 2026': '1XyZ...' }, sheetIds: {} }
MASTER.addToGlobalCache('fileIds', 'Sales 2026', '1XyZ...', 1)   // disimpan 1 jam
MASTER.resetCache()       // getFileIdByName('Sales 2026') berikutnya bertanya lagi ke Drive
```

| Fungsi | Hasil |
|---|---|
| `getGlobalCache()` | Object cache eksekusi ini. Di panggilan pertama sebuah eksekusi, dibaca dari script cache (`JSON.parse`), atau berupa `{ headers: {}, folderIds: {}, fileIds: {}, sheetIds: {} }` baru kalau script cache belum punya (belum disimpan). Panggilan berikutnya mengembalikan object yang sama: mengubahnya langsung hanya mengubah yang di memori, sampai `addToGlobalCache()` berikutnya menyimpan seluruh object |
| `addToGlobalCache(type, cacheKey, value, duration = 6)` | Mengisi `cache[type][cacheKey] = value`, lalu menyimpan seluruh cache sebagai JSON di script cache selama `duration` jam (`duration * 3600` detik; Apps Script menyimpan entry cache paling lama 6 jam dan menolak nilai di atas 100 KB). Setiap penyimpanan memperpanjang masa berlaku seluruh cache. `type` adalah `'headers'`, `'folderIds'`, `'fileIds'`, atau `'sheetIds'`; type lain menghasilkan error `TypeError`. Tidak mengembalikan apa pun |
| `resetCache()` | Menghapus `MASTER_APP_CACHE` dari script cache dan mengosongkan cache eksekusi ini (keempat kelompok jadi `{}`). Tidak mengembalikan apa pun |

## j-kompact

File `JS-*` berisi [j-kompact](https://jsr.io/@jund-fauz/j-kompact@0.20.0) 0.20.0: `initArray`, `initObject`, `initDate`, `initString`, fungsi perbandingan dan matematika, `log`, dan helper lainnya, dipanggil dari library (`MASTER.initArray([3, 1, 2])`). Dokumentasinya ada di [jsr.io/@jund-fauz/j-kompact@0.20.0](https://jsr.io/@jund-fauz/j-kompact@0.20.0). Pesan j-kompact dan kompact-auto mengikuti `setLanguage()` dari j-kompact (default bahasa Indonesia).

Nilai `KObject` (dari `column()` dengan `withHeader`, `values()` dengan `assignKeyWith`, `getFileIdsIn()` dengan `withName`, `initStorage().get()`, ...) dibaca dengan `get()` atau dari `object`; sejak j-kompact 0.12.0 key-nya bukan properti:

```js
const columns = request.column(['Total', 'Unit Price'], { withHeader: true })
columns.get('unitPrice')    // 6
columns.object.unitPrice    // 6
columns.unitPrice           // undefined
```

kompact-auto mengubah satu hal: `initString()` mengembalikan `KString` milik kompact-auto, yang punya semua method `KString` j-kompact ditambah `searchFile()`:

```js
MASTER.initString('Sales 2026').searchFile()       // '1XyZ...'
MASTER.initString('nama lengkap').toCamelCase()    // 'namaLengkap'
```

| Method | Hasil |
|---|---|
| `searchFile()` | `getFileIdByName(teks)`: id file Google Sheets yang namanya persis sama dengan teksnya, dengan semua default [`getFileIdByName()`](#drive): dicari di seluruh Drive, dicetak log-nya, di-cache, dan error `Drive.Files.list return undefined` kalau file itu tidak ada |

| Fungsi | Hasil |
|---|---|
| `initString(value)` | `KString` kompact-auto baru dari `String(value)` |

## Tes koneksi

`test()` menunjukkan bahwa library sudah ditambahkan ke project dan bisa dipanggil:

```js
MASTER.test()   // log: 'MASTER STATUS: Connected' dan tanda centang
```

| Fungsi | Hasil |
|---|---|
| `test()` | Mencetak log `MASTER STATUS: Connected` diikuti tanda centang dengan `Logger.log()`. Tidak mengembalikan apa pun |

## Konstanta

Konstanta-konstanta ini adalah `var` di library: `MASTER.Daily`, `MASTER.AsFormula`, ... Sebagian besar adalah nilai untuk object yang dikembalikan `createRequest()`. Konstanta j-kompact (`array`, `object`, `kArray`, `kObject`, `Ascending`, `Descending`, `And`, `Or`, `Monthly`) juga ada, lihat [j-kompact](#j-kompact); `array` / `object` adalah nilai opsi `defaultWrapAs` di `Storage.add()`, dan `Monthly` juga bisa jadi sheet di `createRequest()` (sheet-sheet yang namanya singkatan nama bulan).

| Konstanta | Nilai | Dipakai oleh |
|---|---|---|
| `ui()` / `Button()` / `ButtonSet()` | Fungsi: `SpreadsheetApp.getUi()` / `ui().Button` / `ui().ButtonSet` | `alert()` (default `buttonSet: ButtonSet().OK`) dan `show()`; bandingkan jawaban `alert()` dengan `MASTER.Button().YES`. `SpreadsheetApp.getUi()` error di tempat Apps Script tidak punya tampilan (misalnya trigger waktu) |
| `RangeProt` / `SheetProt` | `SpreadsheetApp.ProtectionType.RANGE` / `SpreadsheetApp.ProtectionType.SHEET` | Tidak dipakai library: untuk `getProtections(type)` di `SpreadsheetApp` |
| `Spreadsheet` / `Folder` | `MimeType.GOOGLE_SHEETS` (`'application/vnd.google-apps.spreadsheet'`) / `MimeType.FOLDER` (`'application/vnd.google-apps.folder'`) | `type` di `getFileIdByName()` (default `Spreadsheet`) / folder di `getFolderIdFromPath()` |
| `Daily` / `DailyHelper` / `Active` / `All` | `'DAILY'` / `'DAILY_HELPER'` / `'ACTIVE'` / `'ALL'` | Sheet di `createRequest()` dan `selectSheet()`: `Daily` = sheet `'1'` sampai `'31'`, `DailyHelper` = `'H1'` sampai `'H31'`, `Active` = sheet yang aktif, `All` = semua sheet di spreadsheet. `All` sebagai opsi `sheet` di `replace()` mengganti di semua sheet |
| `Horizontal` / `Vertical` | `'horizontal'` / `'vertical'` | Opsi `stack` di `values()` (default `Horizontal`) |
| `Left` / `Center` / `Right` | `'LEFT'` / `'CENTER'` / `'RIGHT'` | `alignment` di `alignHorizontal()` |
| `Sheet` / `Row` / `Column` / `Protection` / `Filter` | `'SHEET'` / `'ROWS'` / `'COLUMNS'` / `'PROTECTION'` / `'FILTER'` | `type` di `delete()` (kelimanya), di `toggleView()` (`Sheet`, `Row`, `Column`), dan di `max()`, `search()`, `insertAfter()`, `move()`, dan `insertCell()` (`Row`, `Column`) |
| `Header` / `Range` / `RangeAndSheet` | `'HEADER'` / `'RANGE'` / `'RANGE&SHEET'` | Bersama `Sheet`: opsi `assignKeyWith` di `values()` dan `column()` |
| `NotEmpty` | `'#NOT_EMPTY#'` | Nilai pencarian di `search()`: sel terakhir yang tidak kosong |
| `Text` / `Background` | `'TEXT'` / `'BACKGROUND'` | `type` di `setColor()` |
| `BooleanRule` / `GradientRule` | `'booleanRule'` / `'gradientRule'` | `type` di `addConditionalFormatting()` |
| `Regex.Daily` | `/^([1-9]\|[12][0-9]\|3[01])$/` | Tidak dipakai library: nomor hari dari 1 sampai 31 |
| `Regex.ColumnLetter.WithNumber` / `Regex.ColumnLetter.WithoutNumber` | `/^[A-Z]+\d+/` / `/^[A-Z]+/` | `WithoutNumber`: `column()` di `editRange()`. `WithNumber` tidak dipakai library |
| `Regex.RowNumber` | `/[0-9]+$/` | `row()` dan `rowCount()` di `editRange()` |
| `Regex.Importrange.SpreadsheetId` / `Regex.Importrange.Range` | `/(IMPORTRANGE\s*\(\s*["'])([^"']*)(["']\s*,)/gi` / `/(IMPORTRANGE\s*\(\s*["'][^"']*["']\s*,\s*["'])([^"']*)(["']\s*\))/gi` | `SpreadsheetId`: `run()` setelah `grant()`, untuk mencari spreadsheet di rumus `IMPORTRANGE`. `Range` tidak dipakai library |
| `Regex.Invoice` | `/^[a-zA-Z]+[-_]\d+/` | Tidak dipakai library: huruf, `-` atau `_`, lalu angka (`'INV-001'`) |
| `Regex.AllCharacterWithoutFormula` | `'(?s)^[^=].*'` (string) | Tidak dipakai library: teks yang tidak diawali `=` |
| `AsFormatted` / `AsUnformatted` / `AsFormula` | `'FORMATTED_VALUE'` / `'UNFORMATTED_VALUE'` / `'FORMULA'` | Opsi `vro` (value render option) di `value()` dan `values()` (default `AsFormatted`) |
| `Raw` / `UserEntered` | `'RAW'` / `'USER_ENTERED'` | Value input option: `UserEntered` secara default, `Raw` setelah `inputAsRaw()` dan dengan opsi `isRaw` di `append()` |
| `InsertRows` / `Overwrite` | `'INSERT_ROWS'` / `'OVERWRITE'` | Insert data option di `append()`: `Overwrite` dengan opsi `overwrite: true`, selain itu `InsertRows` |
| `PasteNormal` / `PasteValues` / `PasteFormat` / `PasteFormula` / `PasteDataValidation` / `PasteConditionalFormatting` / `PasteNoBorders` | `'PASTE_NORMAL'` / `'PASTE_VALUES'` / `'PASTE_FORMAT'` / `'PASTE_FORMULA'` / `'PASTE_DATA_VALIDATION'` / `'PASTE_CONDITIONAL_FORMATTING'` / `'PASTE_NO_BORDERS'` | Opsi `pasteType` di `copyPaste()` (default `PasteNormal`) |
| `MergeAll` / `MergeVertically` / `MergeHorizontally` | `'MERGE_ALL'` / `'MERGE_COLUMNS'` / `'MERGE_ROWS'` | `type` di `merge()` (default `MergeAll`) |
| `White` | `{ red: 1, green: 1, blue: 1 }` | Tidak dipakai library: warna putih sebagai `Color` Sheets API |
| `DateBefore` / `DateAfter` / `DateOnOrBefore` / `DateOnOrAfter` / `DateEq` / `DateNotEq` / `DateBetween` / `DateNotBetween` / `DateIsValid` | `'DATE_BEFORE'` / `'DATE_AFTER'` / `'DATE_ON_OR_BEFORE'` / `'DATE_ON_OR_AFTER'` / `'DATE_EQ'` / `'DATE_NOT_EQ'` / `'DATE_BETWEEN'` / `'DATE_NOT_BETWEEN'` / `'DATE_IS_VALID'` | Tidak dipakai library: `type` di `BooleanCondition` Sheets API, misalnya di `criteria` untuk `filter()` atau rule untuk `addConditionalFormatting()` |
| `NumberGreater` / `NumberGreaterThanOrEqual` / `NumberLess` / `NumberLessThanOrEqual` / `NumberEq` / `NumberNotEq` / `NumberBetween` / `NumberNotBetween` | `'NUMBER_GREATER'` / `'NUMBER_GREATER_THAN_OR_EQUAL'` / `'NUMBER_LESS'` / `'NUMBER_LESS_THAN_OR_EQUAL'` / `'NUMBER_EQ'` / `'NUMBER_NOT_EQ'` / `'NUMBER_BETWEEN'` / `'NUMBER_NOT_BETWEEN'` | Sama dengan kondisi tanggal |
| `TextContains` / `TextNotContains` / `TextStartsWith` / `TextEndsWith` / `TextEq` / `TextIsValidEmail` / `TextIsValidUrl` | `'TEXT_CONTAINS'` / `'TEXT_NOT_CONTAINS'` / `'TEXT_STARTS_WITH'` / `'TEXT_ENDS_WITH'` / `'TEXT_EQ'` / `'TEXT_IS_VALID_EMAIL'` / `'TEXT_IS_VALID_URL'` | Sama dengan kondisi tanggal |
| `Blank` / `NotBlank` / `BooleanExpression` / `OneOfList` / `OneOfRange` / `NotOneOfList` / `NotOneOfRange` / `CustomFormula` | `'BLANK'` / `'NOT_BLANK'` / `'BOOLEAN_EXPRESSION'` / `'ONE_OF_LIST'` / `'ONE_OF_RANGE'` / `'NOT_ONE_OF_LIST'` / `'NOT_ONE_OF_RANGE'` / `'CUSTOM_FORMULA'` | Sama dengan kondisi tanggal |
| `Tomorrow` / `Today` / `Yesterday` / `PastWeek` / `PastMonth` / `PastYear` | `'TOMORROW'` / `'TODAY'` / `'YESTERDAY'` / `'PAST_WEEK'` / `'PAST_MONTH'` / `'PAST_YEAR'` | Tidak dipakai library: `relativeDate` di `ConditionValue` Sheets API |
| `InvalidValues` | `['#REF', '#ERROR!', 'Loading...', '#VALUE!']` | Tidak dipakai library: nilai error dan loading di sel spreadsheet, untuk pembanding |
| `Get` / `Add` / `Update` / `Delete` | `'Get'` / `'Add'` / `'Update'` / `'Delete'` | `action` di `rangeProtection()` |

## File

Prefix nama file menunjukkan platformnya.

| Prefix | Platform |
|---|---|
| `DS` | Drive Spreadsheet (Google Sheets) |
| `F` | File (Google Drive) |
| `GAS` | Google Apps Script |
| `JS` | JavaScript (dari j-kompact) |
| `T` | Test |
| `Z` | Tipe dan konstanta |

| File | Isi |
|---|---|
| `Cache` | `getGlobalCache`, `addToGlobalCache`, `resetCache`: cache selama script berjalan |
| `DS-Color` | `toSheetsAPIColor`: warna untuk Sheets API |
| `DS-Column` | `getColumnLetter`, `getColumnNum`, `getColumnIndex`: huruf dan nomor kolom |
| `DS-Date` | `toSpreadsheetDate`: tanggal sebagai angka tanggal spreadsheet |
| `DS-Event` | `getEventDetail`, `getRemoteEventDetail`: detail event edit |
| `DS-Formula` | `formula`: membuat formula spreadsheet |
| `DS-Get Fields` | `buildPayload`: payload untuk Sheets API |
| `DS-Range` | `editRange`, `toA`: range dan notasi A1 |
| `DS-Request Builder` | `createRequest`: membuat dan mengirim batch request Sheets API |
| `DS-Session` | `me`: user yang aktif |
| `DS-UI` | `toast`, `alert`, `show`, `templating`: dialog dan template HTML |
| `F-Drive` | `getFolderIdFromPath`, `getFileIdByName`, `getFileIdsIn`: file dan folder Drive |
| `F-Permission` | `syncRoles`: menyalin izin sebuah file |
| `GAS-API` | `response`, `successResponse`, `failResponse`, `getPayload`: respons web app |
| `GAS-Storage` | `initStorage`: script properties dan user properties |
| `0_Big` | [big.js](https://github.com/MikeMcl/big.js), disalin apa adanya: angka desimal yang tepat, dipakai `sum({ needPrecision: true })` milik `KArray` atau `KObject` |
| `JS-*` | Utilitas j-kompact; `initString` menambahkan `searchFile()` (ID Drive dari nama file) |
| `T-Connection` | `test`: mengecek library sudah tersambung |
| `Z Type` | Konstanta: tipe request, opsi Sheets API, kondisi filter, `Regex`, ... |

## Melaporkan issue

Menemukan bug, punya ide, atau melihat kesalahan di dokumentasi? [Buka issue](https://github.com/jund-fauz/kompact-auto/issues/new).

Sebelum membuka issue:

1. Cari di [issue yang sudah ada](https://github.com/jund-fauz/kompact-auto/issues?q=is%3Aissue) supaya tidak dobel.
2. Pastikan masalahnya masih terjadi di commit terbaru `main`.
3. Untuk bug, sertakan potongan kode terkecil yang bisa memunculkannya dan pesan error lengkapnya.

Issue boleh ditulis dalam bahasa Inggris atau bahasa Indonesia.

## Pengembangan

Bagian ini untuk mengembangkan kompact-auto itu sendiri.

```bash
git clone https://github.com/jund-fauz/kompact-auto.git
cd kompact-auto
bun install
bun run test       # tes yang tidak butuh layanan Google (Vitest)
bun run typecheck  # tipe src/ dan tests/
bun run build      # file Apps Script di dist/
bun run test:gas   # setelah build: tidak ada tipe di dist/ yang jadi any dan tidak ada overload yang hilang (TypeScript 7 dan 5.9)
bun run build:live # setelah build: dist.live/, library ditambah tes live
bun run test:live  # menjalankan tes live di project uji (butuh UJI_URL dan UJI_TOKEN)
```

Source-nya TypeScript di `src/`. `bun run build` mengunduh source j-kompact versi yang terpasang dari JSR, lalu membangun keduanya menjadi satu folder file Apps Script. Folder di `src/` memberi file di dalamnya prefix yang diatur di `PREFIX_OF` pada `scripts/build-gas.ts` (`src/Spreadsheet/Range/Range.ts` menjadi `DS-Range.js`); file yang langsung di `src/` atau di `src/Etc/` namanya tetap. File di folder yang terdaftar di `MERGED_FOLDERS` digabung menjadi satu file bernama folder itu (`src/Spreadsheet/API/Request Builder/*.ts` menjadi `DS-Request Builder.js`).

| GitHub Action | Menjalankan |
|---|---|
| `push-gas.yml` | Saat push ke `main` yang mengubah source: pengecekan, build, `clasp push` ke project Apps Script (tanpa membuat versi: versi dibuat secara manual). Butuh secret `GAS_SCRIPT_ID` dan `CLASPRC_JSON` (`.clasprc.json` hasil `clasp login`). Setelah push, job `live` mendorong commit yang sama ke project uji dan menjalankan tes live di sana. Kasus yang gagal membuat run-nya merah dan tercantum di ringkasannya, tapi push-nya sudah terjadi. Run yang lebih baru menghentikan tes live run sebelumnya, dan ringkasan run lama menampilkan kasus yang sudah selesai sampai saat itu; push-nya sendiri tidak pernah dihentikan. Butuh secret `GAS_TEST_SCRIPT_ID`, `UJI_URL`, dan `UJI_TOKEN` |

### Tes live

Semua yang memanggil Google (Sheets, Drive, properties) dites di Apps Script dengan spreadsheet asli, bukan dengan tiruan API-nya. Kasusnya ada di `tests/live/` dan tidak pernah ikut ke `dist/`.

Untuk menjalankannya sendiri, push `dist.live/` ke project Apps Script standalone yang khusus untuk tes, lalu jalankan `ujiSemua()` di editornya. Jalankan lagi selama log-nya berakhir dengan `BELUM SELESAI`: Apps Script menghentikan eksekusi setelah 6 menit, jadi setiap eksekusi melanjutkan dari yang sebelumnya. Hasilnya ada di sheet `HASIL` pada spreadsheet uji, yang dibuat saat pertama kali dijalankan: `LULUS`, `GAGAL`, `BATASAN` (keterbatasan yang sudah diketahui), atau `DILEWATI` (beserta alasannya).

| Script Property project uji | Kegunaan |
|---|---|
| `UJI_SPREADSHEET_ID` | Spreadsheet uji. Kosong: dibuat sekali, lalu disimpan di sini. Sheet `HASIL` di dalamnya dikosongkan setiap kali tes dimulai |
| `UJI_EMAIL_KEDUA` | Email akun kedua, untuk `copyEditorFrom()`. Kosong: kasusnya dilewati |

GitHub Actions memulai tesnya lewat web app kecil di project kedua, yang memakai project uji sebagai library dalam mode pengembangan. Yang jalan selalu kode terakhir yang di-push, jadi deploy-nya cukup sekali:

1. Buat dua project standalone di [script.new](https://script.new): project uji dan runner.
2. Jalankan `bun run build && bun run build:live`. Isi `dist.live/.clasp.json` dengan `{"scriptId":"<project uji>","rootDir":"."}`, lalu jalankan `bunx @google/clasp push --force` di `dist.live/`.
3. Di project uji, jalankan `ujiSemua()` sekali dan setujui izinnya. Lalu pilih **Deploy > New deployment > Library**: library butuh satu versi yang tersimpan.
4. Di runner, tempel `tests/live/runner/Kode.js` dan `tests/live/runner/appsscript.json` (tampilkan manifest-nya di **Project Settings**), dengan script ID project uji sebagai `libraryId`. Tambahkan Script Property `UJI_TOKEN` berisi teks acak yang panjang.
5. Di runner, jalankan `mintaIzin()` sekali dan setujui izinnya. Lalu pilih **Deploy > New deployment > Web app**, dijalankan sebagai Anda, dengan akses untuk siapa saja. Permintaan tanpa token ditolak.
6. Tambahkan secret GitHub `GAS_TEST_SCRIPT_ID` (project uji), `CLASPRC_TEST_JSON` (`.clasprc.json` dari akun yang bisa mengedit project uji), `UJI_URL` (URL web app yang berakhiran `/exec`), dan `UJI_TOKEN` (teks yang sama dengan di runner).

## Pengembangan dengan bantuan AI

Library ini dikembangkan dengan bantuan AI (untuk test, dokumentasi, dan sebagian perbaikan bug). Semua perubahan ditinjau dan dikelola oleh penulisnya, dan library ini dirilis dengan lisensi [MPL-2.0](LICENSE).
