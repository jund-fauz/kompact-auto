# kompact-auto

[![License](https://img.shields.io/badge/license-MPL--2.0-blue)](LICENSE)
[![Google Apps Script](https://img.shields.io/badge/Google%20Apps%20Script-library-4285F4?logo=googleappsscript&logoColor=white)](#instalasi)

[English](README.md) | Bahasa Indonesia

Library Google Apps Script untuk otomatisasi Google Sheets dan Google Drive: batch request Sheets API, range dan kolom, file dan izin Drive, penyimpanan script, dialog UI, dan caching. Utilitas JavaScript-nya (`initArray`, `initObject`, `initDate`, perbandingan, matematika, logging) berasal dari [j-kompact](https://jsr.io/@jund-fauz/j-kompact).

## Versi

Library ini mengikuti [Semantic Versioning](https://semver.org). Setiap rilis adalah satu versi project Apps Script, dinamai sesuai nomor versinya (`v2.0.0`).

Versi `v0.*` dan `v1.*` bersifat privat dan tidak pernah dirilis secara publik (versi sebelum `v1.0.0` dihitung sebagai `v0.*`). `v2.0.0` adalah rilis publik pertama: library ini dibangun ulang dengan TypeScript dan memakai j-kompact untuk utilitas JavaScript-nya.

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
  MASTER.test()                                   // mencatat 'MASTER STATUS: Connected✅'
  const fileId = MASTER.getFileIdByName('Report')
  const names = MASTER.initArray(['Ana', 'Budi', 'Ana'], { unique: true })
  MASTER.toast(names.readableJoin())              // 'Ana dan Budi'
}
```

Library Apps Script hanya mengekspos function dan `var` di top-level, bukan class-nya: pakai function `init*` dan `create*` (`MASTER.initArray(...)`, `MASTER.createRequest(...)`), bukan class-nya (`MASTER.KArray.init(...)` tidak jalan).

Project harus memakai **runtime V8**. Library ini memakai advanced service **Drive** (v3) dan **Sheets** (v4); `appsscript.json` hasil build sudah mengaktifkannya.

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
| `DS-Payload` | `buildPayload`: payload untuk Sheets API |
| `DS-Range` | `editRange`, `toA`: range dan notasi A1 |
| `DS-Request Builder` | `createRequest`: membuat dan mengirim batch request Sheets API |
| `DS-Session` | `me`: user yang aktif |
| `DS-UI` | `toast`, `alert`, `show`, `templating`: dialog dan template HTML |
| `F-Drive` | `getFolderIdFromPath`, `getFileIdByName`, `getFileIdsIn`: file dan folder Drive |
| `F-Permission` | `syncRoles`: menyalin izin sebuah file |
| `GAS-API` | `response`, `successResponse`, `failResponse`, `getPayload`: respons web app |
| `GAS-Storage` | `initStorage`: script properties dan user properties |
| `JS-*` | Utilitas j-kompact; `initString` menambahkan `searchFile()` (ID Drive dari nama file) |
| `T-Connection` | `test`: mengecek library sudah tersambung |
| `Z Type` | Konstanta: tipe request, opsi Sheets API, kondisi filter, `Regex`, ... |

## Melaporkan masalah

Menemukan bug, punya ide, atau melihat kesalahan di dokumentasi? [Buka issue](https://github.com/jund-fauz/kompact-auto/issues/new).

Sebelum membuka issue:

1. Cari di [issue yang sudah ada](https://github.com/jund-fauz/kompact-auto/issues?q=is%3Aissue) supaya tidak dobel.
2. Pastikan masalahnya masih terjadi di versi terbaru.
3. Untuk bug, sertakan potongan kode terkecil yang bisa memunculkannya dan pesan error lengkapnya.

Issue boleh ditulis dalam bahasa Inggris atau bahasa Indonesia.

## Pengembangan

Bagian ini untuk mengembangkan kompact-auto itu sendiri.

```bash
git clone https://github.com/jund-fauz/kompact-auto.git
cd kompact-auto
bun install
bun run test       # test suite (Vitest)
bun run typecheck  # tipe src/ dan tests/
bun run build      # file Apps Script di dist/
```

Source-nya TypeScript di `src/`. `bun run build` mengunduh source j-kompact versi yang terpasang dari JSR, lalu membangun keduanya menjadi satu folder file Apps Script.

| GitHub Action | Menjalankan |
|---|---|
| `push-gas.yml` | Saat push ke `main` yang mengubah source: pengecekan, build, `clasp push` ke project Apps Script, lalu membuat versi yang dinamai sesuai `version` di `package.json`, sekali per versi. Butuh secret `GAS_SCRIPT_ID` dan `CLASPRC_JSON` (`.clasprc.json` hasil `clasp login`) |

## Pengembangan dengan bantuan AI

Library ini dikembangkan dengan bantuan AI (untuk test, dokumentasi, dan sebagian perbaikan bug). Semua perubahan ditinjau dan dikelola oleh penulisnya, dan library ini dirilis dengan lisensi [MPL-2.0](LICENSE).
