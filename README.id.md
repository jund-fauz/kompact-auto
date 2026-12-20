# 🤖 Kompact Auto

[English](README.md) | Bahasa Indonesia

Library utilitas Google Apps Script (GAS) yang lengkap, berisi kumpulan function siap pakai untuk mengotomatiskan Google Sheets, operasi Drive, dan pola JavaScript yang umum. Dibangun dengan konvensi penamaan yang ketat dan arsitektur modular untuk otomatisasi skala enterprise.

**Repository:** [github.com/jund-fauz/kompact-auto](https://github.com/jund-fauz/kompact-auto)

## 📚 Gambaran Umum

Kompact Auto adalah library GAS yang tertata rapi untuk mempercepat pembuatan otomatisasi Google Sheets. Library ini menyediakan utilitas standar yang dikelompokkan per tipe data dan platform, sehingga kode tidak perlu ditulis berulang dan praktik terbaik pengembangan Google Apps Script bisa diterapkan.

### Prinsip Utama

- **Penamaan Konsisten** - Kata kerja untuk function yang menjalankan operasi, kata benda untuk function yang mengambil nilai
- **Organisasi Modular** - Satu file per tipe data/kategori agar jelas
- **Keamanan Tipe** - Anotasi JSDoc untuk semua parameter dan nilai kembalian
- **Dapat Dipakai Ulang** - 150+ function utilitas yang sudah teruji
- **Strategi Caching** - Cache global dan lokal untuk performa
- **Penanganan Error** - Validasi lengkap dan mekanisme retry

## 🏷️ Versi

Versi `v0.*` dan `v1.*` bersifat privat dan tidak pernah dirilis secara publik (versi sebelum `v1.0.0` dihitung sebagai `v0.*`). `v2.0.0` adalah rilis publik pertama: library ini dibangun ulang dengan TypeScript dan memakai [j-kompact](https://jsr.io/@jund-fauz/j-kompact) untuk utilitas JavaScript-nya. Penomoran versi mengikuti [Semantic Versioning](https://semver.org).

## 🏗️ Arsitektur

### Kategori File

```
DS = Drive Spreadsheet (operasi Google Sheets)
F  = File (operasi Google Drive)
GAS = Google App Script (utilitas bawaan GAS)
JS = JavaScript (utilitas JS murni)
T  = Test (function test/validasi)
Z  = Type Definitions (utilitas tipe)
```

### Struktur Modul

**🗂️ Operasi Spreadsheet (DS-)**
- `DS-Column.js` - Manipulasi dan indeks kolom
- `DS-Date.js` - Format dan parsing tanggal untuk Sheets
- `DS-Email.js` - Utilitas email untuk Sheets
- `DS-Event.js` - Penanganan event untuk trigger OnEdit/OnChange
- `DS-Range.js` - Parsing range dan notasi A1
- `DS-Request Builder.js` - Antarmuka utama untuk operasi batch Sheets API
- `DS-UI.js` - Komponen UI dan dialog

**📁 Operasi File (F-)**
- `F-Drive.js` - Operasi file/folder Google Drive
- `F-Permission.js` - Pengelolaan izin dan berbagi di Drive

**💾 Penyimpanan Backend (GAS-)**
- `GAS-Storage.js` - Pembungkus PropertiesService untuk penyimpanan permanen
- `Cache.js` - Pengelolaan CacheService

**🔧 Utilitas JavaScript (JS-)**
- `JS-Array.js` - Meratakan, menghapus duplikat, dan memanipulasi array
- `JS-Boolean.js` - Validasi dan konversi boolean
- `JS-Comparison.js` - Perbandingan dan pengecekan kesamaan nilai
- `JS-Date.js` - Parsing, validasi, dan konversi tanggal
- `JS-Error.js` - Utilitas penanganan error
- `JS-Iteration.js` - Utilitas iterator dan perulangan
- `JS-Manipulation.js` - Transformasi teks dan nilai
- `JS-Object.js` - Inspeksi object dan kesamaan mendalam
- `JS-Operation.js` - Operasi matematika dan logika
- `JS-String.js` - Manipulasi dan format string

**🔍 Sistem Tipe**
- `Z Type.js` - Utilitas pengecekan dan validasi tipe
- `index.d.ts` - Definisi TypeScript

## 📖 Utilitas Inti (150+ Function)

### Operasi Array
- `flat()` - Meratakan array n-dimensi
- `unique()` - Menghapus duplikat dengan dukungan presisi
- `sum()` - Menjumlahkan dengan presisi desimal
- `max()` - Mencari nilai terbesar
- `subtract()` - Mereduksi array dengan nilai absolut

### String & Validasi
- `toCamelCase()` - Mengubah ke format camelCase
- `normalizeFromCamelCase()` - Mengubah camelCase menjadi teks yang mudah dibaca
- `includes()` - Pencocokan substring/elemen
- `containOneOf()` - Mengecek beberapa nilai sekaligus
- `endWith()` - Validasi akhiran
- `isFalsy()`, `isTruthy()` - Pengecekan nilai

### Tanggal & Waktu
- `formatDate()` - Format dengan pola 'yyyy-mm-dd'
- `getCurrentDate()` - Mengambil komponen tanggal
- `isDate()` - Validasi format tanggal
- `isYear()` - Validasi batas tahun
- `toMLDate()` - Konversi ke tanggal Google Sheets
- `toSpreadsheetDate()` - Konversi dari Date JS

### Perbandingan & Kesamaan
- `sameWith()` - Kesamaan object secara mendalam
- `isSame()` - Validasi elemen yang identik
- `lowerThan()` - Perbandingan matematis
- `between()` - Validasi rentang

### Pengecekan Tipe
- `isObject()` - Validasi tipe object
- `isTypeOf()` - Pengecekan typeof bawaan
- `isEmpty()` - Pengecekan object kosong
- `isIterable()` - Deteksi iterator

### Operasi Drive
- `getFileIdByName()` - Mencari ID file dengan caching
- `getFileIdsIn()` - Daftar file dalam folder
- `getFolderIdFromPath()` - Menelusuri hierarki folder
- `syncRoles()` - Menyalin izin
- `syncProtectionEditors()` - Menyinkronkan proteksi sel

### Operasi Spreadsheet
- `toA1Notation()` - Mengubah GridRange ke format A1
- `getColumnIndex()` - Mengubah huruf kolom menjadi indeks
- `getColumnLetter()` - Mengubah indeks menjadi huruf kolom
- `batchUpdate()` - Menjalankan batch Sheets API
- `createRequest()` - Membuat instance SpreadsheetManipulation

### Caching & Performa
- `addToGlobalCache()` - Menyimpan state di memori
- `getGlobalCache()` - Mengambil data dari cache
- `resetCache()` - Menghapus semua data cache

### Penanganan Error & Retry
- `retry()` - Back-off otomatis dengan beberapa percobaan
- `templateLogError()` - Logging error standar

## 🎯 Contoh Penggunaan

### Import & Setup

```javascript
// Library ini di-deploy sebagai library Google Apps Script
// Tambahkan lewat Script Editor → Libraries → Script ID: [library-id]

// Tes koneksi
test(); // Mencetak: "Connected"
```

### Operasi Array

```javascript
// Meratakan array bersarang
const nested = [1, [2, [3, [4, 5]]]];
const flat = flat(nested); // [1, 2, 3, 4, 5]

// Nilai unik dengan presisi
const values = [1.1, 1.1, 2.2, 3.3];
const unique = unique(values); // [1.1, 2.2, 3.3]

// Penjumlahan dengan dukungan desimal
sum([1.1, 2.2, 3.3]); // 6.6
```

### Utilitas String

```javascript
// Mengubah ke camelCase
toCamelCase("hello world example"); // "helloWorldExample"

// Mengubah dari camelCase
normalizeFromCamelCase("helloWorldExample"); // "Hello World Example"

// Pencocokan string
includes("hello world", "world"); // true
containOneOf("test", ["a", "b", "test"]); // true
```

### Operasi Tanggal

```javascript
// Format tanggal
formatDate(new Date()); // "2026-06-16"

// Mengambil komponen tanggal
const date = getCurrentDate();
// { day: 2, date: 16, month: 5, year: 2026 }

// Validasi tanggal
isDate(new Date()); // true
isYear(2026, { min: 2000, max: 2050 }); // true
```

### Operasi Drive

```javascript
// Mengambil ID file dengan caching
const fileId = getFileIdByName("mySheet.xlsx", { mimeType: "..." });

// Menelusuri path folder
const folderId = getFolderIdFromPath("Shared Drive/Projects/2026");

// Daftar file dalam folder
const files = getFileIdsIn(folderId);
```

### Operasi Spreadsheet

```javascript
// Mengubah ke notasi A1
toA1Notation({ col: 0, row: 0 }); // "A1"

// Mengambil huruf kolom
getColumnLetter(1); // "A"

// Operasi batch update
batchUpdate(spreadsheetId, [request1, request2, ...]);
```

## 🔄 Peta Ketergantungan Function

Library ini punya tiga tingkat function:

1. **Function Mandiri** - Tidak bergantung pada function lain di library
2. **Function Konsumen** - Memanggil function lain di library
3. **Function Penyedia** - Dipanggil oleh function lain di library

Arsitektur ini menjaga modularitas dan mencegah ketergantungan melingkar.

### Contoh Rantai Ketergantungan
```
getFileIdByName()
  ├── calls: getFolderIdFromPath()
  ├── calls: retry()
  ├── calls: templateLogError()
  └── calls: addToGlobalCache()
```

## 📝 Konvensi Penamaan

### Penamaan Function
- **Kata benda** → Function yang mengembalikan nilai
  - `getColumnIndex()`, `getCurrentDate()`, `getFileIdByName()`

- **Kata kerja** → Function yang menjalankan operasi
  - `formatDate()`, `syncRoles()`, `batchUpdate()`

### Konvensi Parameter
- **Maksimal 3 parameter wajib** - Parameter tambahan memakai object `options`
- **Anotasi JSDoc** - Semua parameter diberi tipe dengan `@param`
- **Nilai default** - Pola umum punya default yang masuk akal

Contoh:
```javascript
/**
 * @param {string} value - Base value
 * @param {number} count - Repeat count
 * @param {Object} options - Optional settings
 * @param {boolean} options.reverse - Reverse output
 */
function repeat(value, count, options = {}) { ... }
```

## 🚀 Memulai

### Instalasi

1. **Salin Script ID** - Dari repository
2. **Tambahkan Library** - Di project Google Apps Script-mu:
   - Klik ikon `Libraries` (➕)
   - Tempel Script ID
   - Atur alias (mis. `kompact`)
3. **Pakai Function** - Panggil dengan prefix library: `kompact.getFileIdByName(...)`

### Setup Project Dasar

```javascript
// appsscript.json
{
  "timeZone": "Asia/Jakarta",
  "exceptionLogging": "STACKDRIVER"
}

// Script-mu
function main() {
  const sheets = DriveApp.getFilesByName("data.xlsx");
  const fileId = kompact.getFileIdByName("data.xlsx");
  // ... pakai utilitasnya
}
```

## 🔧 Konfigurasi

### Deployment JSDoc
- Perbarui deployment dengan konteks penggunaan script
- Sediakan logging exception yang jelas
- Atur timezone yang sesuai

### CacheService
- Cache kedaluwarsa otomatis (6 jam)
- Reset manual lewat `resetCache()`
- Operasi aman untuk thread

### Strategi Retry
- Back-off eksponensial di antara percobaan
- Jumlah percobaan maksimal bisa diatur
- Penanganan exception otomatis

## 📚 Dokumentasi

Dokumentasi lengkap function tersedia di:
- **A-Docs.js** - Referensi function yang lengkap
- **index.d.ts** - Definisi TypeScript
- Header setiap modul - Contoh penggunaan dan catatan

### Struktur Dokumentasi

```javascript
/**
 * Function Description
 * @param {type} name - Parameter description
 * @returns {type} Return value description
 */
function functionName(name) { ... }
```

## 🤝 Kontribusi

Kontribusi sangat diterima! Ikuti:

1. **Konvensi penamaan** - Lihat bagian di atas
2. **Kategori function** - Tambahkan ke file yang sesuai
3. **Anotasi JSDoc** - Semua parameter dan nilai kembalian
4. **Function tetap fokus** - Satu tanggung jawab
5. **Uji dengan teliti** - Pakai T-Connection untuk validasi

## 📄 Lisensi

Open source dengan Lisensi MIT

## 🔗 Tautan

- **Repository:** [github.com/jund-fauz/kompact-auto](https://github.com/jund-fauz/kompact-auto)
- **Penulis:** [@jund-fauz](https://github.com/jund-fauz)
- **Issues:** [Laporkan bug](https://github.com/jund-fauz/kompact-auto/issues)

## 📞 Bantuan

Butuh bantuan?
- Cek [A-Docs.js](./A-Docs.js) untuk referensi function yang detail
- Lihat file modul untuk contoh
- Buka issue dengan kasus penggunaanmu

---

**Otomatiskan Google Sheets & Drive dengan percaya diri! 🚀✨**
