# kompact-auto

- Ini satu-satunya tempat mengedit library Apps Script `MASTER` (folder master-library tidak diedit lagi).
- Hasil build (`bun run build` → `dist/`) harus sama dengan master-library: satu folder berisi semua file JS dengan nama file master (`JS-Array.js`, `DS-Range.js`, `Z Type.js`, ...).
- Kode umum (JS-*, GAS-Functionality, tipe dasar di Z Type) berasal dari j-kompact, yang dipasang dari **JSR** (`@jund-fauz/j-kompact` = `npm:@jsr/jund-fauz__j-kompact`, registry di `.npmrc`). Ubah di j-kompact, rilis ke JSR, lalu naikkan versinya di `package.json` sini (`bun install`).
- `bun run build` mengunduh TypeScript mentah (src/ dan scripts/) dari versi j-kompact yang terpasang di jsr.io ke `.j-kompact/<versi>/` (gitignored; checksum dicek, jadi cache), lalu memakai `buildGas()` dari situ. Butuh j-kompact 0.4.0 ke atas (yang mempublikasikan scripts/). Tipe `Array.prototype` (asKArray, lazyFlat, delete) dideklarasikan di `global.d.ts` sini, karena global.d.ts j-kompact tidak ikut tipe paketnya.
- `src/*.ts` dibangun dengan `buildGas()` dari j-kompact (lihat di atas). `src/*.js`, kalau ada, disalin apa adanya.
- `scripts/build-gas.ts` menggabungkan file j-kompact ke file master (`FILE_OF`). File kompact-auto dengan nama sama ditaruh di belakangnya.
  - Class bernama sama (`KString`): punya j-kompact diganti nama jadi `JKompactKString`, punya kompact-auto meng-extend-nya.
  - Function bernama sama (`initString`): punya j-kompact dibuang.
  - Build gagal kalau ada nama top-level yang dideklarasikan dua kali.
- `export const` jadi `var` (terlihat oleh consumer), kecuali yang ada di `KEEP_CONST` (`CacheType`), yang tetap `const` seperti di master.
- `Z Internal *.js` berisi data privat: tidak boleh masuk git. Build lokal ikut menyalinnya kalau ada, workflow mengambilnya dari project Apps Script tujuan.
- Workflow `push-gas.yml` push ke project dari secret `GAS_SCRIPT_ID`. Uji dulu di project Apps Script test sebelum secret diarahkan ke project produksi.
- **README.md dan README.id.md WAJIB berformat 100% sama dengan README j-kompact** (badge, tautan bahasa, Why dengan contoh sebelum/sesudah, daftar isi, Background dengan keputusan desain, Scope, Timeline, Versioning, satu bagian per area dengan contoh kode dan tabel `Method/Function | Result`, Reporting issues, Development, AI-assisted development), tanpa emoji.
- **Setiap function/method dijelaskan lengkap**: setiap parameter dan nilai default-nya, nilai kembalian, error/log yang dikeluarkan. **WAJIB: setiap key `options` (dan parameter object lain) dideskripsikan satu per satu: kegunaannya, nilai default-nya, dan efek tiap nilainya.** Tidak boleh ada key yang hanya disebut namanya atau default-nya saja. Kalau kode berubah, README ikut diperbarui.
- README tidak menyebut script ID project Apps Script produksi (tidak publik); instalasi diarahkan ke build sendiri.
- **Standar untuk semua file:** deklarasi type (`type` / `interface`) tidak ditulis di file kode, tapi di `src/<nama>.types.ts` (mis. `DS-Request Builder.types.ts`, `Cache.types.ts`) dan di-import dengan `import type`. Build menggabungkannya ke `<nama>.js` (di depan kodenya), jadi `dist/` tetap satu file per kategori dan `@typedef`-nya tetap ada.
- `tsconfig.json` (development) memakai `ESNext`: boleh menulis sintaks terbaru. Build tetap meng-compile ke ES2020 (`tsc --target ES2020`), tapi hanya sintaks yang diturunkan: API baru (mis. `Array.prototype.toSorted`) harus didukung V8 Apps Script.
- Panggilan `SpreadsheetApp.getActiveSpreadsheet().getId()` lewat helper `activeSpreadsheetId()` (`DS-Session.ts`, `@internal`).
