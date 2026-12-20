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
