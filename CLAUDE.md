# kompact-auto

- Ini satu-satunya tempat mengedit library Apps Script `MASTER` (folder master-library tidak diedit lagi).
- Hasil build (`bun run build` → `dist/`) harus sama dengan master-library: satu folder berisi semua file JS dengan nama file master (`JS-Array.js`, `DS-Range.js`, `Z Type.js`, ...).
- Kode umum (JS-*, GAS-Functionality, tipe dasar di Z Type) berasal dari j-kompact, dibaca dari source-nya di `../j-kompact` (tsconfig `paths`, alias vitest). Ubah di j-kompact, bukan di sini.
- `src/*.ts` dibangun dengan `buildGas()` dari `../j-kompact/scripts/build-gas.ts`. `src/*.js` (DS-Request Builder, A-Docs) disalin apa adanya.
- `scripts/build-gas.ts` menggabungkan file j-kompact ke file master (`FILE_OF`). File kompact-auto dengan nama sama ditaruh di belakangnya.
  - Class bernama sama (`KString`): punya j-kompact diganti nama jadi `JKompactKString`, punya kompact-auto meng-extend-nya.
  - Function bernama sama (`initString`): punya j-kompact dibuang.
  - Build gagal kalau ada nama top-level yang dideklarasikan dua kali.
- `export const` jadi `var` (terlihat oleh consumer), kecuali yang ada di `KEEP_CONST` (`CacheType`), yang tetap `const` seperti di master.
- `Z Internal *.js` berisi data privat: tidak boleh masuk git. Build lokal ikut menyalinnya kalau ada, workflow mengambilnya dari project Apps Script tujuan.
- Workflow `push-gas.yml` push ke project dari secret `GAS_SCRIPT_ID`. Uji dulu di project Apps Script test sebelum secret diarahkan ke project produksi.
