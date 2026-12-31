import type { SheetsV4 } from '@jund-fauz/google-apps-script-types'
import type { SheetType, SpreadsheetManipulationOptions } from './types/RequestBuilder.ts'
import { SpreadsheetManipulation } from './RequestWrite.ts'

/**
 * Membuat instans class SpreadsheetManipulation
 * @param spreadsheetIdOrTitle - ID spreadsheet, atau nama lengkap filenya di Drive kalau mengandung spasi (default `null`: spreadsheet yang aktif).
 * @param sheet - Sheet yang dipilih, sama seperti di `selectSheet()` (default `null`: belum ada sheet yang dipilih).
 * @param options.requests - Request Sheets API yang sudah ada di antrean `run()` (default `null`: antrean kosong).
 * @param options.valueRequests - Update value `{ range, values }` yang sudah ada di antrean `run()` (default `null`: antrean kosong).
 * @param options.customRequests - Pekerjaan tambahan untuk `run()`; hanya key `grant` yang dikenal, lihat `grant()` (default `null`: tidak ada).
 * @param options.except - Nama sheet yang dikeluarkan dari pilihan (default `null`: tidak ada).
 * @param options.batch - Jumlah maksimum request, update value, atau range yang dikosongkan dalam satu panggilan API (default `1000`).
 * @param options.withoutRetry - `true`: `batchUpdate()` hanya mencoba sekali; `false`: sampai 3 kali (default `false`).
 * @param options.afterRun - Function yang dipanggil `run()` setiap selesai satu batch request, dengan jumlah request yang tersisa lalu argumen `run()` (default `null`: tidak ada).
 * @param options.withLog - `true`: mencetak detail proses ke log; `false`: hanya log utama (default `true`).
 * @param options.headerRow - Baris header setiap sheet, `{ namaSheet: nomorBaris }`; sheet yang tidak ada di dalamnya memakai baris `1` (default kosong).
 */
export function createRequest(spreadsheetIdOrTitle: string | null = null, sheet: SheetType | null = null, options: SpreadsheetManipulationOptions = {}): SpreadsheetManipulation {
  return new SpreadsheetManipulation(spreadsheetIdOrTitle, sheet, options)
}

/**
 * Mengecek apakah sebuah `GridRange` mencakup seluruh sheet (tidak punya batas baris maupun kolom).
 * @param gridRange - Object `GridRange` yang dicek.
 */
export function isSheetProtection(gridRange: SheetsV4.GridRange) {
  const keys = ['startRowIndex', 'startColumnIndex', 'endRowIndex', 'endColumnIndex']
  return keys.every(key => !(key in gridRange))
}
