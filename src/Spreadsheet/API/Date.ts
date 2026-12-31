/**
 * Mengubah tanggal jadi angka tanggal spreadsheet (jumlah hari sejak 30 Desember 1899, UTC).
 * @param input - Tanggal berupa `Date` atau string yang bisa dibaca `new Date()`.
 * @param dateOnly - `true`: jam dibuang, dan string dibaca sebagai tengah malam UTC (string yang sudah punya jam jadi `NaN`); `false`: jam jadi pecahan hari (default `true` untuk string 10 karakter seperti `2026-07-01`, selain itu `false`).
 */
export function toSpreadsheetDate(input: Date | string, dateOnly: boolean = typeof input === 'string' && input.length === 10): number {
  const result = (
    (
      typeof input === 'string'
        ? new Date(input + (dateOnly ? 'T00:00:00Z' : ''))
        : input
    ).getTime() -
    new Date(Date.UTC(1899, 11, 30)).getTime()
  ) / (1000 * 3600 * 24)
  return dateOnly ? Math.floor(result) : result
}
