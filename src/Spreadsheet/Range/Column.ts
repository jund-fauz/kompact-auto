import { localize } from '@jund-fauz/j-kompact'

/**
 * Mengonversi nomor indeks kolom menjadi representasi huruf.
 * @param columnNumber - Nomor kolom mulai dari 1 (desimal dibulatkan ke bawah). String dikembalikan apa adanya.
 * @return Representasi huruf kolom (misal: 'A', 'Z', 'AA').
 */
export function getColumnLetter(columnNumber: number | string): string {
  if (typeof columnNumber === 'string')
    return columnNumber
  else if (typeof columnNumber !== 'number' || Math.floor(columnNumber) <= 0)
    throw new Error(localize({ id: "Parameter tidak valid: Input harus berupa bilangan bulat lebih besar dari 0.", en: "Invalid parameter: the input must be an integer greater than 0." }))

  let letter = '', tempNumber = Math.floor(columnNumber)

  while (tempNumber) {
    let remainder = (tempNumber - 1) % 26
    // 65 adalah kode ASCII untuk 'A'
    letter = String.fromCharCode(remainder + 65) + letter
    tempNumber = Math.floor((tempNumber - 1) / 26)
  }

  return letter
}

/**
 * Mengubah huruf kolom jadi nomor kolom, mulai dari 1.
 * @param columnLetter - Huruf kolom, huruf besar atau kecil. String kosong menghasilkan `0`.
 */
export function getColumnNum(columnLetter: string): number {
  let index = 0
  for (let i = 0; i < columnLetter.length; i++) {
    index = index * 26 + (columnLetter.toUpperCase().charCodeAt(i) - 64)
  }
  return index
}

/**
 * Mengubah huruf kolom jadi indeks kolom, mulai dari 0.
 * @param columnLetter - Huruf kolom, huruf besar atau kecil.
 */
export function getColumnIndex(columnLetter: string): number {
  return getColumnNum(columnLetter) - 1
}
