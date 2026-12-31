import { subtract, localize } from '@jund-fauz/j-kompact'
import { getColumnLetter, getColumnNum } from './Column.ts'
import { Column, Regex, Row } from '../../Etc/Z Type.ts'
import type { GridRange, RangeColumn, RangeRow } from './types/Range.ts'

/**
 * Membaca bagian-bagian notasi A1: nama sheet, kolom, dan baris.
 */
export class KRange {
  a1N: string
  withSheet: boolean
  sheet: string
  partialRange: string[]

  /**
   * @param a1N - Notasi A1, dengan atau tanpa nama sheet. Tidak dicek valid atau tidaknya.
   */
  constructor(a1N: string) {
    this.a1N = a1N
    this.withSheet = this.a1N.includes('!')
    let split: string[] | undefined
    if (this.withSheet)
      split = this.a1N.split('!')
    this.sheet = split?.[0] ?? ''
    this.partialRange = (
      split?.[1] ?? this.a1N
    ).split(':')
  }

  /**
   * Nomor kolom pertama (mulai dari 1), atau `undefined` kalau tidak ada huruf kolomnya.
   * @param options.withLastColumn - `true`: array `[kolom pertama, kolom terakhir]`; range satu bagian hanya berisi satu item (default `false`).
   * @param options.zeroBased - `true`: nomor mulai dari 0; tidak berpengaruh dengan `isLetter` (default `false`).
   * @param options.isLetter - `true`: huruf kolom, bukan nomor (default `false`).
   */
  column<WithLastColumn extends boolean = false, IsLetter extends boolean = false>(options: { withLastColumn?: WithLastColumn, zeroBased?: boolean, isLetter?: IsLetter } = {}): RangeColumn<WithLastColumn, IsLetter> {
    const { withLastColumn = false, zeroBased = false, isLetter = false } = options,
      columns = this.partialRange.map(a1N => {
      const column = a1N.match(Regex.ColumnLetter.WithoutNumber)?.[0]
      if (column)
        if (!isLetter)
          return getColumnNum(column) - +zeroBased
      return column
    })
    return (withLastColumn
      ? columns
      : columns[0]) as RangeColumn<WithLastColumn, IsLetter>
  }

  /**
   * Nomor baris pertama (mulai dari 1), atau `NaN` kalau tidak ada nomor barisnya.
   * @param options.withLastRow - `true`: array `[baris pertama, baris terakhir]`; range satu bagian hanya berisi satu item (default `false`).
   */
  row<WithLastRow extends boolean = false>(options: { withLastRow?: WithLastRow } = {}): RangeRow<WithLastRow> {
    const { withLastRow = false } = options,
      rows = this.partialRange.map(a1N => parseInt(a1N.match(Regex.RowNumber)?.[0] as string))
    return (withLastRow
      ? rows
      : rows[0]) as RangeRow<WithLastRow>
  }

  /**
   * Jumlah kolom. `1` kalau range hanya satu bagian (`B2`), `Infinity` kalau salah satu sisinya tanpa huruf kolom (`B2:4`).
   */
  columnCount(): number {
    return this.count(Column)
  }

  /**
   * Jumlah baris. `1` kalau range hanya satu bagian (`B2`), `Infinity` kalau salah satu sisinya tanpa nomor baris (`B2:D`).
   */
  rowCount(): number {
    return this.count(Row)
  }

  /**
   * Jumlah kolom atau baris, dipakai `columnCount()` dan `rowCount()`.
   * @param type - `Column` menghitung kolom, `Row` menghitung baris.
   * @internal
   */
  count(type: typeof Column | typeof Row): number {
    const results = type === Column
      ? this.column({ withLastColumn: true })
      : this.row({ withLastRow: true })
    if (results.length < 2)
      return 1
    if (!results[0] || !results[1])
      return Infinity
    return subtract(results.reverse() as number[]) + 1
  }

  /**
   * Mengonversi string Notasi A1 menjadi format GridRange yang kompatibel dengan API.
   * Beroperasi secara lokal di RAM tanpa pemanggilan jaringan.
   * Sisi yang terbuka tidak diberi index akhir: `B2:4` sampai kolom terakhir, `B2:D` sampai baris terakhir.
   * @param sheetId - ID sheet untuk hasilnya; nama sheet di notasi A1 tidak dipakai. `null` menghasilkan error.
   * @return Objek JSON GridRange.
   */
  toGrid(sheetId: number | null): GridRange {
    if (sheetId === null)
      throw Error(localize({ id: 'Anda lupa mencantumkan sheet id', en: 'You forgot to give the sheet id' }))
    const cols = this.column({ withLastColumn: true }),
      rows = this.row({ withLastRow: true }),
      gridRange: GridRange = { sheetId }
    if (cols[0])
      gridRange.startColumnIndex = cols[0] - 1
    if (rows[0])
      gridRange.startRowIndex = rows[0] - 1
    if (cols[1] || (cols[0] && !rows[1]))
      gridRange.endColumnIndex = cols[1] ?? cols[0]
    if (rows[1] || (rows[0] && !cols[1]))
      gridRange.endRowIndex = rows[1] ?? rows[0]
    return gridRange
  }
}

/**
 * Membuat `KRange` dari notasi A1.
 * @param a1N - Notasi A1, dengan atau tanpa nama sheet (`'B2'`, `'A2:C'`, `'Sheet1!B2:D10'`).
 */
export function editRange(a1N: string): KRange {
  return new KRange(a1N)
}

/**
 * Mengonversi objek GridRange JSON API menjadi string Notasi A1.
 * Resolusi memori O(1) dan dilengkapi dengan sanitasi leksikal nama sheet.
 * @param sheet - Nama sheet.
 * @param gridRange - Objek JSON GridRange dari Sheets API.
 * @return Notasi A1 (Misal: "'MEI'!B2:D10").
 */
export function toA1Notation(sheet: string, gridRange: GridRange): string {
  // 3. Pemetaan Batas Koordinat (Manajemen Eksklusif API)
  Logger.log(gridRange)
  const hasStartCol = gridRange?.startColumnIndex !== undefined,
    hasEndCol = gridRange?.endColumnIndex !== undefined,
    hasStartRow = gridRange?.startRowIndex !== undefined,
    hasEndRow = gridRange?.endRowIndex !== undefined,
    startCol = hasStartCol ? getColumnLetter(gridRange.startColumnIndex! + 1) : '',
    endCol = hasEndCol ? getColumnLetter(gridRange.endColumnIndex!) : '',
    startRow = hasStartRow ? gridRange.startRowIndex! + 1 : '',
    endRow = hasEndRow ? gridRange.endRowIndex : ''

  // 4. Konstruksi String Memori
  let startCell = `${startCol}${startRow}`,
    endCell = `${endCol}${endRow}`,
    rangeNotation: string

  // Evaluasi Kolaps Koordinat (Menghindari "A1:A1", diganti menjadi "A1")
  if (startCell === endCell)
    rangeNotation = startCell
  else if (!startCell)
    rangeNotation = endCell
  else if (!endCell)
    rangeNotation = startCell
  else
    rangeNotation = `${startCell}:${endCell}`

  Logger.log(rangeNotation)

  // 5. Sanitasi Leksikal Nama Sheet (Wajib jika ada spasi/karakter khusus)
  if (sheet) {
    // Jika nama sheet memiliki karakter selain alfanumerik biasa, bungkus dengan kutip tunggal
    const needsQuotes = /[^a-zA-Z]/.test(sheet)
    const safeSheetName = needsQuotes ? `'${sheet}'` : sheet
    return `${safeSheetName}!${rangeNotation}`
  }

  return sheet + (rangeNotation ? `!${rangeNotation}` : '')
}
