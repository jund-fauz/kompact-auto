import { subtract, localize } from '@jund-fauz/j-kompact'
import { getColumnLetter, getColumnNum } from './DS-Column.ts'
import { Regex } from './Z Type.ts'
import type { GridRange, RangeColumn, RangeRow } from './DS-Range.types.ts'

export class DSRange {
  a1N: string
  withSheet: boolean
  sheet: string
  partialRange: string[]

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

  column<WithLastColumn extends boolean = false, IsLetter extends boolean = false>(options: { withLastColumn?: WithLastColumn, zeroBased?: boolean, isLetter?: IsLetter } = {}): RangeColumn<WithLastColumn, IsLetter> {
    const { withLastColumn = false, zeroBased = false, isLetter = false } = options
    const columns = this.partialRange.map(a1N => {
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

  columnCount(): number {
    const columns = this.column({ withLastColumn: true })
    if (!columns[0] || columns.length < 2 || !columns[1])
      return 1
    return subtract(columns.reverse() as number[]) + 1
  }

  row<WithLastRow extends boolean = false>(options: { withLastRow?: WithLastRow } = {}): RangeRow<WithLastRow> {
    const { withLastRow = false } = options,
      rows = this.partialRange.map(a1N => parseInt(a1N.match(Regex.RowNumber)?.[0] as string))
    return (withLastRow
      ? rows
      : rows[0]) as RangeRow<WithLastRow>
  }

  rowCount(options: { needToFind?: boolean } = {}): number {
    const { needToFind = false } = options,
      rows = this.partialRange.map(a1N => a1N.match(Regex.RowNumber)?.[0])
    if (!rows?.[0] || rows.length < 2 || !rows?.[1])
      return needToFind ? Infinity : 1
    return subtract(rows.reverse() as string[]) + 1
  }

  /**
   * Mengonversi string Notasi A1 menjadi format GridRange yang kompatibel dengan API.
   * Beroperasi secara lokal di RAM tanpa pemanggilan jaringan.
   * @return Objek JSON GridRange.
   */
  toGrid(sheetId: number | null): GridRange {
    if (sheetId === null)
      throw Error(localize({ id: 'Anda lupa mencantumkan sheet id', en: 'You forgot to give the sheet id' }))
    const cols = this.column({ withLastColumn: true }),
      rows = this.row({ withLastRow: true }),
      gridRange: GridRange = { sheetId }
    if (cols[0]) {
      gridRange.startColumnIndex = cols[0] - 1
      gridRange.endColumnIndex = cols[0]
    }
    if (rows[0])
      gridRange.startRowIndex = rows[0] - 1
    if (cols[1])
      gridRange.endColumnIndex = cols[1]
    if (rows[1] || (rows[0] && !cols[1]))
      gridRange.endRowIndex = rows[1] ?? rows[0]
    return gridRange
  }
}

export function editRange(a1N: string): DSRange {
  return new DSRange(a1N)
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
