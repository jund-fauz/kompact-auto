import type { SheetsV4 } from '@jund-fauz/google-apps-script-types'

export type GridRange = SheetsV4.GridRange

/** Kolom berupa huruf (`IsLetter` bernilai `true`) atau angka. */
export type ColumnNotation<IsLetter> = IsLetter extends true ? string : number

/** Kolom awal, atau semua kolom dengan `WithLastColumn`. `undefined`: notasi A1-nya tidak punya kolom. */
export type RangeColumn<WithLastColumn, IsLetter> = WithLastColumn extends true
  ? Array<ColumnNotation<IsLetter> | undefined>
  : ColumnNotation<IsLetter> | undefined

/** Baris awal, atau semua baris dengan `WithLastRow`. `NaN`: notasi A1-nya tidak punya baris. */
export type RangeRow<WithLastRow> = WithLastRow extends true ? number[] : number
