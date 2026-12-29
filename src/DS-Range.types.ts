import type { SheetsV4 } from '@jund-fauz/google-apps-script-types'

export type GridRange = SheetsV4.GridRange

/** A column as a letter (`IsLetter` is `true`) or as a number. */
export type ColumnNotation<IsLetter> = IsLetter extends true ? string : number

/** The start column, or every column with `WithLastColumn`. `undefined`: the A1 notation has no column. */
export type RangeColumn<WithLastColumn, IsLetter> = WithLastColumn extends true
  ? Array<ColumnNotation<IsLetter> | undefined>
  : ColumnNotation<IsLetter> | undefined

/** The start row, or every row with `WithLastRow`. `NaN`: the A1 notation has no row. */
export type RangeRow<WithLastRow> = WithLastRow extends true ? number[] : number
