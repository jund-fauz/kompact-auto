import type { ColumnNotation } from '../../Range/types/Range.ts'

export type Event = {
  range: GoogleAppsScript.Spreadsheet.Range
  source: GoogleAppsScript.Spreadsheet.Spreadsheet
  /** Tidak ada kalau range yang diedit berisi banyak cell, atau kalau cell-nya dikosongkan */
  value?: string
  /** Tidak ada kalau range yang diedit berisi banyak cell, atau kalau cell-nya tadinya kosong */
  oldValue?: string
  user: GoogleAppsScript.Base.User
}

/** `ColumnInLetter` bernilai `true`: `column` berupa huruf, `false`: angka. */
export type EventDetail<ColumnInLetter = boolean> = {
  sheet: string
  range: string
  /** Huruf dengan `columnInLetter`, selain itu angka */
  column: ColumnNotation<ColumnInLetter>
  row: number
  user: string
  value: string | undefined
  oldValue: string | undefined
}

export type RemoteEventDetail<ColumnInLetter = boolean> = EventDetail<ColumnInLetter> & { spreadsheetId: string }
