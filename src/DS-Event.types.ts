export type Event = {
  range: GoogleAppsScript.Spreadsheet.Range
  source: GoogleAppsScript.Spreadsheet.Spreadsheet
  /** Tidak ada kalau range yang diedit berisi banyak cell, atau kalau cell-nya dikosongkan */
  value?: string
  /** Tidak ada kalau range yang diedit berisi banyak cell, atau kalau cell-nya tadinya kosong */
  oldValue?: string
  user: GoogleAppsScript.Base.User
}

export type EventDetail = {
  sheet: string
  range: string
  /** Huruf dengan `columnInLetter`, selain itu angka */
  column: string | number
  row: number
  user: string
  value: string | undefined
  oldValue: string | undefined
}

export type RemoteEventDetail = EventDetail & { spreadsheetId: string }
