export type Event = {
  range: GoogleAppsScript.Spreadsheet.Range
  source: GoogleAppsScript.Spreadsheet.Spreadsheet
  /** Missing when the edited range has many cells, or when the cell is emptied */
  value?: string
  /** Missing when the edited range has many cells, or when the cell was empty */
  oldValue?: string
  user: GoogleAppsScript.Base.User
}

export type EventDetail = {
  sheet: string
  range: string
  /** A letter with `columnInLetter`, else a number */
  column: string | number
  row: number
  user: string
  value: string | undefined
  oldValue: string | undefined
}

export type RemoteEventDetail = EventDetail & { spreadsheetId: string }
