export type Event = {
  range: GoogleAppsScript.Spreadsheet.Range
  source: GoogleAppsScript.Spreadsheet.Spreadsheet
  value: any
  oldValue: any
  user: GoogleAppsScript.Base.User
}
