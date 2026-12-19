import { log } from '@jund-fauz/j-kompact'
import { getColumnLetter } from './DS-Column.ts'

export type Event = {
  range: GoogleAppsScript.Spreadsheet.Range
  source: GoogleAppsScript.Spreadsheet.Spreadsheet
  value: any
  oldValue: any
  user: GoogleAppsScript.Base.User
}

export function getEventDetail(e: Event, options: { columnInLetter?: boolean } = {}): Record<string, any> {
  const { columnInLetter = false } = options,
    range = e.range,
    sheet = range.getSheet().getName(),
    column = range.getColumn()
  log('Range:', sheet + '!' + range.getA1Notation(), '\nValue:', e.value, '\nEdited by:', e.user.getEmail())
  return {
    sheet,
    range: `${sheet}!${range.getA1Notation()}`,
    column: columnInLetter ? getColumnLetter(column) : column,
    row: range.getRow(),
    user: e.user.getEmail(),
    value: e.value,
    oldValue: e.oldValue,
  }
}

export function getRemoteEventDetail(e: Event, options: { columnInLetter?: boolean } = {}): Record<string, any> {
  return {
    spreadsheetId: e.source.getId(),
    ...getEventDetail(e,  options)
  }
}
