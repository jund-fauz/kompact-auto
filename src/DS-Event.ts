import { log } from '@jund-fauz/j-kompact'
import { getColumnLetter } from './DS-Column.ts'
import type { Event, EventDetail, RemoteEventDetail } from './DS-Event.types.ts'

/**
 * Mengubah event edit jadi object biasa, dan mencetak range, value, dan pengeditnya ke log.
 * @param e - Object event dari trigger `onEdit(e)`.
 * @param options.columnInLetter - `true`: `column` berupa huruf (`B`); `false`: nomor mulai dari 1 (default `false`).
 */
export function getEventDetail(e: Event, options: { columnInLetter?: boolean } = {}): EventDetail {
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

/**
 * Sama seperti `getEventDetail()`, ditambah `spreadsheetId`.
 * @param e - Object event dari trigger `onEdit(e)`.
 * @param options.columnInLetter - `true`: `column` berupa huruf (`B`); `false`: nomor mulai dari 1 (default `false`).
 */
export function getRemoteEventDetail(e: Event, options: { columnInLetter?: boolean } = {}): RemoteEventDetail {
  return {
    spreadsheetId: e.source.getId(),
    ...getEventDetail(e, options)
  }
}
