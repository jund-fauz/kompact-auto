import { describe, expect, it } from 'vitest'
import { initObject } from '@jund-fauz/j-kompact'
import { toSheetsAPIColor } from '../src/Spreadsheet/API/Color.ts'
import { getColumnIndex, getColumnLetter, getColumnNum } from '../src/Spreadsheet/Range/Column.ts'
import { toSpreadsheetDate } from '../src/Spreadsheet/API/Date.ts'
import { formula } from '../src/Spreadsheet/API/Formula.ts'
import { buildPayload, fields } from '../src/Spreadsheet/API/Get Fields/Functions.ts'
import { editRange, toA1Notation } from '../src/Spreadsheet/Range/Range.ts'

describe('DS-Column', () => {
  it('converts column numbers and letters', () => {
    expect(getColumnLetter(1)).toBe('A')
    expect(getColumnLetter(28)).toBe('AB')
    expect(getColumnLetter('C')).toBe('C')
    expect(() => getColumnLetter(0)).toThrow('Parameter tidak valid')
    expect(getColumnNum('ab')).toBe(28)
    expect(getColumnIndex('B')).toBe(1)
  })
})

describe('DS-Color', () => {
  it('converts hex colors for the Sheets API', () => {
    expect(toSheetsAPIColor('#f0a')).toEqual({ red: 1, green: 0, blue: 170 / 255 })
    expect(toSheetsAPIColor('ffffff')).toEqual({ red: 1, green: 1, blue: 1 })
  })
})

describe('DS-Date', () => {
  it('converts dates to spreadsheet serial numbers', () => {
    expect(toSpreadsheetDate('2024-03-15')).toBe(45366)
    expect(toSpreadsheetDate(new Date(Date.UTC(2024, 2, 15, 12)))).toBe(45366.5)
    expect(toSpreadsheetDate(new Date(Date.UTC(2024, 2, 15, 12)), true)).toBe(45366)
  })
})

describe('DS-Range', () => {
  it('reads columns and rows of an A1 notation', () => {
    const range = editRange('Sheet1!B2:D10')
    expect(range.sheet).toBe('Sheet1')
    expect(range.column()).toBe(2)
    expect(range.column({ withLastColumn: true, isLetter: true })).toEqual(['B', 'D'])
    expect(range.column({ zeroBased: true })).toBe(1)
    expect(range.columnCount()).toBe(3)
    expect(range.row({ withLastRow: true })).toEqual([2, 10])
    expect(range.rowCount()).toBe(9)
    expect(editRange('B:D').rowCount()).toBe(Infinity)
    expect(editRange('B2').columnCount()).toBe(1)
    expect(editRange('B2').rowCount()).toBe(1)
  })

  it('counts an open side of a range as Infinity', () => {
    const counts = (a1N: string) => [editRange(a1N).columnCount(), editRange(a1N).rowCount()]
    expect(counts('B2:4')).toEqual([Infinity, 3])
    expect(counts('2:4')).toEqual([Infinity, 3])
    expect(counts('B2:D')).toEqual([3, Infinity])
    expect(counts('B:D')).toEqual([3, Infinity])
    expect(editRange('B2:4').toGrid(1)).toEqual({ sheetId: 1, startColumnIndex: 1, startRowIndex: 1, endRowIndex: 4 })
    expect(editRange('B2:D').toGrid(1)).toEqual({ sheetId: 1, startColumnIndex: 1, endColumnIndex: 4, startRowIndex: 1 })
  })

  it('converts between A1 notation and GridRange', () => {
    expect(editRange('S!B2:D10').toGrid(7)).toEqual({ sheetId: 7, startColumnIndex: 1, endColumnIndex: 4, startRowIndex: 1, endRowIndex: 10 })
    expect(editRange('A1').toGrid(1)).toEqual({ sheetId: 1, startColumnIndex: 0, endColumnIndex: 1, startRowIndex: 0, endRowIndex: 1 })
    expect(() => editRange('A1').toGrid(null)).toThrow('sheet id')
    expect(toA1Notation('My Sheet', { sheetId: 1, startColumnIndex: 1, endColumnIndex: 4, startRowIndex: 1, endRowIndex: 10 })).toBe("'My Sheet'!B2:D10")
    expect(toA1Notation('Data', { sheetId: 1, startColumnIndex: 0, endColumnIndex: 1, startRowIndex: 0, endRowIndex: 1 })).toBe('Data!A1')
  })
})

describe('DS-Formula', () => {
  it('builds formulas', () => {
    expect(formula().date(2024, 3, 15).toString()).toBe('=DATE(2024, 3, 15)')
    expect(formula().set('SUM(A1:A3)').toString()).toBe('=SUM(A1:A3)')
    expect(formula().set('SUM(A1:A3)').build()).toBe('=SUM(A1:A3)')
  })
})

describe('DS-Get Fields', () => {
  it('builds the fields of a Sheets API request', () => {
    expect(buildPayload(initObject({ sheets: initObject({ properties: ['title'] }) }))).toBe('sheets(properties(title))')
    expect(buildPayload(fields().sheets().properties().title())).toBe('sheets(properties(title))')
    expect(buildPayload(fields().sheets().protectedRange().id().description().then())).toBe('sheets(protectedRanges(protectedRangeId,description))')
  })
})
