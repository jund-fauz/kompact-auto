import { beforeEach, describe, expect, it, vi } from 'vitest'
import { initKArray, KArray, KObject } from '@jund-fauz/j-kompact'
import { createGasMock } from './gas-mock.ts'
import { Column, Get, Header, Protection, Row, Sheet } from '../src/Z Type.ts'

// The Request Builder keeps Sheets.Spreadsheets when it loads: the globals are set before importing it
const mock = createGasMock()
for (const [name, value] of Object.entries(mock.globals))
  vi.stubGlobal(name, value)
const { createRequest, isSheetProtection, SpreadsheetManipulation } = await import('../src/DS-Request Builder.ts')

const request = (sheet: any = 'Data', options: any = {}) => createRequest('SPREADSHEET_ID', sheet, options)
const apiCalls = () => mock.calls.filter(call => call[0] !== 'get')

beforeEach(() => {
  mock.reset()
  delete (globalThis as any)._appCache
})

describe('createRequest', () => {
  it('selects the sheets and caches their ids', () => {
    const builder = request()
    expect(builder).toBeInstanceOf(SpreadsheetManipulation)
    expect([...builder.sheet]).toEqual(['Data'])
    expect(builder.sheetId.object).toEqual({ Data: 0, Rekap: 1 })
    expect([...request(['Data', 'Rekap'], { except: 'Rekap' }).sheet]).toEqual(['Data'])
    expect(mock.calls.filter(call => call[0] === 'get')).toHaveLength(1)
  })

  it('finds the spreadsheet by its title or uses the active one', () => {
    expect(createRequest('Laporan Bulanan', 'Data').spreadsheetId).toBe('FILE_ID')
    expect(createRequest(null, 'Data').spreadsheetId).toBe('SPREADSHEET_ID')
  })
})

describe('reading', () => {
  it('reads headers and columns', () => {
    expect([...request().headers()]).toEqual(['', 'Nama', 'Umur', 'Kota'])
    expect(request().column('Umur')).toBe(2)
    expect(request().column(['Nama', 'Kota'], { isLetter: true })).toEqual(['A', 'C'])
    expect((request().column(['Nama', 'Kota'], { withHeader: true, prefix: 'x' }) as KObject<number>).object).toEqual({ xNama: 1, xKota: 3 })
    expect(() => request().column('Tidak Ada')).toThrow('Kolom dengan judul Tidak Ada tidak ada pada sheet Data')
  })

  it('reads one value and many values', () => {
    expect(request().value('B2')).toBe(20)
    expect(request().value('Z99')).toBeUndefined()
    expect([...request().values('A2:A') as KArray<any>]).toEqual(['Ani', 'Budi', 'Caca', 'Dodi'])
    expect([...request().values([2, 1, { endColumn: 3 }]) as KArray<any>]).toEqual(['Ani', 20, 'Bogor'])
    expect(mock.calls.at(-1)).toEqual(['Values.batchGet', 'SPREADSHEET_ID', { ranges: ['Data!A2:C2'], valueRenderOption: 'FORMATTED_VALUE' }])
    expect([...request().values(['A1:A2', 'B1:B2'], { isAll: true, stack: 'vertical' }) as KArray<any>]).toEqual([['Nama'], ['Ani'], ['Umur'], [20]])
    expect((request().values([[2, 'Nama', { endColumn: 'Kota' }]], { isAll: true, assignKeyWith: Header }) as any).object)
      .toEqual({ nama: 'Ani', umur: 20, kota: 'Bogor' })
  })

  it('skips the rows hidden by a filter', () => {
    expect([...request().values('A2:A', { notFiltered: true }) as KArray<any>]).toEqual(['Ani', 'Budi', 'Dodi'])
    expect((request().values('A2:A', { notFiltered: true, withRows: true }) as any).object.rows).toEqual([[2, 3], [5, 5]])
  })

  it('reads the spreadsheet properties', () => {
    expect(request().max(Row)).toBe(1000)
    expect(request().max(Column, { isLetter: true })).toBe('Z')
    expect(request().timezone()).toBe('Asia/Jakarta')
    expect(request().namedRanges()[0]!.name).toBe('Judul')
    expect([...request().rangeProtection('kunci', Get) as KArray<any>]).toEqual([
      { protectedRangeId: 11, description: 'kunci', range: { sheetId: 0, startRowIndex: 0, endRowIndex: 1 }, sheet: 'Data' }
    ])
  })

  it('finds a row with a text finder', () => {
    expect(request().search(1, 1, 'Budi', Row)).toBe(3)
    expect(mock.calls).toContainEqual(['createTextFinder', 'A1:A', 'Budi'])
  })
})

describe('processSheet / processRange / toGridRange', () => {
  it('resolves sheets', () => {
    expect([...request().processSheet('Data, Rekap', 'Rekap')]).toEqual(['Data'])
    expect([...request().processSheet(['Data', 'Rekap'], null)]).toEqual(['Data', 'Rekap'])
  })

  it('resolves ranges', () => {
    expect([...request().processRange('A1:B2')]).toEqual(['Data!A1:B2'])
    expect([...request().processRange([2, 1, { endColumn: 3, untilLastRow: true }])]).toEqual(['Data!A2:C'])
    expect([...request().processRange([2, 'Nama', { endColumn: 'Kota' }])]).toEqual(['Data!A2:C2'])
    expect([...request().processRange([[1, 'Umur'], [3, ['Nama', 'Kota']]])]).toEqual(['Data!B1', 'Data!A3', 'Data!C3'])
    expect([...request().processRange('Judul')]).toEqual(['Data!A1:C1'])
    expect([...request(['Data', 'Rekap']).processRange('A1', { withoutSheet: true })]).toEqual(['A1'])
  })

  it('converts ranges to GridRange', () => {
    expect(request().toGridRange('Data', 'A1:C3')).toEqual({ sheetId: 0, startColumnIndex: 0, endColumnIndex: 3, startRowIndex: 0, endRowIndex: 3 })
    expect(isSheetProtection({ sheetId: 0 })).toBe(true)
    expect(isSheetProtection({ sheetId: 0, startRowIndex: 1 })).toBe(false)
  })
})

describe('writing (requests and run)', () => {
  it('sends value requests', () => {
    request().setValues('A1', [[1, 2]]).run()
    request().inputAsRaw().setValues('A1', [[1]]).run()
    request().empty('A2:C').run()
    request().append('A1', [[1]])
    expect(apiCalls()).toEqual([
      ['Values.batchUpdate', 'SPREADSHEET_ID', { data: [{ range: 'Data!A1', values: [[1, 2]] }], valueInputOption: 'USER_ENTERED' }],
      ['Values.batchUpdate', 'SPREADSHEET_ID', { data: [{ range: 'Data!A1', values: [[1]] }], valueInputOption: 'RAW' }],
      ['Values.batchClear', 'SPREADSHEET_ID', { ranges: ['Data!A2:C'] }],
      ['Values.append', 'SPREADSHEET_ID', 'Data!A1', { values: [[1]] }, { valueInputOption: 'USER_ENTERED', insertDataOption: 'INSERT_ROWS' }]
    ])
  })

  it('sends batchUpdate requests', () => {
    // Deleting rows or columns is sent right away, the other requests on run()
    request().delete(Row, { number: 3 }).merge('A1:B1').run()
    expect(apiCalls()).toEqual([
      ['batchUpdate', 'SPREADSHEET_ID', { requests: [{ deleteDimension: { range: { sheetId: 0, dimension: 'ROWS', startIndex: 2, endIndex: 3 } } }] }],
      ['batchUpdate', 'SPREADSHEET_ID', {
        requests: [{ mergeCells: { range: { sheetId: 0, startColumnIndex: 0, endColumnIndex: 2, startRowIndex: 0, endRowIndex: 1 }, mergeType: 'MERGE_ALL' } }]
      }]
    ])
  })

  it('protects and deletes protections', () => {
    request().protect({ description: 'x', editors: ['a@b.c'] }).run()
    request().delete(Protection, { key: 'kunci' } as any).run()
    expect(apiCalls().map(call => call[2].requests)).toEqual([
      [
        { deleteProtectedRange: { protectedRangeId: 12 } },
        { addProtectedRange: { protectedRange: { range: { sheetId: 0 }, description: 'x', editors: { users: ['a@b.c'] } } } }
      ],
      [{ deleteProtectedRange: { protectedRangeId: 11, range: { sheetId: 0, startRowIndex: 0, endRowIndex: 1 } } }]
    ])
  })

  it('deletes sheets right away', () => {
    request(['Data', 'Rekap']).delete(Sheet, { except: 'Data' } as any)
    expect(apiCalls()).toEqual([['batchUpdate', 'SPREADSHEET_ID', { requests: [{ deleteSheet: { sheetId: 1 } }] }]])
  })

  it('flattens added requests and drops the empty ones', () => {
    const builder = request().addRequests({ a: 1 } as any, [{ b: 2 }] as any)
    expect([...builder.requests]).toEqual([{ a: 1 }, { b: 2 }])
    builder.requests = initKArray([{}, { a: 1 }, null])
    builder.deleteInvalidRequest()
    expect([...builder.requests]).toEqual([{ a: 1 }])
    expect(() => request().batchUpdate({ requests: [] })).toThrow("Tidak ada request yang dikirim. Objek 'requests' kosong")
  })

  it('logs an empty run', () => {
    expect(request().run()).toEqual([])
    expect(mock.logs).toContain('Request kosong, tidak ada yang perlu dieksekusi')
  })
})
