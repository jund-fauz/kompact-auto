import { beforeEach, describe, expect, it, vi } from 'vitest'
import { initArray, type KArray } from '@jund-fauz/j-kompact'
import { createGasMock, defaultData } from './gas-mock.ts'
import type { SheetsV4 } from '@jund-fauz/google-apps-script-types'
import type { CopyPasteOptions, RangeType, SheetType, SpreadsheetManipulationOptions } from '../src/DS-Request Builder.types.ts'
import { formula } from '../src/DS-Formula.ts'
import { Column, Get, Header, Protection, Row, Sheet } from '../src/Z Type.ts'

// The Request Builder keeps Sheets.Spreadsheets when it loads: the globals are set before importing it
const mock = createGasMock()
for (const [name, value] of Object.entries(mock.globals))
  vi.stubGlobal(name, value)
const { createRequest, isSheetProtection, SpreadsheetManipulation } = await import('../src/DS-Request Builder.ts')

const request = (sheet: SheetType = 'Data', options: SpreadsheetManipulationOptions = {}) => createRequest('SPREADSHEET_ID', sheet, options)
const apiCalls = () => mock.calls.filter(call => call[0] !== 'get')

beforeEach(() => {
  mock.reset()
  globalThis._appCache = undefined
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
    expect(request().column(['Nama', 'Kota'], { withHeader: true, prefix: 'x' }).object).toEqual({ xNama: 1, xKota: 3 })
    expect(() => request().column('Tidak Ada')).toThrow('Kolom dengan judul Tidak Ada tidak ada pada sheet Data')
  })

  it('reads one value and many values', () => {
    expect(request().value('B2')).toBe(20)
    expect(request().value('Z99')).toBeUndefined()
    expect([...request().values('A2:A')]).toEqual(['Ani', 'Budi', 'Caca', 'Dodi'])
    expect([...request().values([2, 1, { endColumn: 3 }])]).toEqual(['Ani', 20, 'Bogor'])
    expect(mock.calls.at(-1)).toEqual(['Values.batchGet', 'SPREADSHEET_ID', { ranges: ['Data!A2:C2'], valueRenderOption: 'FORMATTED_VALUE' }])
    expect([...request().values(['A1:A2', 'B1:B2'], { isAll: true, stack: 'vertical' })]).toEqual([['Nama'], ['Ani'], ['Umur'], [20]])
    expect(request().values([[2, 'Nama', { endColumn: 'Kota' }]], { isAll: true, assignKeyWith: Header }).object)
      .toEqual({ nama: 'Ani', umur: 20, kota: 'Bogor' })
  })

  it('skips the rows hidden by a filter', () => {
    expect([...request().values('A2:A', { notFiltered: true })]).toEqual(['Ani', 'Budi', 'Dodi'])
    expect(request().values('A2:A', { notFiltered: true, withRows: true }).object.rows).toEqual([[2, 3], [5, 5]])
  })

  it('skips the rows hidden by a filter view', () => {
    const data = defaultData(),
      read = (filterCriteria: SheetsV4.FilterCriteria) => {
        data.sheets.Data!.filterViews = [{ title: 'F', filterSpecs: [{ columnIndex: 2, filterCriteria }] }]
        mock.reset(data)
        return [...request().values('A2:C5', { isAll: true, notFiltered: true, filterViewName: 'F' })].map(row => row[0])
      }
    expect(read({ hiddenValues: ['Bogor'] })).toEqual(['Budi', 'Dodi'])
    // The mock has no background colors: every row has another color than the visible one
    expect(read({ visibleBackgroundColor: { red: 1 } })).toEqual([])
    expect(mock.calls.at(-1)).toEqual(['get', 'SPREADSHEET_ID', { fields: 'sheets(data(rowData(values(effectiveFormat(backgroundColor)))))', ranges: ['Data!C2:C5'] }])
  })

  it('reads the spreadsheet properties', () => {
    expect(request().max(Row)).toBe(1000)
    expect(request().max(Column, { isLetter: true })).toBe('Z')
    expect(request().timezone()).toBe('Asia/Jakarta')
    expect(request().namedRanges()[0]!.name).toBe('Judul')
    expect([...request().rangeProtection('kunci', Get)]).toEqual([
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
    expect([...request(['Data', 'Rekap']).processRange('A1', { withoutSheet: true })]).toEqual(['A1'])
  })

  // TODO: named ranges are turned off in processRange() (ff95326) until their parsing is fixed
  it.skip('resolves named ranges', () => {
    expect([...request().processRange('Judul')]).toEqual(['Data!A1:C1'])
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

  it('writes formulas', () => {
    request().setValues('A1', formula().set('SUM(B1:B3)')).run()
    expect(apiCalls()).toEqual([
      ['Values.batchUpdate', 'SPREADSHEET_ID', { data: [{ range: 'Data!A1', values: [['=SUM(B1:B3)']] }], valueInputOption: 'USER_ENTERED' }]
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
    request().delete(Protection, { key: 'kunci' }).run()
    expect(apiCalls().map(call => (call[2] as SheetsV4.BatchUpdateSpreadsheetRequest).requests)).toEqual([
      [
        { deleteProtectedRange: { protectedRangeId: 12 } },
        { addProtectedRange: { protectedRange: { range: { sheetId: 0 }, description: 'x', editors: { users: ['a@b.c'] } } } }
      ],
      [{ deleteProtectedRange: { protectedRangeId: 11, range: { sheetId: 0, startRowIndex: 0, endRowIndex: 1 } } }]
    ])
  })

  it('deletes sheets right away', () => {
    request(['Data', 'Rekap']).delete(Sheet, { except: 'Data' })
    expect(apiCalls()).toEqual([['batchUpdate', 'SPREADSHEET_ID', { requests: [{ deleteSheet: { sheetId: 1 } }] }]])
  })

  it('skips the sheets that do not exist', () => {
    // JUL would be sent as `{ deleteSheet: {} }`, which the Sheets API reads as the sheet with ID 0 (Data)
    request(['JUL', 'Rekap']).delete(Sheet)
    expect(apiCalls()).toEqual([['batchUpdate', 'SPREADSHEET_ID', { requests: [{ deleteSheet: { sheetId: 1 } }] }]])
    expect(mock.logs).toContain('Sheet JUL tidak ada. SKIP.')
    mock.reset()
    request(['JUL', 'Rekap']).merge('A1:B1').setValues('A1', 1).run()
    request().alignHorizontal('A1', 'LEFT', { sheet: ['JUL', 'Rekap'] }).run()
    expect(JSON.stringify(apiCalls())).not.toMatch(/JUL|"range":\{"start/)
    expect(JSON.stringify(request(['JUL', 'Rekap']).values('A1', { assignKeyWith: Sheet }))).toBe('{"Rekap":["Bulan"]}')
  })

  it('sends nothing when no selected sheet exists', () => {
    const only = () => request('JUL')
    only().delete(Sheet).delete(Row, { number: 1 }).delete(Protection).renameSheet('X').duplicateSheet('X')
      .insertAfter(1, Row).protect().merge('A1:B1').setValues('A1', 1).empty('A1').copyPaste('A1', { targetSheet: 'Data' }).run()
    only().append('A1', [[1]])
    expect([...only().values('A1')]).toEqual([])
    expect(only().value('A1')).toBeUndefined()
    expect([...request().values(['JUL!A1', 'Data!A1'])]).toEqual(['Nama'])
    expect(only().get({ fields: 'sheets(protectedRanges)' }).sheets).toHaveLength(0)
    expect(apiCalls()).toEqual([['Values.batchGet', 'SPREADSHEET_ID', { ranges: ['Data!A1'], valueRenderOption: 'FORMATTED_VALUE' }]])
  })

  it('finds a sheet made after its IDs were cached', () => {
    request()
    const data = defaultData()
    data.sheets.JUL = { sheetId: 7, values: [['Baru']] }
    mock.set(data)
    expect([...request('JUL').sheet]).toEqual(['JUL'])
    expect(mock.logs).not.toContain('Sheet JUL tidak ada. SKIP.')
  })

  it('flattens added requests and drops the empty ones', () => {
    const builder = request().addRequests({ a: 1 } as SheetsV4.Request, [{ b: 2 } as SheetsV4.Request])
    expect([...builder.requests]).toEqual([{ a: 1 }, { b: 2 }])
    builder.requests = initArray([{}, { a: 1 }, null]) as unknown as KArray<SheetsV4.Request>
    builder.deleteInvalidRequest()
    expect([...builder.requests]).toEqual([{ a: 1 }])
    expect(() => request().batchUpdate({ requests: [] })).toThrow("Tidak ada request yang dikirim. Objek 'requests' kosong")
  })

  it('logs an empty run', () => {
    expect(request().run()).toEqual([])
    expect(mock.logs).toContain('Request kosong, tidak ada yang perlu dieksekusi')
  })
})

describe('copyPaste', () => {
  const names = ['GRAB OVO', 'SHEET-0']
  const skipped = 'Jumlah target range & sumber range tidak sama. SKIP.'
  const copies = (range: RangeType, options: CopyPasteOptions = {}) => {
    const data = defaultData()
    names.forEach((name, no) => data.sheets[name] = { sheetId: 10 + no, values: [['Nama', 'Umur', 'Kota']] })
    mock.set(data)
    const cell = (grid?: SheetsV4.GridRange) => `${names[grid!.sheetId! - 10]}!${'ABCDEF'[grid!.startColumnIndex!]}`
    return [...request(names.join(', ')).copyPaste(range, options).requests]
      .map(({ copyPaste }) => `${cell(copyPaste!.source)} > ${cell(copyPaste!.destination)}`)
  }

  it('copies to the same range of the other sheets without targetRange', () => {
    expect(copies('A2:A3')).toEqual(['GRAB OVO!A > SHEET-0!A'])
    expect(copies('A2:A3', { sourceSheet: 'SHEET-0' })).toEqual(['SHEET-0!A > GRAB OVO!A'])
  })

  it('copies within each selected sheet with only targetRange', () => {
    expect(copies('A2:A10', { targetRange: 'C2' })).toEqual(['GRAB OVO!A > GRAB OVO!C', 'SHEET-0!A > SHEET-0!C'])
    expect(copies([2, 'Nama', { untilLastRow: true }], { targetRange: [2, 'Kota'] }))
      .toEqual(['GRAB OVO!A > GRAB OVO!C', 'SHEET-0!A > SHEET-0!C'])
    expect(copies(['A2:A3', 'B2:B3'], { targetRange: ['C2:C3', 'D2:D3'] }))
      .toEqual(['GRAB OVO!A > GRAB OVO!C', 'GRAB OVO!B > GRAB OVO!D', 'SHEET-0!A > SHEET-0!C', 'SHEET-0!B > SHEET-0!D'])
  })

  it('skips different range counts within the same sheets', () => {
    expect(copies('A1', { targetRange: ['C1', 'D1'] })).toEqual([])
    expect(mock.logs).toContain(skipped)
    expect(copies([2, ['Nama', 'Umur']], { targetRange: [2, 'Kota'] })).toEqual([])
  })

  it('pastes one range many times within one sheet', () => {
    expect(copies('A1', { targetRange: ['C1', 'D1'], sourceSheet: 'GRAB OVO', targetSheet: 'GRAB OVO' }))
      .toEqual(['GRAB OVO!A > GRAB OVO!C', 'GRAB OVO!A > GRAB OVO!D'])
    expect(mock.logs).not.toContain(skipped)
  })

  it('leaves the source sheet out of the targets when sourceSheet is given', () => {
    expect(copies('A2:A3', { targetRange: 'C2:C3', sourceSheet: 'GRAB OVO' })).toEqual(['GRAB OVO!A > SHEET-0!C'])
    expect(copies('A2:A3', { targetRange: 'C2:C3', sourceSheet: 'GRAB OVO', targetSheet: names }))
      .toEqual(['GRAB OVO!A > GRAB OVO!C', 'GRAB OVO!A > SHEET-0!C'])
  })

  it('uses the source ranges again in turn', () => {
    expect(copies(['A1', 'B1'], { targetRange: ['C1', 'D1', 'E1', 'F1'], sourceSheet: 'GRAB OVO', targetSheet: 'SHEET-0' }))
      .toEqual(['GRAB OVO!A > SHEET-0!C', 'GRAB OVO!B > SHEET-0!D', 'GRAB OVO!A > SHEET-0!E', 'GRAB OVO!B > SHEET-0!F'])
  })
})
