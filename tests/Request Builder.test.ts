import { beforeEach, describe, expect, it, vi } from 'vitest'
import { initArray, initDate, type KArray, Monthly, shortMonths } from '@jund-fauz/j-kompact'
import { createGasMock, defaultData } from './gas-mock.ts'
import type { SheetsV4 } from '@jund-fauz/google-apps-script-types'
import type { CellValue, CopyPasteOptions, HeaderPosition, RangeType, SheetType, SpreadsheetManipulationOptions, ValuesInput } from '../src/DS-Request Builder.types.ts'
import { formula } from '../src/DS-Formula.ts'
import { Add, Column, Delete, Get, Header, Protection, Row, Sheet, Update } from '../src/Z Type.ts'

// Request Builder menyimpan Sheets.Spreadsheets saat dimuat: global-nya diisi sebelum meng-import-nya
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

  it('keeps the month names when Monthly is used with except', () => {
    const months = [...shortMonths],
      data = defaultData()
    data.sheets = Object.fromEntries(months.map((name, index) => [name, { sheetId: index + 10, values: [[name]] }]))
    mock.reset(data)
    expect([...request(Monthly, { except: 'JAN' }).sheet]).toEqual(months.slice(1))
    expect([...shortMonths]).toEqual(months)
    expect([...request(Monthly).sheet]).toEqual(months)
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

  it('reads ranges without an end column', () => {
    const rows = (ranges: RangeType) => [...request().values(ranges, { isAll: true })],
      byHeader = (range: string) => (JSON.parse as (text: string) => Record<string, CellValue[]>)(JSON.stringify(request().values(range, { isAll: true, assignKeyWith: Header })))
    expect(rows('A2:C3')).toEqual([['Ani', 20, 'Bogor'], ['Budi', 30, 'Depok']])
    expect(rows('A2:3')).toEqual([['Ani', 20, 'Bogor'], ['Budi', 30, 'Depok']])
    expect(rows(['A2:3', 'A2:B3'])).toEqual([['Ani', 20, 'Bogor', 'Ani', 20], ['Budi', 30, 'Depok', 'Budi', 30]])
    expect(byHeader('A2:3')).toEqual({ nama: ['Ani', 'Budi'], umur: [20, 30], kota: ['Bogor', 'Depok'] })
    expect(byHeader('B2:3')).toEqual({ umur: [20, 30], kota: ['Bogor', 'Depok'] })
    // Mulai setelah header terakhir
    expect(byHeader('F2:3')).toEqual({})
  })

  it('fills the short rows up to the longest one', () => {
    const data = defaultData()
    data.sheets.Data!.values[2] = ['Budi']
    mock.reset(data)
    expect([...request().values('A2:3', { isAll: true })]).toEqual([['Ani', 20, 'Bogor'], ['Budi', '', '']])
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
    // Mock tidak punya warna latar: warna setiap baris berbeda dari warna yang terlihat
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
    expect(() => request().search(3, 1, 'Depok', Column)).not.toThrow()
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

  // TODO: named range dimatikan di processRange() (ff95326) sampai parsing-nya diperbaiki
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

  it('fills an open range up to the last row or column with content', () => {
    const written = (range: RangeType, sheet: SheetType = 'Data') => {
      mock.calls.length = 0
      request(sheet).setValues(range, 'x').run()
      const [, , body] = apiCalls()[0] as [string, string, { data: SheetsV4.ValueRange[] }]
      return body.data.map(({ range, values }) => [range, values!.length, values![0]!.length])
    }
    expect(written('A2:C')).toEqual([['Data!A2:C', 4, 3]])
    expect(written('A2:4')).toEqual([['Data!A2:4', 3, 3]])
    expect(written([2, 2, { untilLastColumn: true }])).toEqual([['Data!B2:2', 1, 2]])
    expect(written('A2:B', ['Data', 'Rekap'])).toEqual([['Data!A2:B', 4, 2], ['Rekap!A2:B', 2, 2]])
    // Mulai setelah baris terakhir yang berisi: satu baris
    expect(written('A9:B')).toEqual([['Data!A9:B', 1, 2]])
  })

  it('gives each range its own value in every sheet', () => {
    const written = (ranges: RangeType, values: ValuesInput, sheet: SheetType = ['Data', 'Rekap']) =>
      [...request(sheet).setValues(ranges, values).valueRequests].map(({ range, values }) => [range, values])
    expect(written(['A2', 'B2'], ['p', 'q'])).toEqual([
      ['Data!A2', [['p']]], ['Data!B2', [['q']]], ['Rekap!A2', [['p']]], ['Rekap!B2', [['q']]]
    ])
    expect(written(['A2:B2', 'A3:B3'], [[1, 2], [3, 4]])).toEqual([
      ['Data!A2:B2', [[1, 2]]], ['Data!A3:B3', [[3, 4]]], ['Rekap!A2:B2', [[1, 2]]], ['Rekap!A3:B3', [[3, 4]]]
    ])
    expect(written([[2, 1], [2, 2]], ['p', 'q'])).toEqual([
      ['Data!A2', [['p']]], ['Data!B2', [['q']]], ['Rekap!A2', [['p']]], ['Rekap!B2', [['q']]]
    ])
    // Header yang tidak ada dilewati tanpa menggeser value range setelahnya
    expect(written([[2, 'Tidak Ada'], [2, 'Umur']], ['p', 'q'], 'Data')).toEqual([['Data!B2', [['q']]]])
    expect(written([[2, 'Nama'], [2, 'Total']], ['p', 'q'])).toEqual([['Data!A2', [['p']]], ['Rekap!B2', [['q']]]])
  })

  it('writes formulas', () => {
    request().setValues('A1', formula().set('SUM(B1:B3)')).run()
    expect(apiCalls()).toEqual([
      ['Values.batchUpdate', 'SPREADSHEET_ID', { data: [{ range: 'Data!A1', values: [['=SUM(B1:B3)']] }], valueInputOption: 'USER_ENTERED' }]
    ])
  })

  it('sends batchUpdate requests', () => {
    // Penghapusan baris atau kolom langsung dikirim, request lain saat run()
    request().delete(Row, { number: 3 }).merge('A1:B1').run()
    expect(apiCalls()).toEqual([
      ['batchUpdate', 'SPREADSHEET_ID', { requests: [{ deleteDimension: { range: { sheetId: 0, dimension: 'ROWS', startIndex: 2, endIndex: 3 } } }] }],
      ['batchUpdate', 'SPREADSHEET_ID', {
        requests: [{ mergeCells: { range: { sheetId: 0, startColumnIndex: 0, endColumnIndex: 2, startRowIndex: 0, endRowIndex: 1 }, mergeType: 'MERGE_ALL' } }]
      }]
    ])
  })

  describe('columns by header name', () => {
    /** `Umur` ada di kolom 2 sheet Data dan kolom 1 sheet Rekap; `B` ada di kolom 3 sheet Data */
    const twoSheets = () => {
      const data = defaultData()
      data.sheets.Data!.values[0] = ['Nama', 'Umur', 'B']
      data.sheets.Rekap!.values[0] = ['Umur', 'Nama']
      mock.reset(data)
      return data
    }
    const sent = () => apiCalls()
      .filter(call => call[0] === 'batchUpdate')
      .flatMap(call => (call[2] as SheetsV4.BatchUpdateSpreadsheetRequest).requests!)

    it('finds the header in each sheet', () => {
      twoSheets()
      const both = request(['Data', 'Rekap'])
      both.toggleView(Column, false, { columnOrRow: 'Umur', count: 2 }).resize('Umur', 54).move('Umur', Column, 'Nama').run()
      both.insertAfter('Umur', Column)
      const range = (sheetId: number, startIndex: number, count = 1) => ({ sheetId, dimension: 'COLUMNS', startIndex, endIndex: startIndex + count })
      expect(sent()).toEqual([
        // move() langsung dikirim, antreannya saat run()
        { moveDimension: { source: range(0, 1), destinationIndex: 0 } },
        { moveDimension: { source: range(1, 0), destinationIndex: 1 } },
        { updateDimensionProperties: { range: range(0, 1, 2), properties: { hiddenByUser: true }, fields: 'hiddenByUser' } },
        { updateDimensionProperties: { range: range(1, 0, 2), properties: { hiddenByUser: true }, fields: 'hiddenByUser' } },
        { updateDimensionProperties: { range: range(0, 1), properties: { pixelSize: 54 }, fields: 'pixelSize' } },
        { updateDimensionProperties: { range: range(1, 0), properties: { pixelSize: 54 }, fields: 'pixelSize' } },
        { insertDimension: { range: range(0, 2), inheritFromBefore: true } },
        { insertDimension: { range: range(1, 1), inheritFromBefore: true } }
      ])
    })

    it('never reads a string as a column letter', () => {
      expect(() => request().insertAfter('B', Column)).toThrow('Kolom dengan judul B tidak ada pada sheet Data')
      expect(() => request().toggleView(Column, false, { columnOrRow: 'B' })).toThrow('Kolom dengan judul B')
      expect(() => request().move('Nama', Column, 'B')).toThrow('Kolom dengan judul B')
      expect(sent()).toEqual([])
      twoSheets()
      expect([...request().processRange([2, 'B'])]).toEqual(['Data!C2'])
    })

    it('keeps the numbers as they are and refuses a string row', () => {
      request().toggleView(Column, true, { columnOrRow: 2 }).move(2, Column, 0).run()
      request().insertAfter(2, Column)
      expect(sent()).toMatchObject([
        { moveDimension: { source: { startIndex: 2, endIndex: 3 }, destinationIndex: 0 } },
        { updateDimensionProperties: { range: { startIndex: 1, endIndex: 2 } } },
        { insertDimension: { range: { startIndex: 2, endIndex: 3 } } }
      ])
      expect(() => request().insertAfter('2', Row)).toThrow('Baris 2 tidak valid')
      expect(() => request().move(1, Row, '2')).toThrow('Baris 2 tidak valid')
    })

    it('picks one of the columns with the same header', () => {
      const data = defaultData()
      data.sheets.Data!.values = [['Total', 'Nama', 'Total', 'Total'], ['Nama', 'Total', 'Total']]
      mock.reset(data)
      const builder = request(), start = (options: HeaderPosition) => {
        mock.calls.length = 0
        builder.toggleView(Column, false, { columnOrRow: 'Total', ...options }).resize('Total', 54, options)
          .filter('A1:D5', 'Total', {}, options).run()
        builder.insertAfter('Total', Column, options)
        const [view, size, , filter, insert] = sent()
        return [
          view!.updateDimensionProperties!.range!.startIndex! + 1,
          size!.updateDimensionProperties!.range!.startIndex! + 1,
          Number(Object.keys(filter!.setBasicFilter!.filter!.criteria!)[0]) + 1,
          insert!.insertDimension!.range!.startIndex
        ]
      }
      expect(start({})).toEqual([1, 1, 1, 1])
      expect(start({ headerOrder: 2 })).toEqual([3, 3, 3, 3])
      expect(start({ isLastHeader: true })).toEqual([4, 4, 4, 4])
      expect(start({ headerRow: 2, headerOrder: 2 })).toEqual([3, 3, 3, 3])
      expect(() => builder.resize('Total', 54, { headerOrder: 4 })).toThrow('Kolom dengan judul Total tidak ada')

      mock.calls.length = 0
      builder.move('Total', Column, 'Nama', { headerOrder: 2 })
      builder.move('Nama', Column, 'Total', { toHeaderOrder: 3 })
      builder.move('Total', Column, 'Total', { isToLastHeader: true })
      expect(sent().map(({ moveDimension }) => [moveDimension!.source!.startIndex, moveDimension!.destinationIndex])).toEqual([[2, 1], [1, 3], [0, 3]])
    })

    it('keeps the headerOrder of the filtered range for the range', () => {
      const data = defaultData()
      data.sheets.Data!.values[0] = ['Total', 'Nama', 'Total']
      mock.reset(data)
      request().filter([1, 'Total', { headerOrder: 2, endRow: 5 }], 'Nama', {}).run()
      expect(sent()[1]).toMatchObject({ setBasicFilter: { filter: { range: { startColumnIndex: 2 }, criteria: { 1: {} } } } })
    })

    it('reads the headers again after the columns change', () => {
      const data = defaultData(), builder = request(),
        columns = () => [builder.column('Umur'), builder.processRange([2, 'Umur'])[0]]
      expect(columns()).toEqual([2, 'Data!B2'])
      builder.move('Umur', Column, 0)
      data.sheets.Data!.values[0] = ['Umur', 'Nama', 'Kota']
      mock.set(data)
      builder.run()
      expect(columns()).toEqual([1, 'Data!A2'])
      data.sheets.Data!.values[0] = ['Baru', 'Umur', 'Nama', 'Kota']
      mock.set(data)
      builder.insertAfter(1, Column)
      expect(columns()).toEqual([2, 'Data!B2'])
    })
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

  it('replaces its own protection when protect runs twice', () => {
    const data = defaultData(),
      builder = request(),
      protect = () => builder.protect({ editors: ['a@b.c'] })
    protect().run()
    data.sheets.Data!.protectedRanges = [{ protectedRangeId: 99, range: { sheetId: 0 } }]
    mock.set(data)
    protect()
    expect(builder.requests[0]).toEqual({ deleteProtectedRange: { protectedRangeId: 99 } })
    // Beberapa protect() sebelum run() cukup membaca sekali
    const reads = () => mock.calls.filter(call => call[0] === 'get').length, before = reads()
    protect()
    expect(reads()).toBe(before)
  })

  it('rejects 0 as a row or column', () => {
    for (const range of [[0, 1], [1, 0], [1, [1, 0]], [1, 1, { endRow: 0 }], [1, 1, { endColumn: 0 }], [[1, 1], [1, 0]]] as RangeType[])
      expect(() => request().processRange(range)).toThrow('Baris dan kolom dimulai dari 1')
    expect([...request().processRange([2, 1, { endColumn: 3 }])]).toEqual(['Data!A2:C2'])
  })

  it('writes the date in the last column of every sheet', () => {
    const builder = request(['Data', 'Rekap'])
    builder.updateDate(initDate(new Date(2026, 0, 5)))
    expect([...builder.valueRequests.map(({ range }) => range)]).toEqual(['Data', 'Rekap'].flatMap(sheet => [1, 2].map(row => `${sheet}!${request(sheet).max(Column, { isLetter: true })}${row}`)))
  })

  it('skips the sheets without protections in rangeProtection', () => {
    const data = defaultData()
    data.sheets.Data!.protectedRanges!.forEach(prot => prot.editors = { users: ['a@b.c'] })
    mock.reset(data)
    const both = () => request(['Data', 'Rekap'])
    expect([...both().rangeProtection('kunci', Get)].map(({ protectedRangeId, sheet }) => [protectedRangeId, sheet])).toEqual([[11, 'Data']])
    expect([...request('Rekap').rangeProtection('kunci', Get)]).toEqual([])
    for (const action of [Add, Update, Delete] as const) {
      const builder = both()
      builder.rangeProtection('kunci', action, { editors: ['b@b.c'] })
      expect(builder.requests).toHaveLength(1)
    }
  })

  it('deletes sheets right away', () => {
    request(['Data', 'Rekap']).delete(Sheet, { except: 'Data' })
    expect(apiCalls()).toEqual([['batchUpdate', 'SPREADSHEET_ID', { requests: [{ deleteSheet: { sheetId: 1 } }] }]])
  })

  const fiveSheets = () => {
    const data = defaultData()
    data.sheets = Object.fromEntries(['A', 'B', 'C', 'D', 'E'].map((name, index) => [name, { sheetId: index + 10, values: [[name]] }]))
    return data
  }
  /** Urutan setelah semua pemanggilan, dengan aturan index Sheets API (dihitung sebelum pemindahan) */
  const orderAfter = (sheets: string[], move: (builder: InstanceType<typeof SpreadsheetManipulation>) => unknown) => {
    mock.reset(fiveSheets())
    globalThis._appCache = undefined
    move(request(sheets))
    const order = Object.values(fiveSheets().sheets).map(sheet => sheet.sheetId)
    apiCalls().flatMap(call => (call[2] as SheetsV4.BatchUpdateSpreadsheetRequest).requests!).forEach(({ updateSheetProperties }) => {
      const { sheetId, index } = updateSheetProperties!.properties!, current = order.indexOf(sheetId!)
      order.splice(current, 1)
      order.splice(index! > current ? index! - 1 : index!, 0, sheetId!)
    })
    return order.map(id => 'ABCDE'[id - 10]).join('')
  }

  it('places the sheets before another one right away', () => {
    const place = (sheets: string[], before: string) => orderAfter(sheets, builder => builder.placeSheetBefore(before))
    expect(place(['E'], 'B')).toBe('AEBCD')
    expect(place(['A'], 'D')).toBe('BCADE')
    expect(place(['A', 'B'], 'E')).toBe('CDABE')
    expect(place(['A', 'E', 'D'], 'C')).toBe('BAEDC')
    expect(place(['C', 'E'], 'C')).toBe('ABECD')
    mock.reset(fiveSheets())
    request('A').placeSheetBefore('A').placeSheetBefore('Z')
    expect(apiCalls()).toEqual([])
    expect(mock.logs).toContain('Sheet Z tidak ada. SKIP.')
  })

  it('moves the sheets to a position right away', () => {
    const move = (sheets: string[], position: number) => orderAfter(sheets, builder => builder.changeSheetPosition(position))
    expect(move(['A'], 3)).toBe('BCADE')
    expect(move(['D'], 2)).toBe('ADBCE')
    expect(move(['C'], 3)).toBe('ABCDE')
    expect(move(['A'], 5)).toBe('BCDEA')
    expect(move(['A', 'D'], 3)).toBe('BCADE')
    expect(move(['E', 'A'], 2)).toBe('BEACD')
    // Terlalu jauh ke kanan: jadi sheet paling kanan
    expect(move(['A', 'B'], 5)).toBe('CDEAB')
    mock.reset()
    request('JUL').changeSheetPosition(1)
    expect(apiCalls()).toEqual([])
  })

  it('duplicates and renames the sheets right away', () => {
    const titles = () => apiCalls().filter(call => call[0] === 'batchUpdate')
        .map(call => (call[2] as SheetsV4.BatchUpdateSpreadsheetRequest).requests!.map(({ updateSheetProperties }) => updateSheetProperties!.properties)),
      copied = () => apiCalls().filter(call => call[0] === 'Sheets.copyTo').map(call => call[2])
    request().renameSheet('Baru')
    expect(titles()).toEqual([[{ sheetId: 0, title: 'Baru' }]])
    mock.reset()
    request(['Data', 'Rekap']).renameSheet(name => `${name} lama`)
    expect(titles()).toEqual([[{ sheetId: 0, title: 'Data lama' }, { sheetId: 1, title: 'Rekap lama' }]])
    mock.reset()
    const single = request().duplicateSheet('Salinan')
    expect([...single.sheet]).toEqual(['Salinan'])
    expect(copied()).toEqual([0])
    expect(titles()).toEqual([[{ sheetId: single.sheetId.object.Salinan, title: 'Salinan' }]])
    mock.reset()
    const many = request(['Data', 'Rekap']).duplicateSheet(name => `${name} salinan`),
      ids = many.sheetId.object
    expect([...many.sheet]).toEqual(['Data salinan', 'Rekap salinan'])
    expect(copied()).toEqual([0, 1])
    expect(ids['Data salinan']).not.toBe(ids['Rekap salinan'])
    expect(titles()).toEqual([[{ sheetId: ids['Data salinan'], title: 'Data salinan' }, { sheetId: ids['Rekap salinan'], title: 'Rekap salinan' }]])
  })

  it('selects the renamed sheets by their new names', () => {
    const renamed = request(['Data', 'Rekap'], { headerRow: { Data: 2 } }).renameSheet(name => `${name} lama`)
    expect([...renamed.sheet]).toEqual(['Data lama', 'Rekap lama'])
    expect(renamed.sheetId.object).toEqual({ 'Data lama': 0, 'Rekap lama': 1 })
    expect(renamed.headerRow.object).toEqual({ 'Data lama': 2 })
    // Hanya satu yang terpilih: sheet lain tidak berubah
    const one = request().renameSheet('Baru').setValues('A1', 1)
    expect(one.sheetId.object).toEqual({ Baru: 0, Rekap: 1 })
    expect([...one.valueRequests]).toEqual([{ range: 'Baru!A1', values: [[1]] }])
    // Nama yang saling bertukar: lewat nama sementara, karena Sheets API menolak nama yang masih dipakai
    mock.reset()
    expect(request(['Data', 'Rekap']).renameSheet(name => name === 'Data' ? 'Rekap' : 'Data').sheetId.object).toEqual({ Rekap: 0, Data: 1 })
    const [, , body] = apiCalls()[0] as [string, string, SheetsV4.BatchUpdateSpreadsheetRequest]
    expect(body.requests!.map(({ updateSheetProperties }) => updateSheetProperties!.properties)).toEqual([
      { sheetId: 0, title: expect.stringContaining('#TEMP#0') }, { sheetId: 1, title: expect.stringContaining('#TEMP#1') },
      { sheetId: 0, title: 'Rekap' }, { sheetId: 1, title: 'Data' }
    ])
  })

  it('refuses one new name for many sheets before sending anything', () => {
    for (const method of ['duplicateSheet', 'renameSheet'] as const) {
      expect(() => request(['Data', 'Rekap'])[method]('X')).toThrow('Ada 2 sheet yang terpilih')
      expect(() => request(['Data', 'Rekap'])[method](() => 'X')).toThrow('Nama baru X dipakai untuk lebih dari satu sheet')
    }
    expect(apiCalls()).toEqual([])
  })

  it('refuses a new name that another sheet has', () => {
    const used = 'sudah dipakai sheet lain'
    expect(() => request().duplicateSheet('Rekap')).toThrow(`Nama baru Rekap ${used}`)
    expect(() => request().duplicateSheet('Data')).toThrow(used)
    expect(() => request().duplicateSheet('rekap')).toThrow(used)
    expect(() => request().renameSheet('Rekap')).toThrow(used)
    // Sheet yang dibuat setelah cache terisi
    const builder = request(), data = defaultData()
    data.sheets.JUL = { sheetId: 7, values: [] }
    mock.set(data)
    expect(() => builder.duplicateSheet('JUL')).toThrow(used)
    expect(apiCalls()).toEqual([])
    // Nama sendiri dengan huruf yang berbeda
    expect([...request().renameSheet('DATA').sheet]).toEqual(['DATA'])
  })

  it('keeps the copies selected when their rename fails', () => {
    const { Spreadsheets } = mock.globals.Sheets, { batchUpdate } = Spreadsheets
    Spreadsheets.batchUpdate = () => { throw Error('gagal') }
    try {
      const copy = request('Data', { withoutRetry: true }).duplicateSheet('Baru').setValues('A1', 1)
      expect([...copy.valueRequests]).toEqual([{ range: 'Copy of Data!A1', values: [[1]] }])
    } finally {
      Spreadsheets.batchUpdate = batchUpdate
    }
  })

  it('skips the sheets that do not exist', () => {
    // JUL akan terkirim sebagai `{ deleteSheet: {} }`, yang dibaca Sheets API sebagai sheet ber-ID 0 (Data)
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
