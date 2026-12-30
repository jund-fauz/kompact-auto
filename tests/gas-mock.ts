/**
 * Lingkungan Google Apps Script kecil di memori untuk tes Request Builder
 * (Sheets advanced service, SpreadsheetApp, CacheService, ...).
 * TypeScript biasa yang hanya meng-import type, jadi Node juga bisa memuatnya untuk membandingkan hasil build dengan master-library.
 */

import type { SheetsV4 } from '@jund-fauz/google-apps-script-types'

/** Pemanggilan API yang dicatat: namanya, lalu argumennya */
export type MockCall = [name: string, ...args: unknown[]]

type ReadOptions = { ranges?: string | string[], fields?: string, sheet?: string | null, valueRenderOption?: string }

type MockTextFinder = {
  matchEntireCell(value: boolean): MockTextFinder
  matchCase(value: boolean): MockTextFinder
  useRegularExpression(value: boolean): MockTextFinder
  matchFormulaText(value: boolean): MockTextFinder
  findNext(): { getRow(): number }
  findPrevious(): { getRow(): number }
  findAll(): GoogleAppsScript.Spreadsheet.Range[]
}

export type MockSheet = {
  sheetId: number
  values: Array<Array<string | number | boolean>>
  hidden?: boolean[]
  protectedRanges?: SheetsV4.ProtectedRange[]
  filterViews?: SheetsV4.FilterView[]
}

export type MockData = {
  id: string
  title: string
  sheets: Record<string, MockSheet>
  namedRanges?: SheetsV4.NamedRange[]
}

export function defaultData(): MockData {
  return {
    id: 'SPREADSHEET_ID',
    title: 'Laporan',
    sheets: {
      Data: {
        sheetId: 0,
        values: [
          ['Nama', 'Umur', 'Kota'],
          ['Ani', 20, 'Bogor'],
          ['Budi', 30, 'Depok'],
          ['Caca', 25, 'Bogor'],
          ['Dodi', 40, 'Bekasi']
        ],
        hidden: [false, false, true, false, false],
        protectedRanges: [
          { protectedRangeId: 11, description: 'kunci', range: { sheetId: 0, startRowIndex: 0, endRowIndex: 1 } },
          { protectedRangeId: 12, range: { sheetId: 0 } }
        ],
        filterViews: []
      },
      Rekap: {
        sheetId: 1,
        values: [
          ['Bulan', 'Total'],
          ['JAN', 10],
          ['FEB', 20]
        ],
        hidden: [false, false, false]
      }
    },
    namedRanges: [{ name: 'Judul', range: { sheetId: 0, startRowIndex: 0, endRowIndex: 1, startColumnIndex: 0, endColumnIndex: 3 } }]
  }
}

function columnNumber(letters: string): number {
  let number = 0
  for (const letter of letters.toUpperCase())
    number = number * 26 + letter.charCodeAt(0) - 64
  return number
}

/**
 * Membaca `Sheet!A1:C3`, `'My Sheet'!A2:C`, `Sheet!1:1`, `Sheet!A:A`, atau `Sheet` jadi batas yang mulai dari 1.
 */
export function parseA1(a1: string, defaultSheet: string) {
  let sheet = defaultSheet, part = a1
  const at = a1.lastIndexOf('!')
  if (at >= 0) {
    sheet = a1.slice(0, at).replace(/^'|'$/g, '')
    part = a1.slice(at + 1)
  } else if (!/\d|:/.test(a1) && !/^[A-Z]{1,3}$/.test(a1)) {
    sheet = a1
    part = ''
  }
  const [start = '', end = start] = part ? part.split(':') : []
  const cell = (ref: string) => {
    const match = /^([A-Z]*)(\d*)$/i.exec(ref) ?? ['', '', '']
    return { column: match[1] ? columnNumber(match[1]) : null, row: match[2] ? Number(match[2]) : null }
  }
  const from = cell(start), to = cell(end)
  return {
    sheet,
    startRow: from.row ?? 1,
    startColumn: from.column ?? 1,
    endRow: to.row ?? Infinity,
    endColumn: to.column ?? Infinity
  }
}

export function createGasMock(initial: MockData = defaultData()) {
  /** ID sheet hasil `copyTo()` berikutnya */
  let copiedSheetId = 99
  let data: MockData = structuredClone(initial)
  const calls: MockCall[] = [], logs: string[] = [], cache = new Map<string, string>()
  const clone = <T>(value: T): T => value === undefined ? value : (JSON.parse as (text: string) => T)(JSON.stringify(value))
  const sheetOf = (name: string) => {
    const sheet = data.sheets[name]
    if (!sheet)
      throw Error(`Unable to parse range: ${name}`)
    return sheet
  }
  const read = (a1: string) => {
    const { sheet, startRow, startColumn, endRow, endColumn } = parseA1(a1, Object.keys(data.sheets)[0]!)
    const rows = sheetOf(sheet).values
      .slice(startRow - 1, endRow === Infinity ? undefined : endRow)
      .map(row => row.slice(startColumn - 1, endColumn === Infinity ? undefined : endColumn))
    // Seperti Sheets API: tanpa baris kosong di akhir
    while (rows.length && !rows.at(-1)!.length)
      rows.pop()
    return rows
  }
  const sheetResource = (title: string, index: number) => {
    const sheet = data.sheets[title]!
    return {
      properties: { sheetId: sheet.sheetId, title, index, gridProperties: { rowCount: 1000, columnCount: 26 } },
      // Seperti API asli: sheet tanpa proteksi dikirim tanpa field ini
      ...(sheet.protectedRanges?.length ? { protectedRanges: clone(sheet.protectedRanges) } : {}),
      filterViews: clone(sheet.filterViews ?? []),
      data: [{ rowMetadata: (sheet.hidden ?? []).map(hidden => hidden ? { hiddenByFilter: true } : {}) }]
    }
  }

  const Spreadsheets = {
    get(id: string, options: ReadOptions = {}) {
      calls.push(['get', id, clone(options)])
      const titles = Object.keys(data.sheets)
      const wanted = options.ranges
        ? [...new Set((Array.isArray(options.ranges) ? options.ranges : [options.ranges]).map((range: string) => parseA1(range, titles[0]!).sheet))]
        : titles
      return {
        spreadsheetId: id,
        properties: { title: data.title, timeZone: 'Asia/Jakarta' },
        sheets: titles.map((title, index) => [title, index] as const)
          .filter(([title]) => wanted.includes(title))
          .map(([title, index]) => sheetResource(title, index)),
        namedRanges: clone(data.namedRanges ?? [])
      }
    },
    batchUpdate(body: SheetsV4.BatchUpdateSpreadsheetRequest, id: string) {
      calls.push(['batchUpdate', id, clone(body)])
      return { spreadsheetId: id, replies: (body.requests ?? []).map(() => ({})) }
    },
    Values: {
      get(id: string, range: string, options: ReadOptions = {}) {
        calls.push(['Values.get', id, range, clone(options)])
        const values = read(range)
        return values.length ? { range, values } : { range }
      },
      batchGet(id: string, options: ReadOptions = {}) {
        calls.push(['Values.batchGet', id, clone(options)])
        return {
          valueRanges: ([options.ranges ?? []].flat()).map((range: string) => {
            const values = read(range)
            return values.length ? { range, values } : { range }
          })
        }
      },
      batchUpdate(body: { data?: SheetsV4.ValueRange[], valueInputOption?: string }, id: string) {
        calls.push(['Values.batchUpdate', id, clone(body)])
        return { totalUpdatedCells: 0 }
      },
      batchClear(body: { ranges?: string[] }, id: string) {
        calls.push(['Values.batchClear', id, clone(body)])
        return {}
      },
      append(body: SheetsV4.ValueRange, id: string, range: string, options: { valueInputOption?: string, insertDataOption?: string }) {
        calls.push(['Values.append', id, range, clone(body), clone(options)])
        return {}
      }
    },
    Sheets: {
      copyTo(body: { destinationSpreadsheetId?: string }, id: string, sheetId: number) {
        calls.push(['Sheets.copyTo', id, sheetId, clone(body)])
        return { sheetId: copiedSheetId++, title: `Copy of ${Object.keys(data.sheets).find(name => data.sheets[name]!.sheetId === sheetId)}` }
      }
    }
  }

  const textFinder: MockTextFinder = {
    matchEntireCell: (value: boolean) => (calls.push(['TextFinder.matchEntireCell', value]), textFinder),
    matchCase: (value: boolean) => (calls.push(['TextFinder.matchCase', value]), textFinder),
    useRegularExpression: (value: boolean) => (calls.push(['TextFinder.useRegularExpression', value]), textFinder),
    matchFormulaText: (value: boolean) => (calls.push(['TextFinder.matchFormulaText', value]), textFinder),
    findNext: () => ({ getRow: () => 3 }),
    findPrevious: () => ({ getRow: () => 5 }),
    findAll: () => []
  }
  const range = { getA1Notation: () => 'B2', getColumn: () => 2, getRow: () => 2, getLastRow: () => 3, getValue: () => 'Ani', getFormula: () => '' }
  const sheetApp = {
    getName: () => 'Data',
    getActiveRange: () => range,
    getActiveCell: () => range,
    setActiveRange: (target: { a1: string }) => calls.push(['setActiveRange', target]),
    getRange: (a1: string) => ({
      a1,
      getRow: () => parseA1(a1, 'Data').startRow,
      createTextFinder: (text: string) => (calls.push(['createTextFinder', a1, text]), textFinder)
    })
  }

  const globals = {
    Sheets: { Spreadsheets },
    SpreadsheetApp: {
      ProtectionType: { RANGE: 'RANGE', SHEET: 'SHEET' },
      getUi: () => ({}),
      getActiveSpreadsheet: () => ({ getId: () => data.id, toast: () => {} }),
      getActiveSheet: () => sheetApp,
      openById: () => ({
        getSheetByName: (name: string) => ({
          ...sheetApp,
          getLastRow: () => data.sheets[name]?.values.length ?? 0,
          getLastColumn: () => Math.max(0, ...(data.sheets[name]?.values ?? []).map(row => row.length))
        }),
        createTextFinder: () => textFinder
      })
    },
    MimeType: { GOOGLE_SHEETS: 'application/vnd.google-apps.spreadsheet', FOLDER: 'application/vnd.google-apps.folder' },
    CacheService: {
      getScriptCache: () => ({
        get: (key: string) => cache.get(key) ?? null,
        put: (key: string, value: string) => { cache.set(key, value) },
        remove: (key: string) => { cache.delete(key) }
      })
    },
    Logger: { log: (...args: unknown[]) => { logs.push(args.join(' ')) } },
    Utilities: { sleep: () => {}, formatDate: (date: Date, _: string, format: string) => `${format}:${new Date(date).toISOString()}` },
    Session: { getActiveUser: () => ({ getEmail: () => 'me@example.com' }), getScriptTimeZone: () => 'Asia/Jakarta' },
    ScriptApp: { getOAuthToken: () => 'TOKEN' },
    UrlFetchApp: { fetchAll: (requests: GoogleAppsScript.URL_Fetch.URLFetchRequest[]) => requests.map(() => ({ getResponseCode: () => 200, getContentText: () => '' })) },
    Drive: { Files: { list: () => ({ files: [{ id: 'FILE_ID' }] }) }, Permissions: { list: () => ({ permissions: [] }) } }
  }

  return {
    globals,
    calls,
    logs,
    /** Mengganti data; cache dan pemanggilan yang sudah dicatat dipertahankan */
    set(next: MockData) {
      data = structuredClone(next)
    },
    /** Mulai lagi dari data baru, dengan cache kosong dan tanpa pemanggilan yang tercatat */
    reset(next: MockData = defaultData()) {
      data = structuredClone(next)
      calls.length = 0
      logs.length = 0
      cache.clear()
    }
  }
}
