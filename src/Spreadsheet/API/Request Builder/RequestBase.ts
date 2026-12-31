import type { SheetsV4 } from '@jund-fauz/google-apps-script-types'
import {
  initArray, initObject, isAllArray, isObject, isString, isTypeOf, KArray, KObject, localize, log, trim
} from '@jund-fauz/j-kompact'
import { resetCache } from '../../../Etc/Cache.ts'
import type {
  AfterRun, CustomRequest, ManipulationCache, RangeType, SingleRange, SpreadsheetManipulationOptions,
  SpreadsheetsService, ValuesOption, ValueUpdate
} from './types/RequestBuilder.ts'
import { getFileIdByName } from '../../../Drive/Drive.ts'
import { keysOf, retryValue } from '../../../AppScript/Internal.ts'
import { Raw, UserEntered } from '../../../Etc/Z Type.ts'

/**
 * Lapisan paling bawah `SpreadsheetManipulation`: properti, antrean request, dan pengirimannya ke Sheets API.
 */
export class RequestBase {
  requests: KArray<SheetsV4.Request>
  valueRequests: KArray<ValueUpdate>
  emptyValueRequests: KArray<string>
  customRequests: CustomRequest
  responses: SheetsV4.Response[]
  spreadsheet: string
  spreadsheetId: string
  batch: number
  withoutRetry: boolean
  withLog: boolean
  vio: string
  headerRow: KObject<number>
  valuesOption: ValuesOption
  cache: ManipulationCache
  updateValueFirst: boolean
  delay: number | null
  afterRun?: AfterRun
  sheet: KArray<string>
  sheetId: KObject<number>
  deleteProtections?: SheetsV4.Sheet[]

  /**
   * @param spreadsheetIdOrTitle - ID spreadsheet, atau nama lengkap filenya di Drive kalau mengandung spasi (default `null`: spreadsheet yang aktif).
   * @param options.requests - Request Sheets API yang sudah ada di antrean `run()` (default `null`: antrean kosong).
   * @param options.valueRequests - Update value `{ range, values }` yang sudah ada di antrean `run()` (default `null`: antrean kosong).
   * @param options.customRequests - Pekerjaan tambahan untuk `run()`; hanya key `grant` yang dikenal, lihat `grant()` (default `null`: tidak ada).
   * @param options.batch - Jumlah maksimum request, update value, atau range yang dikosongkan dalam satu panggilan API (default `1000`).
   * @param options.withoutRetry - `true`: `batchUpdate()` hanya mencoba sekali; `false`: sampai 3 kali (default `false`).
   * @param options.afterRun - Function yang dipanggil `run()` setiap selesai satu batch request, dengan jumlah request yang tersisa lalu argumen `run()` (default `null`: tidak ada).
   * @param options.withLog - `true`: mencetak detail proses ke log; `false`: hanya log utama (default `true`).
   * @param options.headerRow - Baris header setiap sheet, `{ namaSheet: nomorBaris }`; sheet yang tidak ada di dalamnya memakai baris `1` (default kosong).
   */
  constructor(spreadsheetIdOrTitle: string | null = null, options: SpreadsheetManipulationOptions = {}) {
    const {
      requests = null,
      valueRequests = null,
      customRequests = null,
      batch = 1000,
      withoutRetry = false,
      afterRun = null,
      withLog = true,
      headerRow = initObject()
    } = options
    this.requests = initArray(requests ?? [])
    this.valueRequests = initArray(valueRequests ?? []) as unknown as KArray<ValueUpdate>
    this.emptyValueRequests = initArray([])
    this.customRequests = customRequests ?? {}
    this.responses = []
    this.spreadsheet = spreadsheetIdOrTitle ?? activeSpreadsheetId()
    this.spreadsheetId = this.spreadsheet.includes(' ') ? getFileIdByName(this.spreadsheet) : this.spreadsheet
    this.batch = batch
    this.withoutRetry = withoutRetry
    this.withLog = withLog
    this.vio = UserEntered
    this.headerRow = headerRow instanceof KObject ? headerRow : initObject(headerRow)
    this.valuesOption = {}
    this.cache = {}
    this.updateValueFirst = false
    this.delay = null
    this.sheet = initArray()
    this.sheetId = initObject()
    if (afterRun)
      this.afterRun = afterRun
    if (!this.spreadsheetId)
      throw Error(localize({ id: 'Tidak ada spreadsheet yang sedang aktif saat ini.', en: 'There is no active spreadsheet right now.' }))
  }

  /**
   * Mengosongkan cache global serta header dan ukuran sheet di object ini, setelah posisi baris/kolom berubah.
   * @internal
   */
  resetLayoutCache() {
    resetCache()
    for (const key of Object.keys(this.cache) as Array<keyof ManipulationCache>)
      if (key.startsWith('headers_') || key.startsWith('max_'))
        delete this.cache[key]
  }

  /**
   * Mengubah valueInputOption menjadi Raw agar input tidak di-parse oleh Sheets.
   */
  inputAsRaw(): this {
    this.vio = Raw
    return this
  }

  /**
   * Mengeksekusi seluruh valueRequests via Sheets.Values.batchUpdate dalam batch.
   * @internal
   */
  processEdit() {
    if (this.withLog)
      log(this.valueRequests)
    while (this.valueRequests.length) {
      log(localize({ id: 'Mengeksekusi', en: 'Executing' }), Math.min(this.batch, this.requests.length), 'values update')
      spreadsheet.Values.batchUpdate({
        data: this.valueRequests.splice(0, this.batch),
        valueInputOption: this.vio
      }, this.spreadsheetId)
    }
  }

  /**
   * Mengeksekusi seluruh structural requests via Sheets.Spreadsheets.batchUpdate dalam batch.
   * @param params - Argumen tambahan yang diteruskan ke `afterRun`.
   * @internal
   */
  processRequest(...params: unknown[]) {
    if (this.withLog)
      log(this.requests)
    while (this.requests.length) {
      log(localize({ id: 'Mengeksekusi', en: 'Executing' }), Math.min(this.batch, this.requests.length), 'request')
      const toExecuteRequests = this.requests.splice(0, this.batch)
      log(localize({ id: 'Kurang', en: 'Remaining:' }), this.requests.length, localize({ id: 'request lagi.', en: 'more request(s).' }))
      this.responses.push(...(this.batchUpdate({ requests: toExecuteRequests })?.replies || []))
      if (this.afterRun)
        this.afterRun(this.requests.length, ...params)
    }
  }

  /**
   * Menambahkan satu atau banyak request object ke antrian requests setelah di-flat.
   * @param array - Satu atau beberapa object `Request` Sheets API, boleh dalam array.
   */
  addRequests(...array: Array<SheetsV4.Request | SheetsV4.Request[]>): this {
    const flattened = array.lazyFlat() as SheetsV4.Request[]
    if (flattened.length)
      this.requests.flatPush(...[flattened] as unknown as SheetsV4.Request[])
    return this
  }

  /**
   * Menambahkan satu atau banyak value update object ke antrian valueRequests.
   * @param array - Satu atau beberapa object `{ range, values }`, boleh dalam array.
   * @internal
   */
  addValueRequests(...array: Array<ValueUpdate | ValueUpdate[]>): this {
    const flattened = array.lazyFlat() as ValueUpdate[]
    if (flattened.length)
      this.valueRequests.flatPush(...[flattened] as unknown as ValueUpdate[])
    return this
  }

  /**
   * Menambahkan range string ke antrian emptyValueRequests untuk batchClear.
   * @param array - Satu atau beberapa notasi A1 lengkap dengan nama sheet, boleh dalam array.
   * @internal
   */
  addEmptyValueRequests(...array: Array<string | string[]>): this {
    const flattened = array.lazyFlat() as string[]
    if (flattened.length)
      this.emptyValueRequests.flatPush(...[flattened] as unknown as string[])
    return this
  }

  /**
   * Membersihkan request yang tidak valid (empty object atau tipe salah) dari ketiga antrian.
   * @internal
   */
  deleteInvalidRequest() {
    if (this.requests.length)
      this.requests = trim(this.requests.change(req => (isObject(req) && Object.keys(req).length) as boolean), { useJsObject: true })
    if (this.valueRequests.length)
      this.valueRequests = trim(this.valueRequests.change(req => (isObject(req) && Object.keys(req).length) as boolean), { useJsObject: true })
    if (this.emptyValueRequests.length)
      this.emptyValueRequests = trim(this.emptyValueRequests.change(req => isString(req)), { useJsObject: true })
  }

  /**
   * Validator helper yang mengecek apakah input ranges berformat array multi-range.
   * @param ranges - Input range yang dicek.
   * @internal
   */
  isRangesAnArray(ranges: RangeType): boolean {
    return Array.isArray(ranges) && (isTypeOf('string', ...ranges as SingleRange[]) || isAllArray(...ranges as SingleRange[]) || isObject(...ranges as SingleRange[]) || Array.isArray((ranges as SingleRange[])[1]))
  }

  /**
   * Menyimpan nomor header row untuk sheet pertama yang terseleksi ke cache.
   * @param headerRow - Nomor baris header, mulai dari 1.
   */
  setHeaderRow(headerRow: number): this {
    this.sheet.iterate(sheet => keysOf(this.headerRow)[sheet] = headerRow)
    return this
  }

  /**
   * Langsung mengirim request ke Sheets API, tanpa antrean.
   * @param options.requests - Object `Request` Sheets API yang dikirim. Error kalau kosong (default `[]`).
   * @param options.attempts - Jumlah percobaan maksimum; tidak dipakai dengan `withoutRetry` (default `3`).
   * @param options.withoutRetry - `true`: hanya mencoba sekali (default opsi `withoutRetry` di `createRequest()`).
   * @param options.spreadsheetId - Hanya ikut terkirim di body request, tidak mengganti spreadsheet tujuan.
   * @param options.includeSpreadsheetInResponse - `true`: respons memuat data spreadsheet setelah diubah (default dari Sheets API: `false`).
   * @param options.responseRanges - Range yang dimuat di respons, hanya dengan `includeSpreadsheetInResponse` (default: semua).
   * @param options.responseIncludeGridData - `true`: isi cell ikut di respons, hanya dengan `includeSpreadsheetInResponse` (default dari Sheets API: `false`).
   */
  batchUpdate(options: { requests?: SheetsV4.Request[], spreadsheetId?: string | null, attempts?: number, withoutRetry?: boolean } & SheetsV4.BatchUpdateSpreadsheetRequest = {}): SheetsV4.BatchUpdateSpreadsheetResponse | null {
    const { requests = [], attempts = 3, withoutRetry = this.withoutRetry, ...optionsForAPI } = options
    if (this.withLog)
      log(requests)
    if (requests.length)
      return retryValue(() => spreadsheet.batchUpdate({ requests, ...optionsForAPI }, this.spreadsheetId), {
        attempts: withoutRetry ? 1 : attempts
      })
    else
      throw Error(localize({ id: 'Tidak ada request yang dikirim. Objek \'requests\' kosong', en: 'No request was sent. The \'requests\' object is empty' }))
  }
}

export const spreadsheet = Sheets!.Spreadsheets! as unknown as SpreadsheetsService

/**
 * ID spreadsheet tempat script terpasang atau dibuka (`SpreadsheetApp.getActiveSpreadsheet().getId()`).
 * @internal
 */
export function activeSpreadsheetId(): string { return SpreadsheetApp.getActiveSpreadsheet().getId() }
