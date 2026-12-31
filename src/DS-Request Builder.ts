import type { SheetsV4 } from '@jund-fauz/google-apps-script-types'
import {
  between, containOneOf,
  initArray, initDate, initObject, isAllArray, isDate, isEmpty, isObject,
  isString, isTypeOf, iterate, KArray, type KDate, KObject, lazyWrap,
  localize,
  log, match, max,
  Monthly, notSameWith,
  Or, parse, repeat, sameWith, shortMonths, sum, subtract, trim, unique, wrap
} from '@jund-fauz/j-kompact'
import { addToGlobalCache, getGlobalCache, resetCache } from './Cache.ts'
import { toSheetsAPIColor } from './DS-Color.ts'
import { getColumnLetter } from './DS-Column.ts'
import { DSFormula } from './DS-Formula.ts'
import { BaseTypedPayload, buildPayload, fields, type ProtectedRangePayload, type SheetPropertiesPayload } from './DS-Payload.ts'
import { editRange } from './DS-Range.ts'
import type { GridRange } from './DS-Range.types.ts'
import type {
  AfterRun, CellInput, CellReader, CellValue,
  ColumnOptions,
  ColumnResult,
  ColumnType,
  CopyPasteOptions,
  CustomRequest,
  DeleteOptions,
  FindOptions,
  GetOptions, GetRequest,
  HeaderOptions,
  HeaderPosition,
  HorizontalAlignment,
  ManipulationCache,
  MaxResult, NewSheetName, ProcessedRange,
  ProcessRangeOptions,
  ProtectionResult,
  RangeOptions,
  RangeType,
  RawRange,
  RawRangeWithSheet,
  SelectedColumn, SelectedItem, SelectedItems, SheetProtection,
  SheetType,
  SingleColumnType,
  SingleRange,
  SingleSheetType,
  SpreadsheetManipulationOptions,
  SpreadsheetsService, ValueOptions, ValuesCallback,
  ValuesInput,
  ValuesOption,
  ValuesResult, ValueUpdate
} from './DS-Request Builder.types.ts'
import { activeSpreadsheetId, me } from './DS-Session.ts'
import { getFileIdByName } from './F-Drive.ts'
import { syncRoles } from './F-Permission.ts'
import { keysOf, retryValue } from './GAS-Functionality.ts'
import { initString, type KString } from './JS-String.ts'
import {
  Active, Add, All, AsFormatted,
  Background, BooleanRule, CacheType,
  Column, Daily,
  DailyHelper, Delete, Filter, Get, GradientRule, Header, Horizontal, InsertRows,
  MergeAll, MergeHorizontally,
  MergeVertically, NotEmpty, Overwrite,
  PasteNormal,
  Protection, Range, RangeAndSheet, Raw, Regex,
  Row, Sheet,
  Text, Update, UserEntered, Vertical
} from './Z Type.ts'

export class SpreadsheetManipulation {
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
   * @param sheet - Sheet yang dipilih, sama seperti di `selectSheet()` (default `null`: belum ada sheet yang dipilih).
   * @param options.requests - Request Sheets API yang sudah ada di antrean `run()` (default `null`: antrean kosong).
   * @param options.valueRequests - Update value `{ range, values }` yang sudah ada di antrean `run()` (default `null`: antrean kosong).
   * @param options.customRequests - Pekerjaan tambahan untuk `run()`; hanya key `grant` yang dikenal, lihat `grant()` (default `null`: tidak ada).
   * @param options.except - Nama sheet yang dikeluarkan dari pilihan (default `null`: tidak ada).
   * @param options.batch - Jumlah maksimum request, update value, atau range yang dikosongkan dalam satu panggilan API (default `1000`).
   * @param options.withoutRetry - `true`: `batchUpdate()` hanya mencoba sekali; `false`: sampai 3 kali (default `false`).
   * @param options.afterRun - Function yang dipanggil `run()` setiap selesai satu batch request, dengan jumlah request yang tersisa lalu argumen `run()` (default `null`: tidak ada).
   * @param options.withLog - `true`: mencetak detail proses ke log; `false`: hanya log utama (default `true`).
   * @param options.headerRow - Baris header setiap sheet, `{ namaSheet: nomorBaris }`; sheet yang tidak ada di dalamnya memakai baris `1` (default kosong).
   */
  constructor(spreadsheetIdOrTitle: string | null = null, sheet: SheetType | null = null, options: SpreadsheetManipulationOptions = {}) {
    const {
      requests = null,
      valueRequests = null,
      customRequests = null,
      except = null,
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
    this.selectSheet(sheet ?? 'INITIALIZATION', except)
  }

  /**
   * Memilih sheet target berdasarkan nama/preset (Daily/Monthly/Active/All) dan meng-cache sheetId mapping.
   * @param sheet - `Daily`, `DailyHelper`, `Monthly`, `Active`, `All`, atau satu atau beberapa nama sheet. Nama yang tidak ada dilewati.
   * @param except - Nama sheet yang dikeluarkan dari pilihan (default `null`: tidak ada).
   */
  selectSheet(sheet: SheetType, except: SheetType | null = null): SpreadsheetManipulation {
    log(localize({ id: 'Menuju sheet', en: 'Going to sheet' }), sheet)
    const cachedIds = getGlobalCache()[CacheType.SheetIds][this.spreadsheetId],
      isFirst = this.sheetId.isEmpty()
    if (!cachedIds)
      this.readSheetIds()
    else if (isFirst)
      this.sheetId = initObject(cachedIds)

    switch (sheet) {
      case DailyHelper:
        this.sheet = initArray(iterate(i => `H${i}`, { until: 31, withReturnValue: true }))
        break
      case Daily:
        this.sheet = initArray(iterate(i => `${i}`, { until: 31, withReturnValue: true }))
        break
      case Monthly:
        this.sheet = initArray<string>([...shortMonths])
        break
      case Active:
        this.sheet = initArray(this.selectedSheet().getName())
        break
      case All:
        this.sheet = this.sheetId.keys()
        break
      default:
        this.sheet = initArray(sheet).castToString().unique()
    }

    if (isFirst && this.withLog)
      log(this.sheetId)

    if (except) {
      const excluded = initArray(except) as KArray<SingleSheetType>
      this.sheet.change(sheet => !excluded.includes(sheet))
    }

    if (sheet !== 'INITIALIZATION')
      this.sheet = this.existingSheets(this.sheet, !cachedIds)

    if (this.withLog)
      log(this.sheet)

    return this
  }

  /**
   * Membaca nama dan ID semua sheet dari spreadsheet, lalu menyimpannya di cache.
   * @internal
   */
  readSheetIds(): void {
    const sheets = retryValue(() => this.get({ sheet: null, fields: 'sheets.properties(sheetId,title)' }).sheets)!,
      result: Record<string, number> = {}
    sheets.forEach(sheet => result[sheet.properties!.title!] = sheet.properties!.sheetId!)
    addToGlobalCache(CacheType.SheetIds, this.spreadsheetId, result)
    this.sheetId = initObject(result)
  }

  /**
   * Nama sheet yang benar-benar ada di spreadsheet, sisanya dilewati dan dicatat di log. Tanpa ini, request untuk sheet
   * yang tidak ada terkirim tanpa `sheetId`, yang dibaca Sheets API sebagai sheet dengan ID 0.
   * @param names - Nama sheet yang dicek.
   * @param isFresh - `true`: daftar sheet baru saja dibaca, jadi tidak dibaca ulang; `false`: dibaca ulang kalau ada nama yang tidak ketemu (default `false`).
   * @internal
   */
  existingSheets(names: KArray<string>, isFresh: boolean = false): KArray<string> {
    const isMissing = (name: string) => name !== 'INITIALIZATION' && !this.sheetId.has(name)
    // Cache bisa ketinggalan: sheet yang baru dibuat belum ada di dalamnya
    if (!isFresh && names.some(isMissing))
      this.readSheetIds()
    const missing = names.filter(isMissing)
    if (!missing.length)
      return names
    log('Sheet', missing.join(), localize({ id: 'tidak ada. SKIP.', en: 'does not exist. SKIP.' }))
    return names.filter(name => !isMissing(name))
  }

  /**
   * Mengambil instans SpreadsheetApp.Sheet yang sedang aktif dari cache.
   */
  selectedSheet(): GoogleAppsScript.Spreadsheet.Sheet {
    if (!this.cache.activeSheet)
      this.cache.activeSheet = SpreadsheetApp.getActiveSheet()
    return this.cache.activeSheet
  }

  /**
   * Mengembalikan objek detail range aktif (sheet, range, kolom, baris, value) dari seleksi user.
   */
  selectedItems(): SelectedItems {
    const activeSheet = this.selectedSheet(),
      range = activeSheet.getActiveRange()!
    return {
      sheet: activeSheet.getName(),
      range: range.getA1Notation(),
      startColumn: getColumnLetter(range.getColumn()),
      endColumn: getColumnLetter(range.getColumn()),
      startRow: range.getRow(),
      endRow: range.getLastRow(),
      value: (range as CellReader).getValue()
    }
  }

  /**
   * Mengembalikan objek detail cell aktif tunggal (sheet, range, column, row, value).
   * @param options.columnInNumber - `true`: `column` berupa nomor mulai dari 1; `false`: huruf (default `false`).
   */
  selectedItem<ColumnInNumber extends boolean = false>(options: { columnInNumber?: ColumnInNumber } = {}): SelectedItem<ColumnInNumber> {
    const { columnInNumber = false } = options,
      activeSheet = this.selectedSheet(),
      cell = activeSheet.getActiveCell()

    return {
      sheet: activeSheet.getName(),
      range: cell.getA1Notation(),
      column: (columnInNumber
        ? cell.getColumn()
        : getColumnLetter(cell.getColumn())) as SelectedColumn<ColumnInNumber>,
      row: cell.getRow(),
      value: (cell as CellReader).getValue()
    }
  }

  /**
   * Wrapper Sheets.Spreadsheets.get dengan parameter fields dan ranges, mendukung opsi sheet filter.
   * @param optionParams.ranges - Range yang dibaca, diproses di `sheet` (default `null`: seluruh `sheet`).
   * @param optionParams.sheet - Sheet yang dibaca; `null` membaca semua sheet (default sheet terpilih).
   * @param optionParams.fields - Bagian respons yang diminta: string `fields` atau rangkaian dari `fields()`. Tanpa ini dan `ranges`, semua data dimuat dan peringatan dicetak ke log (default tidak ada).
   * @param optionParams.includeGridData - `true`: isi cell ikut dibaca; tidak berpengaruh kalau `fields` diisi (default dari Sheets API: `false`).
   */
  get(optionParams: GetOptions = {}): SheetsV4.Spreadsheet {
    const { ranges = null, sheet = this.sheet, ...rest } = optionParams,
      options: GetRequest = rest
    if (!options.fields && !ranges)
      log(localize({ id: '⚠️WARNING! Ini akan me-load semua data spreadsheet!', en: '⚠️WARNING! This will load all the data of the spreadsheet!' }))
    else if (options.fields instanceof BaseTypedPayload)
      options.fields = buildPayload(options.fields)
    if (ranges)
      options.ranges = this.processRange(ranges as RangeType, { sheet: sheet as SheetType })
    else if (sheet !== null)
      options.ranges = this.processSheet(sheet, null)
    // Tanpa ranges, Sheets API membaca semua sheet
    if (options.ranges && !options.ranges.length)
      return { sheets: initArray([]) }
    const result = spreadsheet.get(this.spreadsheetId, options)
    if (result.sheets)
      result.sheets = initArray(result.sheets)
    if (result.namedRanges)
      result.namedRanges = initArray(result.namedRanges)
    return result
  }

  /**
   * Pasangan nomor baris `[awal, akhir]` untuk setiap baris yang tidak disembunyikan filter di sheet pertama. `awal` adalah baris pertama kelompok tersembunyi tepat sebelumnya, atau `0`. Baris tersembunyi di akhir sheet jadi pasangan terakhir.
   * @param options.sheet - Sheet yang dipakai: satu nama atau array nama (default sheet terpilih).
   * @param options.range - Dikirim apa adanya ke Sheets API dan tidak membatasi baris yang dibaca (default `null`).
   * @param options.addition - Angka yang ditambahkan ke setiap nomor baris (default `0`).
   */
  getVisibleRows(options: { sheet?: SheetType, range?: RangeType, addition?: number } = {}): [number, number][] {
    const { sheet = this.sheet, range = null, addition = 0 } = options,
      parameter: GetOptions & { range?: RangeType } = { fields: 'sheets.data.rowMetadata.hiddenByFilter', sheet }
    if (range)
      parameter.range = range
    const gridData = this
      .get(parameter)
      .sheets?.[0]
      .data?.[0],
      rowMetadata = gridData?.rowMetadata || [],
      visibleRows: Array<[number, number]> = []
    let lastRow = 0
    rowMetadata.forEach((metadata: SheetsV4.DimensionProperties, index: number) => {
      if (metadata?.hiddenByFilter === true) {
        if (!lastRow)
          lastRow = index + addition + 1
      } else {
        visibleRows.push([lastRow, index + addition + 1])
        lastRow = 0
      }
    })
    if (lastRow)
      visibleRows.push([lastRow, rowMetadata.length + addition])
    return visibleRows
  }

  /**
   * Mengambil baris header dari sheet dengan caching global, mengembalikan KArray dengan unshift placeholder.
   * @param options.unshiftCounts - Jumlah string kosong di depan hasil; dengan `1`, indeks sama dengan nomor kolom (default `1`).
   * @param options.sheet - Nama satu sheet (default sheet terpilih pertama).
   * @param options.headerRow - Nomor baris header (default baris header sheet itu dari opsi `headerRow` atau `setHeaderRow()`, kalau tidak ada `1`).
   */
  headers(options: HeaderOptions = {}): KArray<string> {
    const {
      unshiftCounts = 1,
      sheet = this.sheet[0] ?? '',
      headerRow = keysOf(this.headerRow)[sheet.toString()] ?? 1
    } = options,
      cacheKey = `${this.spreadsheetId}_${sheet}_${headerRow}`,
      cache = getGlobalCache()
    if (!cache.headers[cacheKey] && !this.processSheet([sheet], null).length)
      return KArray.init(repeat('', unshiftCounts)) as KArray<string>
    if (!cache.headers[cacheKey])
      addToGlobalCache(
        CacheType.Header,
        cacheKey,
        this.values<string>(`${headerRow}:${headerRow}`, { fillEmpty: false, sheet } as {})
      )
    const headers = [...cache.headers[cacheKey]],
      unshiftArr = Array.from({ length: unshiftCounts }, () => '')
    headers.unshift(...unshiftArr)
    return KArray.init(headers) as KArray<string>
  }

  namedRanges(): SheetsV4.NamedRange[] {
    if (!this.cache.namedRanges)
      this.cache.namedRanges = this.get({ sheet: null, fields: 'namedRanges' }).namedRanges
    return this.cache.namedRanges as SheetsV4.NamedRange[]
  }

  /**
   * Resolver nama kolom ke nomor/huruf kolom berdasarkan header row, mendukung multi-kolom dan prefix.
   * @param columnName - Satu nama header atau array nama header. Error kalau ada yang tidak ketemu.
   * @param options.isLastHeader - `true`: kolom terakhir dengan nama itu; `false`: sesuai `headerOrder` (default `false`).
   * @param options.isLetter - `true`: huruf kolom; `false`: nomor kolom (default `false`).
   * @param options.unshiftCounts - Jumlah string kosong di depan baris header, dikirim ke `headers()`; selain `1`, nomor kolomnya bergeser (default `1`).
   * @param options.withHeader - `true`: `KObject` dengan nama header dalam camel case sebagai key; `false`: kolomnya saja (default `false`).
   * @param options.prefix - Awalan key untuk nama di `columnName`, hanya dengan `withHeader` dan tanpa `isLastHeader` (default string kosong).
   * @param options.lastHeaderPrefix - Awalan key untuk kolom yang dicari sebagai header terakhir, hanya dengan `withHeader` (default string kosong).
   * @param options.sheet - Nama satu sheet (default sheet terpilih pertama).
   * @param options.headerRow - Nomor baris header (default baris header sheet itu dari opsi `headerRow` atau `setHeaderRow()`, kalau tidak ada `1`).
   * @param options.headerOrder - Mengambil kolom ke-n dengan nama itu (default `1`).
   * @param options.lastHeaders - Nama header tambahan yang selalu dicari sebagai kolom terakhir dengan nama itu (default `null`: tidak ada).
   * @param options.assignKeyWith - Diterima, tapi tidak dipakai.
   */
  column<Name extends string | string[], Options extends ColumnOptions = {}>(columnName: Name, options: Options = {} as Options): ColumnResult<Name, Options> {
    const {
      isLastHeader = false,
      isLetter = false,
      unshiftCounts = 1,
      withHeader = false,
      prefix = '',
      lastHeaderPrefix = '',
      sheet = this.sheet[0] ?? '',
      headerRow = keysOf(this.headerRow)[sheet.toString()] ?? 1,
      headerOrder = 1,
      lastHeaders = null
    } = options as ColumnOptions,
      headers = this.headers({ headerRow, sheet, unshiftCounts }),
      cols: Array<string | number> = [],
      colsByHeader: Record<string, string | number> = {}
    const process = (column: string, isLastHeader: boolean) => {
      const colNum = isLastHeader ? headers.lastIndexOf(column) : headers.findIndexInOrder(header => header === column, headerOrder)
      if (!colNum || colNum < 1) throw Error(localize({ id: `Kolom dengan judul ${column} tidak ada pada sheet ${sheet}. Spreadsheet: ${this.spreadsheetId}`, en: `There is no column titled ${column} in the sheet ${sheet}. Spreadsheet: ${this.spreadsheetId}` }))
      const col = isLetter ? getColumnLetter(colNum) : colNum
      if (withHeader) {
        column = column.toLowerCase()
        if (prefix && !isLastHeader)
          column = prefix + ' ' + column
        if (lastHeaderPrefix && isLastHeader)
          column = lastHeaderPrefix + ' ' + column
        colsByHeader[initString(column).toCamelCase().toString()] = col
      } else
        cols.push(col)
    }
    lazyWrap<string>(columnName).forEach(column => process(column, isLastHeader))
    if (lastHeaders)
      lazyWrap(lastHeaders).forEach(column => process(column, true))
    const result = withHeader
      ? initObject(colsByHeader)
      : cols.length >= 2 ? cols : cols[0]
    if (this.withLog)
      log('\nHeader:', headers, '\nCols:', cols, '\nResult:', result instanceof KObject ? result.entries() : result)
    return result as ColumnResult<Name, Options>
  }

  /**
   * Nomor kolom (mulai dari 1) di sebuah sheet: string selalu nama header (bukan huruf kolom), angka dikembalikan apa adanya.
   * @param column - Nama header atau nomor kolom.
   * @param sheet - Nama sheet tempat header dicari.
   * @param options.headerRow - Nomor baris header untuk nama header (default baris header sheet itu dari opsi `headerRow` atau `setHeaderRow()`, kalau tidak ada `1`).
   * @param options.headerOrder - Nama header berarti kolom ke-n dengan nama itu; error kalau tidak ada (default `1`).
   * @param options.isLastHeader - `true`: nama header berarti kolom terakhir dengan nama itu, `headerOrder` tidak dipakai (default `false`).
   * @internal
   */
  columnNumber(column: SingleColumnType, sheet: string, options: HeaderPosition = {}): number {
    const { headerRow, headerOrder, isLastHeader } = options
    return isString(column) ? this.column(column.toString(), { headerRow, headerOrder, isLastHeader, sheet }) : column as number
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
   * Mengambil jumlah maksimum baris atau kolom dari grid properties sheet dengan caching.
   * @param type - `Column` untuk jumlah kolom atau `Row` untuk jumlah baris.
   * @param options.isLetter - `true`: huruf kolom terakhir, hanya untuk `Column`; `false`: angka (default `false`).
   * @param options.sheet - Nama satu sheet (default sheet terpilih pertama).
   */
  max<Type extends typeof Column | typeof Row, IsLetter extends boolean = false>(type: Type, options: { isLetter?: IsLetter, sheet?: SingleSheetType } = {}): MaxResult<Type, IsLetter> {
    const { isLetter = false, sheet = this.sheet[0] ?? '' } = options,
      sizeOf = (sizes: KObject<number> | undefined): number => keysOf(sizes!)[sheet.toString()]!
    switch (type) {
      case Column:
        if (!this.cache.max_COLUMNS)
          this.cache.max_COLUMNS = this.get({
            fields: 'sheets(properties(title,gridProperties(columnCount)))'
          }).sheets?.asKArray()?.mapToObject(sheet => ({ [sheet.properties!.title!]: sheet.properties!.gridProperties!.columnCount! })) as unknown as KObject<number>
        const column = sizeOf(this.cache.max_COLUMNS)
        return (isLetter ? getColumnLetter(column) : column) as MaxResult<Type, IsLetter>
      case Row:
        if (!this.cache.max_ROWS)
          this.cache.max_ROWS = this.get({
            fields: 'sheets(properties(title,gridProperties(rowCount)))'
          }).sheets?.asKArray()?.mapToObject(sheet => ({ [sheet.properties!.title!]: sheet.properties!.gridProperties!.rowCount! })) as unknown as KObject<number>
        return sizeOf(this.cache.max_ROWS) as MaxResult<Type, IsLetter>
    }
    return undefined as never
  }

  /**
   * Mengambil timezone spreadsheet dari properties disertai sistem caching.
   */
  timezone(): string {
    if (!this.cache.timezone)
      this.cache.timezone = this.get({ sheet: null, fields: 'properties.timeZone' }).properties?.timeZone
    return this.cache.timezone as string
  }

  /**
   * Mengambil satu nilai tunggal dari range menggunakan Sheets.Values.get, return undefined jika kosong.
   * @param ranges - Range: notasi A1 (`'A1:C5'`), `[baris, kolom, opsi]` (kolom berupa string adalah nama header, opsinya lihat `RangeOptions`), atau array berisi beberapa range. Hanya cell pertama dari range pertama yang dibaca.
   * @param options.vro - Bentuk value: `AsFormatted` (seperti yang tampil di sheet), `AsUnformatted` (value asli tanpa format), atau `AsFormula` (formulanya) (default `AsFormatted`).
   * @param options.sheet - Nama satu sheet (default sheet terpilih pertama).
   * @param options.majorDimension - `ROWS`: value dikelompokkan per baris; `COLUMNS`: per kolom (default dari Sheets API: `ROWS`).
   * @param options.dateTimeRenderOption - Bentuk tanggal kalau `vro` bukan `AsFormatted`: `SERIAL_NUMBER` (angka tanggal spreadsheet) atau `FORMATTED_STRING` (teks sesuai format cell) (default dari Sheets API: `SERIAL_NUMBER`).
   */
  value(ranges: RangeType, options: ValueOptions = {}): CellValue | undefined {
    const { vro = AsFormatted, sheet = this.sheet[0], ...optionsForAPI } = options,
      processedRange = this.processRange(ranges, { includeInvalid: true, sheet })[0]
    if (!processedRange || processedRange.endsWith('#SKIP#'))
      return undefined
    const values = spreadsheet.Values.get(this.spreadsheetId, processedRange, { ...optionsForAPI, valueRenderOption: vro }).values?.flat(1)
    return !values?.length ? undefined : trim(values[0])
  }

  /**
   * Mengambil data multi-range dengan batchGet, mendukung stack Horizontal/Vertical, filter, dateFormat, withHeader, dan notFiltered.
   * Range tanpa kolom akhir (`A2:4`) selebar baris terpanjangnya, atau sampai header terakhir dengan `assignKeyWith: Header`.
   * @param ranges - Range: notasi A1 (`'A1:C5'`), `[baris, kolom, opsi]` (kolom berupa string adalah nama header, opsinya lihat `RangeOptions`), atau array berisi beberapa range.
   * @param options.isAll - `true`: hasil berupa baris (array 2D); `false`: semua cell dalam satu daftar rata (default `false`).
   * @param options.notFiltered - `true`: baris yang disembunyikan filter dibuang (default `false`).
   * @param options.filterViewName - Dengan `notFiltered` dan `isAll`: nama filter view yang dipakai menentukan baris tersembunyi (default `null`: filter biasa).
   * @param options.withRows - Dengan `notFiltered`, `true`: hasil jadi `{ values, rows }`, `rows` berisi `[awal, akhir]` setiap kelompok baris yang terlihat (default `false`).
   * @param options.dateFormat - Format untuk item berupa object `Date`. Sheets API tidak mengembalikan `Date`, jadi value yang dibaca di sini tidak berubah (default string kosong: tidak diformat).
   * @param options.stack - Dengan `isAll`. `Horizontal`: beberapa range digabung ke samping; `Vertical`: disusun ke bawah (default `Horizontal`).
   * @param options.vro - Bentuk value: `AsFormatted` (seperti yang tampil di sheet), `AsUnformatted` (value asli tanpa format), atau `AsFormula` (formulanya) (default `AsFormatted`).
   * @param options.fillEmpty - `true`: cell kosong diisi string kosong; `false`: dibiarkan tidak ada (default `true`).
   * @param options.assignKeyWith - Hasil jadi `KObject` dengan key: `Sheet` (nama sheet), `Range` (notasi A1), `RangeAndSheet` (keduanya), atau `Header` (nama header dalam camel case, butuh `isAll`) (default `null`: tanpa key).
   * @param options.sheet - Sheet yang dipakai: satu nama atau array nama (default sheet terpilih).
   * @param options.majorDimension - `ROWS`: value dikelompokkan per baris; `COLUMNS`: per kolom (default dari Sheets API: `ROWS`).
   * @param options.dateTimeRenderOption - Bentuk tanggal kalau `vro` bukan `AsFormatted`: `SERIAL_NUMBER` (angka tanggal spreadsheet) atau `FORMATTED_STRING` (teks sesuai format cell) (default dari Sheets API: `SERIAL_NUMBER`).
   */
  values<T = CellValue, Options extends ValuesOption = {}>(ranges: RangeType, options: Options = {} as Options): ValuesResult<T, Options> {
    let rawRanges = lazyWrap(ranges) as SingleRange[]
    if (!rawRanges.some(Array.isArray) && !isTypeOf('string', rawRanges))
      rawRanges = wrap(rawRanges) as unknown as SingleRange[]
    const {
      isAll = false,
      notFiltered = false,
      filterViewName = null,
      withRows = false,
      dateFormat = '',
      stack = Horizontal,
      vro = AsFormatted,
      fillEmpty = true,
      assignKeyWith = null,
      ...rest
    }: ValuesOption = isEmpty(options as Record<string, unknown>) ? this.valuesOption : options,
      dataProcess = (vals: KArray<CellValue[]>, rowCount: number): KArray<CellValue[]> => {
        if (rowCount !== Infinity && vals.length < rowCount)
          vals = vals.concat(repeat<CellValue[]>(() => [], rowCount - vals.length)) as KArray<CellValue[]>
        return vals.length ? vals : KArray.from(repeat<CellValue[]>(() => [], rowCount === Infinity ? 1 : rowCount))
      }
    let headerRow = keysOf(this.headerRow)[this.sheet[0]] ?? 1,
      columns: number[][] = [],
      sampleRange = '',
      keys = initArray() as KArray<string>,
      { sheet = this.sheet, ...optionsForAPI } = rest
    if (rawRanges.every(Array.isArray))
      headerRow = unique((rawRanges as RawRange[]).map(range => (range.at(-1) as RangeOptions | undefined)?.headerRow ?? 1))[0] ?? 1
    const a1Ranges = rawRanges.every(range => typeof range !== 'string' || !range.includes('!'))
      ? this.processRange(rawRanges, { sheet })
      : (rawRanges as string[]).filter(range => !range.includes('!') || this.processSheet([range.slice(0, range.lastIndexOf('!')).replace(/^'|'$/g, '')], null).length)
    if (!a1Ranges.length) {
      const empty = assignKeyWith ? {} : initArray()
      return trim(withRows && notFiltered ? { values: empty, rows: [] } : empty) as unknown as ValuesResult<T, Options>
    }
    if (notFiltered || assignKeyWith === Header) {
      sampleRange = a1Ranges[0]
      sheet = sampleRange.split('!')[0]
    }
    if (filterViewName || assignKeyWith === Header)
      columns = a1Ranges.map(range => editRange(range).column({ withLastColumn: true }) as number[])
    /** Baris-baris setiap range */
    const blocks = initArray(spreadsheet.Values.batchGet(this.spreadsheetId, {
      ranges: a1Ranges, ...optionsForAPI,
      valueRenderOption: vro
    }).valueRanges?.map((result, index) => {
      const vals = initArray(result.values || []) as unknown as KArray<CellValue[]>,
        rowCount = editRange(a1Ranges[index]).rowCount()
      if (assignKeyWith && assignKeyWith !== Header) {
        switch (assignKeyWith) {
          case Sheet:
            keys.push(result.range!.split('!')[0].replaceAll(`'`, ''))
            break
          case Range:
            keys.push(result.range!.split('!')[1])
            break
          case RangeAndSheet:
            keys.push(result.range!.replaceAll(`'`, ''))
        }
      }
      return dataProcess(vals, rowCount)
    })) as unknown as KArray<KArray<CellValue[]>>
    if (this.withLog)
      log('Options:', options)
    let combinedHeaders: string[] = [], widths: number[] = []
    const headers = assignKeyWith === Header
      ? this.headers({ sheet: sheet as string, headerRow, unshiftCounts: 0 })
      : null
    if (headers || (isAll && stack === Horizontal))
      widths = a1Ranges.map((range, no) => {
        const kRange = editRange(range),
          columnCount = kRange.columnCount()
        return match(true, [
          [columnCount !== Infinity, columnCount],
          [!!headers, () => max(headers!.length - (kRange.column() || 1) + 1, 0)]
        ], () => max(0, blocks[no].map(row => row.length)))
      })
    if (headers) {
      combinedHeaders = stack === Horizontal
        ? (a1Ranges as string[]).flatMap((range, no) => {
          const startCol = editRange(range).column() || 1,
            sliced = headers.cut(startCol, startCol + widths[no])
          return Array.from({ length: widths[no] }, (_, i) => sliced[i] || '')
        })
        : headers.cut(columns[0][0], columns.at(-1)![1])
    }
    /** Blok setiap range (dengan `assignKeyWith`, kecuali `Header`), selain itu baris kalau `isAll`, selain itu cell */
    let values: KArray<KArray<CellValue[]>> | KArray<CellValue[]> | KArray<CellValue> = blocks
    if (blocks.length && (!assignKeyWith || assignKeyWith === Header))
      if (isAll)
        if (stack === Vertical)
          values = blocks.flat(1) as KArray<CellValue[]>
        else if (fillEmpty) {
          const totalWidth = sum(widths),
            newValues = new KArray<CellValue[]>(blocks.map(data => data?.length ?? 0).max())
          newValues.iterate((_, r) => {
            const newRow = new Array<CellValue>(totalWidth)
            let colOffset = 0
            blocks.iterate((value, b) => {
              const rowData = value?.[r] ?? [],
                blockWidth = widths[b]

              for (let c = 0; c < blockWidth; c++)
                newRow[colOffset + c] = rowData?.[c] ?? ''

              colOffset += blockWidth
            })
            newValues[r] = newRow
          })
          values = newValues
        } else
          values = KArray.from({ length: blocks.map(block => block.length).max() }, (_, row) => blocks.map(block => (block[row] || [])).lazyFlat() as unknown as CellValue[])
      else {
        let rows = blocks.flat(1) as KArray<CellValue[]>
        if (fillEmpty)
          rows = rows.map(row => row?.length ? row : [''])
        values = rows.flat(1) as KArray<CellValue>
      }
    /** Nomor baris `[pertama, terakhir]` setiap kelompok baris yang terlihat, dengan `notFiltered` dan `withRows` */
    let visibleRows: Array<[number, number]> | null = null
    if (notFiltered) {
      let rangeRows = editRange(sampleRange).row({ withLastRow: true }),
        rows: Array<[number, number]> = [],
        firstRow = 0,
        currentRow = 0
      const rowProcess = (isHidden: boolean, index: number) => {
        if (!isHidden || firstRow)
          currentRow = rangeRows[0] + index
        if (firstRow && isHidden) {
          rows.push([firstRow, currentRow - 1])
          firstRow = 0
        }
        if (!firstRow && !isHidden)
          firstRow = currentRow
      }
      if (filterViewName) {
        const specsMap: KObject<SheetsV4.FilterCriteria> = initObject<SheetsV4.FilterCriteria>({})
        // noinspection JSUnresolvedReference
        const metadatas: Record<string, SheetsV4.RowData[]> = {},
          filterSpecs: SheetsV4.FilterSpec[] = this
            .get({ ranges: sampleRange, fields: 'sheets(filterViews)', sheet })
            .sheets
            ?.[0]
            .filterViews
            ?.find(filterView => filterView.title === filterViewName)
            ?.filterSpecs || []
        filterSpecs.forEach((spec: SheetsV4.FilterSpec) => {
          keysOf(specsMap)[spec.columnIndex!] = spec.filterCriteria
          if (this.withLog)
            log('Hidden Values:', spec.filterCriteria!.hiddenValues, '\nVisible Background Color:', spec.filterCriteria!.visibleBackgroundColor)
        })
        if (filterSpecs.some((filter: SheetsV4.FilterSpec) => filter.filterCriteria?.visibleBackgroundColor)) {
          const columnWithBgColor = specsMap.keys().filter(key => !!keysOf(specsMap)[key]!.visibleBackgroundColor),
            bgColorData = this.get({
              ranges: columnWithBgColor.map((key): RawRange => [rangeRows[0], Number(key) + 1, { endRow: rangeRows[1] }]),
              fields: 'sheets(data(rowData(values(effectiveFormat(backgroundColor)))))',
              sheet
            }).sheets![0].data!
          columnWithBgColor.forEach((columnIndex, realIndex) => {
            metadatas[columnIndex] = bgColorData[realIndex]?.rowData || []
          })
        }
        (values as KArray<CellValue[]>).change((rowData, row) => {
          let isHidden = false
          for (const columnIndex in keysOf(specsMap)) {
            const realIndex = Number(columnIndex) - columns[0][0] + 1,
              { hiddenValues, visibleBackgroundColor } = keysOf(specsMap)[columnIndex]!,
              background = metadatas?.[columnIndex]?.[row]?.values?.[0]?.effectiveFormat?.backgroundColor
            // noinspection JSDeprecatedSymbols
            if (
              containOneOf(String(rowData[realIndex] || ''), hiddenValues)
              // API menghilangkan komponen warna yang bernilai 0
              || (visibleBackgroundColor && !(background && (['red', 'green', 'blue'] as const).every(key => (background[key] ?? 0) === (visibleBackgroundColor[key] ?? 0))))
            )
              isHidden = true
          }
          if (withRows)
            rowProcess(isHidden, row)
          return !isHidden
        })
      } else {
        let rowMetadata: SheetsV4.DimensionProperties[] = []
        try {
          const sheetsData = this.get({
            ranges: a1Ranges,
            fields: 'sheets(data(rowMetadata(hiddenByFilter)))',
            sheet
          }).sheets![0].data!
          rowMetadata = isAll && stack === Vertical
            ? sheetsData.map((data: SheetsV4.GridData) => data.rowMetadata || []).flat(1)
            : sheetsData[0].rowMetadata || []
            ; (values as KArray<CellValue[] | CellValue>).change((_, index) => {
              const isNotHidden = !rowMetadata?.[index]?.hiddenByFilter
              if (withRows)
                rowProcess(!isNotHidden, index)
              return isNotHidden
            })
        } catch (e) {
          rowMetadata = []
        }
      }
      if (withRows) {
        if (firstRow) rows.push([firstRow, currentRow])
        visibleRows = rows
      }
    }
    if (dateFormat) {
      const formattingFunc = (cell: CellValue | Date): CellValue => isDate(cell) ? initDate(cell as Date).format(dateFormat) : cell as CellValue

      if (isAll) {
        const rows = values as KArray<KArray<CellValue>>,
          /** Untuk memangkas looping, baris 1 digunakan sebagai sample */
          // TODO: search() mengembalikan rentang [awal, akhir], bukan nomor kolom, jadi dateFormat dengan isAll belum berefek
          dateColumns = rows[0].search(value => isDate(value)) as unknown as number[]
        for (let r = 0; r < rows.length; r++)
          for (let c = 0; c < dateColumns.length; c++)
            rows[r][dateColumns[c]] = formattingFunc(rows[r][dateColumns[c]])
      } else {
        const cells = values as KArray<CellValue>
        for (let r = 0; r < cells.length; r++)
          cells[r] = formattingFunc(cells[r])
      }
    }
    const valuesByKey: Record<string, CellValue | CellValue[] | CellValue[][]> = {}
    switch (assignKeyWith) {
      case Header:
        combinedHeaders.forEach((header, index) => {
          // if (columns.every(column => !between(column[0], index, column[1]))) return
          const result = (values as KArray<CellValue[]>).map(value => value[index])
          valuesByKey[initString(header).toCamelCase().toString()] = result.length > 1 ? result : result[0]
        })
        break
      case Range:
      case Sheet:
      case RangeAndSheet:
        keys.iterate((key, no) => {
          const datas = (values as KArray<KArray<CellValue[]>>)[no]
          valuesByKey[key] = !isAll ? datas?.lazyFlat() : datas
        })
        break
    }
    const data = assignKeyWith ? valuesByKey : values
    return trim(visibleRows ? { values: data, rows: visibleRows } : data) as unknown as ValuesResult<T, Options>
  }

  /**
   * Nama baru untuk setiap sheet terpilih, sesuai urutan pilihan. Dicek dulu semuanya, sebelum ada request yang terkirim.
   * Daftar sheet dibaca ulang, karena nama yang sudah dipakai bisa belum ada di cache.
   * @param newName - Satu nama (hanya kalau sheet terpilih tepat satu), atau function yang menerima nama sheet dan mengembalikan nama barunya.
   * @param isCopy - `true`: namanya untuk salinan, jadi nama sheet terpilih juga tidak boleh dipakai; `false`: nama sheet terpilih boleh dipakai lagi, misalnya untuk bertukar nama.
   * @internal
   */
  newSheetNames(newName: NewSheetName, isCopy: boolean): string[] {
    if (typeof newName !== 'function' && this.sheet.length > 1)
      throw Error(localize({
        id: `Ada ${this.sheet.length} sheet yang terpilih, jadi nama barunya harus berupa function, misalnya sheet => sheet + ' baru'.`,
        en: `${this.sheet.length} sheets are selected, so the new name must be a function, for example sheet => sheet + ' new'.`
      }))
    const names = Array.from(this.sheet, sheet => (typeof newName === 'function' ? newName(sheet) : newName).toString()),
      // Seperti di Sheets, huruf besar dan kecil dianggap sama
      keys = names.map(name => name.toLowerCase()),
      repeated = names.find((_, index) => keys.indexOf(keys[index]) !== index)
    if (repeated !== undefined)
      throw Error(localize({ id: `Nama baru ${repeated} dipakai untuk lebih dari satu sheet.`, en: `The new name ${repeated} is used for more than one sheet.` }))
    this.readSheetIds()
    const usedKeys = Object.keys(keysOf(this.sheetId)).filter(name => isCopy || !this.sheet.includes(name)).map(name => name.toLowerCase()),
      used = names.find((_, index) => usedKeys.includes(keys[index]))
    if (used !== undefined)
      throw Error(localize({ id: `Nama baru ${used} sudah dipakai sheet lain.`, en: `The new name ${used} is already used by another sheet.` }))
    return names
  }

  /**
   * Langsung menduplikasi setiap sheet terpilih di spreadsheet yang sama, lalu memilih semua salinannya.
   * @param newName - Nama salinannya: string kalau sheet terpilih tepat satu, atau function `(namaSheet) => namaBaru` untuk satu atau beberapa sheet. Error kalau berupa string padahal sheet terpilih lebih dari satu, atau kalau nama barunya kembar atau sudah dipakai sheet lain.
   */
  duplicateSheet(newName: NewSheetName): SpreadsheetManipulation {
    if (!this.sheet.length)
      return this
    const names = this.newSheetNames(newName, true),
      copies = Array.from(this.sheet, sheet => spreadsheet.Sheets.copyTo({ destinationSpreadsheetId: this.spreadsheetId }, this.spreadsheetId, keysOf(this.sheetId)[sheet]!))
    // Nama dari API ("Copy of ...") dulu, supaya pilihannya tetap menunjuk ke salinannya kalau ganti namanya gagal
    copies.forEach(({ title, sheetId }) => this.sheetId.set(title, sheetId))
    this.sheet = initArray(copies.map(({ title }) => title)).castToString()
    return this.applySheetNames(names)
  }

  /**
   * Langsung mengganti nama setiap sheet terpilih via updateSheetProperties request, lalu memilih sheet itu dengan nama barunya.
   * Kalau request-nya gagal, pilihan sheet tetap memakai nama lama.
   * @param newName - Nama barunya: string kalau sheet terpilih tepat satu, atau function `(namaSheet) => namaBaru` untuk satu atau beberapa sheet. Error kalau berupa string padahal sheet terpilih lebih dari satu, atau kalau nama barunya kembar atau sudah dipakai sheet lain.
   */
  renameSheet(newName: NewSheetName): SpreadsheetManipulation {
    if (!this.sheet.length)
      return this
    return this.applySheetNames(this.newSheetNames(newName, false))
  }

  /**
   * Mengirim nama baru sheet terpilih, lalu memilih sheet itu dengan nama barunya. Kalau request-nya gagal, pilihannya tidak berubah.
   * @param names - Nama baru setiap sheet terpilih, sesuai urutan pilihan.
   * @internal
   */
  applySheetNames(names: string[]): SpreadsheetManipulation {
    const oldNames = Array.from(this.sheet),
      rename = (title: string, index: number) => ({
        updateSheetProperties: {
          properties: {
            sheetId: keysOf(this.sheetId)[oldNames[index]],
            title
          },
          fields: 'title'
        }
      }),
      // Sheets API mengganti nama satu per satu dan menolak nama yang masih dipakai sheet lain, misalnya saat dua nama bertukar
      isTaken = names.some((name, index) => oldNames.some((oldName, no) => no !== index && oldName.toLowerCase() === name.toLowerCase())),
      response = this.batchUpdate({
        requests: [
          ...(isTaken ? names.map((_, index) => rename(`#TEMP#${index}_${Date.now()}`, index)) : []),
          ...names.map(rename)
        ]
      })
    this.resetLayoutCache()
    if (!response)
      return this
    /** Memindahkan isi key nama lama ke nama baru; dibuat ulang supaya nama yang saling bertukar tetap benar */
    const renameKeys = (object: KObject<number>): KObject<number> => initObject<number>(Object.fromEntries(
        Object.entries(keysOf(object)).map(([name, value]) => [names[oldNames.indexOf(name)] ?? name, value!])
      ))
    this.sheetId = renameKeys(this.sheetId)
    this.headerRow = renameKeys(this.headerRow)
    this.sheet = initArray(names).castToString()
    // Dibaca ulang oleh protect(): isinya masih memakai nama lama
    delete this.deleteProtections
    return this
  }

  /**
   * Memindahkan fokus cursor aktif ke range A1N target pada sheet aktif.
   * @param to - Range: notasi A1 (`'A1:C5'`), `[baris, kolom, opsi]` (kolom berupa string adalah nama header, opsinya lihat `RangeOptions`), atau array berisi beberapa range. Hanya range pertama yang dipakai.
   */
  moveFocus(to: RangeType): SpreadsheetManipulation {
    this.selectedSheet().setActiveRange(
      this.selectedSheet().getRange(this.processRange(to, { sheet: this.selectedSheet().getName() })[0])
    )
    return this
  }

  /**
   * Mencari baris/kolom yang mengandung searchValues menggunakan createTextFinder pada range tertentu.
   * @param startRowOrRow - Baris awal pencarian (`Row`), atau baris yang dicari (`Column`).
   * @param startColumnOrColumn - Kolom yang dicari (`Row`), atau kolom awal pencarian (`Column`): nomor kolom atau nama header.
   * @param searchValues - Teks yang dicari, atau array yang dicoba berurutan sampai ada yang ketemu. `NotEmpty`: cell terakhir yang berisi; string kosong: baris setelahnya.
   * @param type - `Row`: mencari ke bawah sampai baris terakhir; `Column`: mencari ke kanan sampai kolom terakhir. Hasilnya tetap nomor baris.
   * @param options.sheet - Nama satu sheet (default sheet terpilih pertama).
   * @param options.headerRow - Nomor baris header (default baris header sheet itu dari opsi `headerRow` atau `setHeaderRow()`, kalau tidak ada `1`).
   * @param options.defaultValue - Nilai kalau tidak ada yang ketemu atau `type` tidak valid (default `0`).
   * @param options.matchEntire - `true`: seluruh isi cell harus sama dengan teks yang dicari; `false`: cukup mengandung (default `false`).
   * @param options.matchCase - `true`: huruf besar dan kecil dibedakan (default `false`).
   * @param options.regex - `true`: teks yang dicari dibaca sebagai regular expression (default `false`).
   * @param options.includeFormula - `true`: teks formula ikut dicari (default `false`).
   * @param options.endColumn - Kolom akhir: nomor atau nama header; dengan `Column` selalu kolom terakhir (default `null`: sama dengan kolom awal).
   * @param options.endRow - Baris akhir untuk `Column`; dengan `Row` tidak dipakai (default `null`: sama dengan baris awal).
   * @param options.untilLastRow - Selalu `true` dengan `Row`. Dengan `Column`, `true` memperluas pencarian sampai baris terakhir (default `false`).
   * @param options.untilLastColumn - Dengan `Column`, `true`: range tanpa kolom akhir. Dengan `Row`, `true` menghasilkan error (default `false`).
   * @param options.isLastHeader - `true`: nama header berarti kolom terakhir dengan nama itu (default `false`).
   * @param options.rowCount - Jumlah baris untuk `Column`, menggantikan `endRow`; dengan `Row` tidak dipakai (default `null`).
   * @param options.columnCount - Jumlah kolom untuk `Row` kalau `endColumn` tidak diisi; dengan `Column` tidak dipakai (default `null`).
   * @param options.headerOrder - Nama header berarti kolom ke-n dengan nama itu (default `1`).
   */
  search(startRowOrRow: number | string, startColumnOrColumn: string | number, searchValues: string | string[], type: typeof Column | typeof Row, options: { defaultValue?: number } & RangeOptions & FindOptions & { sheet?: string } = {}): number {
    const {
      sheet = this.sheet[0],
      headerRow = keysOf(this.headerRow)[sheet] ?? 1,
      defaultValue = 0,
      matchEntire = false,
      matchCase = false,
      regex = false,
      includeFormula = false,
      ...rangeOptions
    } = options
    const optionsForRange: RangeOptions = { ...rangeOptions, headerRow }
    if (this.withLog)
      log(headerRow)
    switch (type) {
      case Column:
        optionsForRange.endColumn = this.max(Column, { sheet })
        break
      case Row:
        optionsForRange.untilLastRow = true
        break
      default:
        return defaultValue
    }
    const range = SpreadsheetApp
      .openById(this.spreadsheetId)
      .getSheetByName(sheet)!
      .getRange(this.processRange([startRowOrRow as number, startColumnOrColumn, optionsForRange], { sheet })[0].split('!')[1])
    searchValues = lazyWrap<string>(searchValues)
    let result = 0, i = 0
    while (i < searchValues.length && !result) {
      if (searchValues[i] === NotEmpty || !searchValues[i])
        result = (range.createTextFinder('.+').matchEntireCell(true).useRegularExpression(true).findPrevious()?.getRow() ?? (!searchValues[i] ? range.getRow() - 1 : 0)) + Number(!searchValues[i])
      else {
        let textFinder = range.createTextFinder(searchValues[i])
        if (matchEntire)
          textFinder = textFinder.matchEntireCell(matchEntire)
        if (matchCase)
          textFinder = textFinder.matchCase(matchCase)
        if (includeFormula)
          textFinder = textFinder.matchFormulaText(includeFormula)
        if (regex)
          textFinder = textFinder.useRegularExpression(regex)
        result = textFinder.findNext()?.getRow() as number
      }
      if (this.withLog)
        log(localize({ id: `Hasil pencarian ke-${i + 1}:`, en: `Search result #${i + 1}:` }), result)
      i++
    }
    return result ?? defaultValue
  }

  /**
   * Mengantrekan tahun di baris 1 dan bulan di baris 2, di kolom terakhir setiap sheet terpilih.
   * @param date - Tanggal dari `initDate()`.
   */
  updateDate(date: KDate): SpreadsheetManipulation {
    this.sheet.forEach(sheet => {
      const column = this.max(Column, { sheet })
      this
        .setValues([1, column], date.year, { sheet })
        .setValues([2, column], date.month, { sheet })
    })
    return this
  }

  /**
   * Langsung memindahkan sheet terpilih ke posisi tertentu, sesuai urutan pilihan.
   * @param position - Posisi sheet pertama, mulai dari 1.
   */
  changeSheetPosition(position: number): SpreadsheetManipulation {
    if (this.sheet.length) {
      const order = this
        .get({ fields: fields().sheets().properties().title().index(), sheet: null })
        .sheets!
        .map(sheet => sheet.properties!)
        .sort((a, b) => subtract(a.index, b.index, { positive: false }))
        .map(properties => properties.title!),
        next = order.filter(name => !this.sheet.includes(name))[position - 1]
      this.batchUpdate({
        requests: this.sheet.map(sheet => {
          const index = next ? order.indexOf(next) : order.length,
            current = order.indexOf(sheet)
          order.splice(current, 1)
          order.splice(index > current ? index - 1 : index, 0, sheet)
          return {
            updateSheetProperties: {
              properties: {
                sheetId: keysOf(this.sheetId)[sheet],
                index
              },
              fields: 'index'
            }
          }
        })
      })
    }
    return this
  }

  /**
   * Langsung memindahkan sheet terpilih ke sebelum sheet tertentu, sesuai urutan pilihan.
   * @param sheet - Nama sheet tujuan. Kalau tidak ada, tidak ada yang dipindahkan.
   */
  placeSheetBefore(sheet: string | number): SpreadsheetManipulation {
    const [target] = this.processSheet([sheet.toString()], null),
      moved = this.sheet.filter(name => name !== target)
    if (!target || !moved.length)
      return this
    const indexes = parse<number>(
      this.get({ sheet: null, fields: 'sheets.properties(title,index)' }).sheets!
        .map(({ properties }) => ({ [properties!.title!]: properties!.index ?? 0 }))
    )
    let index = indexes[target]
    this.batchUpdate({
      requests: moved.map(name => ({
        updateSheetProperties: {
          properties: {
            sheetId: keysOf(this.sheetId)[name],
            // Sheets API menghitung index sebelum pemindahan. Sheet dari kanan menggeser target satu posisi, dari kiri tidak.
            index: indexes[name] > indexes[target] ? index++ : index
          },
          fields: 'index'
        }
      }))
    })
    return this
  }

  /**
   * Mengatur perataan horizontal (horizontalAlignment) pada range via repeatCell request ke seluruh sheet target.
   * @param range - Range: notasi A1 (`'A1:C5'`), `[baris, kolom, opsi]` (kolom berupa string adalah nama header, opsinya lihat `RangeOptions`), atau array berisi beberapa range.
   * @param alignment - `Left`, `Center`, atau `Right`.
   * @param options.sheet - Sheet yang dipakai: satu nama atau array nama (default sheet terpilih).
   * @return SpreadsheetManipulation
   */
  alignHorizontal(range: RangeType, alignment: HorizontalAlignment, options: { sheet?: SheetType } = {}) {
    const { sheet = this.sheet } = options,
      processedSheet = this.processSheet(sheet, null)
    return this.addRequests(
      processedSheet.map(sheet => ({
        repeatCell: {
          range: this.toGridRange(sheet, range),
          cell: {
            userEnteredFormat: {
              horizontalAlignment: alignment
            }
          },
          fields: 'userEnteredFormat.horizontalAlignment'
        }
      }))
    )
  }

  /**
   * Menambahkan request mergeCells pada range yang diproses ke seluruh sheet target.
   * @param range - Range: notasi A1 (`'A1:C5'`), `[baris, kolom, opsi]` (kolom berupa string adalah nama header, opsinya lihat `RangeOptions`), atau array berisi beberapa range.
   * @param type - `MergeAll`: jadi satu cell; `MergeVertically`: digabung per kolom; `MergeHorizontally`: digabung per baris (default `MergeAll`).
   */
  merge(range: RangeType, type: typeof MergeAll | typeof MergeVertically | typeof MergeHorizontally = MergeAll): SpreadsheetManipulation {
    return this.addRequests(
      this.processRange(range).map(range => ({
        mergeCells: {
          range: this.toGridRange(range.split('!')[0], range),
          mergeType: type
        }
      }))
    )
  }

  /**
   * Menambahkan request unmergeCells pada range yang diproses ke seluruh sheet target.
   * @param range - Range: notasi A1 (`'A1:C5'`), `[baris, kolom, opsi]` (kolom berupa string adalah nama header, opsinya lihat `RangeOptions`), atau array berisi beberapa range.
   */
  unmerge(range: RangeType): SpreadsheetManipulation {
    return this.addRequests(
      this.processRange(range).map(range => ({
        unmergeCells: {
          range: this.toGridRange(range.split('!')[0], range)
        }
      }))
    )
  }

  /**
   * Mengatur warna teks foreground pada range, mendukung input hex string atau objek RGB.
   * @param range - Range: notasi A1 (`'A1:C5'`), `[baris, kolom, opsi]` (kolom berupa string adalah nama header, opsinya lihat `RangeOptions`), atau array berisi beberapa range.
   * @param color - Warna hex, atau object `{ red, green, blue, alpha }` dengan nilai 0 sampai 1. Object kosong menghapus warnanya.
   * @param type - `Text` untuk warna teks atau `Background` untuk warna latar.
   * @param options.sheet - Sheet yang dipakai: satu nama atau array nama (default sheet terpilih).
   */
  setColor(range: RangeType, color: string | SheetsV4.Color, type: typeof Text | typeof Background, options: { sheet?: SheetType } = {}): SpreadsheetManipulation {
    if (notSameWith(type, Text, Background)) {
      log(localize({ id: 'Tipe:', en: 'Type:' }), type, localize({ id: 'tidak valid. SKIP.', en: 'is not valid. SKIP.' }))
      return this
    }
    const { sheet = this.sheet } = options,
      processedSheet = this.processSheet(sheet, null)
    const sheetsColor = typeof color === 'string' ? toSheetsAPIColor(color) : color,
      isColorEmpty = isEmpty(sheetsColor as Record<string, number>)
    if (!('alpha' in sheetsColor) && !isColorEmpty)
      sheetsColor.alpha = 1
    const buildColor = () => {
      switch (type) {
        case Text:
          return {
            cell: {
              userEnteredFormat: isColorEmpty
                ? {}
                : {
                  textFormat: {
                    foregroundColor: sheetsColor
                  }
                }
            },
            fields: 'userEnteredFormat.textFormat.foregroundColor'
          }
        case Background:
          return {
            cell: {
              userEnteredFormat: isColorEmpty
                ? {}
                : {
                  backgroundColor: sheetsColor
                }
            },
            fields: 'userEnteredFormat.backgroundColor'
          }
      }
    }
    return this.addRequests(
      processedSheet.map(sheet => ({
        repeatCell: {
          range: this.toGridRange(sheet, range),
          ...buildColor()
        }
      }))
    )
  }

  /**
   * Mengantrekan aturan conditional formatting untuk setiap range.
   * @param range - Range: notasi A1 (`'A1:C5'`), `[baris, kolom, opsi]` (kolom berupa string adalah nama header, opsinya lihat `RangeOptions`), atau array berisi beberapa range.
   * @param type - `BooleanRule` (format kalau kondisi terpenuhi) atau `GradientRule` (gradasi warna).
   * @param rule - Object aturan Sheets API yang sesuai dengan `type`.
   */
  addConditionalFormatting(range: RangeType, type: typeof BooleanRule | typeof GradientRule, rule: SheetsV4.BooleanRule | SheetsV4.GradientRule) {
    return this.addRequests(
      this.processRange(range).map(range => ({
        addConditionalFormatRule: {
          rule: {
            // API menerima satu GridRange, bukan daftar
            ranges: this.toGridRange(range.split('!')[0], range) as GridRange[],
            [type]: rule
          }
        }
      }))
    )
  }

  /**
   * Mengubah lebar pixel kolom tertentu via updateDimensionProperties request. Kolom berupa string adalah nama header.
   * @param columns - Nomor kolom mulai dari 1 atau nama header, satu atau array.
   * @param sizeInPixel - Lebar kolom dalam piksel.
   * @param options.headerRow - Nomor baris header untuk nama header (default baris header sheet itu dari opsi `headerRow` atau `setHeaderRow()`, kalau tidak ada `1`).
   * @param options.headerOrder - Nama header berarti kolom ke-n dengan nama itu; error kalau tidak ada (default `1`).
   * @param options.isLastHeader - `true`: nama header berarti kolom terakhir dengan nama itu, `headerOrder` tidak dipakai (default `false`).
   */
  resize(columns: ColumnType, sizeInPixel: number, options: HeaderPosition = {}): SpreadsheetManipulation {
    const toProcessedColumns = (initArray(columns) as KArray<SingleColumnType>).unique()

    return this.addRequests(
      this.sheet.flatMap((sheet: string) => toProcessedColumns.map(nameOrNumber => {
        const column = this.columnNumber(nameOrNumber, sheet, options)
        return {
          updateDimensionProperties: {
            range: {
              sheetId: keysOf(this.sheetId)[sheet],
              dimension: 'COLUMNS' as const,
              startIndex: column - 1,
              endIndex: column
            },
            properties: {
              pixelSize: sizeInPixel
            },
            fields: 'pixelSize'
          }
        }
      }))
    )
  }

  /**
   * Menambahkan request autoFill pada range untuk mengisi pola data secara otomatis.
   * @param range - Range: notasi A1 (`'A1:C5'`), `[baris, kolom, opsi]` (kolom berupa string adalah nama header, opsinya lihat `RangeOptions`), atau array berisi beberapa range. Data yang sudah ada di dalamnya jadi pola.
   */
  autoFill(range: RangeType): SpreadsheetManipulation {
    return this.addRequests(this.sheet.map(sheet => ({
      autoFill: {
        range: this.toGridRange(sheet, range),
        useAlternateSeries: false
      }
    })))
  }

  /**
   * Replikasi Find & Replace (Ctrl+H) via findReplace request, mendukung regex, matchCase, matchEntire.
   * @param options.find - Teks yang dicari. Kalau kosong, tidak ada yang diantrekan (default string kosong).
   * @param options.replace - Teks penggantinya (default string kosong).
   * @param options.range - Range tempat mencari (default `null`: seluruh `sheet`).
   * @param options.matchEntire - `true`: seluruh isi cell harus sama dengan teks yang dicari; `false`: cukup mengandung (default `false`).
   * @param options.matchCase - `true`: huruf besar dan kecil dibedakan (default `false`).
   * @param options.regex - `true`: teks yang dicari dibaca sebagai regular expression (default `false`).
   * @param options.includeFormula - `true`: teks formula ikut dicari (default `false`).
   * @param options.sheet - Sheet tempat mencari; `All` tanpa `range` berarti semua sheet (default sheet terpilih).
   * @param options.except - Nama sheet yang dilewati (default `null`: tidak ada).
   */
  replace(options: { find?: string, replace?: string, range?: RangeType, sheet?: SheetType, except?: SheetType } & FindOptions = {}): SpreadsheetManipulation {
    const {
      find = '',
      replace = '',
      range = null,
      matchEntire = false,
      matchCase = false,
      regex = false,
      includeFormula = false,
      sheet = this.sheet,
      except = null
    } = options
    if (!find) return this
    if (regex && matchEntire)
      log(localize({ id: 'Pemberitahuan: Variabel matchEntire Anda tidak akan digunakan karena Anda sudah memakai regex', en: 'Notice: your matchEntire option will not be used because you already use a regex' }))
    const request: SheetsV4.FindReplaceRequest = {
      find: find.toString(),
      replacement: replace.toString()
    }
    if (matchCase)
      request.matchCase = true
    if (matchEntire)
      request.matchEntireCell = true
    if (regex)
      request.searchByRegex = true
    if (includeFormula)
      request.includeFormulas = true
    if (!range) {
      if (sameWith<SheetType>(All, sheet, (sheet as SingleSheetType[])[0], { logic: Or, withLog: this.withLog } as {} as SheetType)) {
        request.allSheets = true
        return this.addRequests({ findReplace: request })
      }
      return this.addRequests(this.processSheet(sheet, except).map(sheet => ({
        findReplace: {
          ...request,
          sheetId: keysOf(this.sheetId)[sheet]
        }
      })))
    }
    return this.addRequests(
      this.processRange(range, { sheet, except }).map(range => ({
        findReplace: { ...request, range: this.toGridRange(...(range.split('!') as [string, string])) }
      }))
    )
  }

  /**
   * Menghapus sheet, proteksi, filter, baris, atau kolom berdasarkan tipe dengan opsi include/except.
   * Sheet, baris, dan kolom langsung dihapus tanpa menunggu `run()`.
   * @param type - `Sheet`, `Row`, `Column`, `Protection`, atau `Filter`.
   * @param options.include - Hanya sheet ini yang diproses; pilihan sheet di object ini ikut berubah (default `null`: semua sheet terpilih).
   * @param options.except - Sheet yang dilewati; pilihan sheet di object ini ikut berubah (default `null`: tidak ada).
   * @param options.number - Untuk `Row` dan `Column`, wajib: satu nomor mulai dari 1, atau `[pertama, terakhir]` (default `null`).
   * @param options.key - Untuk `Protection`: hanya proteksi dengan deskripsi ini (default `null`: semua proteksi).
   * @param options.range - Untuk `Protection`: range yang dikirim saat membaca proteksi (default `null`: seluruh sheet).
   */
  delete(type: typeof Row | typeof Column | typeof Sheet | typeof Protection | typeof Filter, options: DeleteOptions = {}): SpreadsheetManipulation {
    const { include = null, except = null, number = null, key = null, range = null } = options,
      sheet = this.sheet

    if (include && except)
      log(localize({ id: 'WARNING! Sintaks redundan. Pilih antara \'include\' ataupun \'except\'', en: 'WARNING! Redundant syntax. Choose either \'include\' or \'except\'' }))
    if (include) {
      const included = lazyWrap(include) as SingleSheetType[]
      sheet.change(sheet => included.includes(sheet))
    }
    if (except) {
      const excluded = lazyWrap(except) as SingleSheetType[]
      sheet.change(sheet => !excluded.includes(sheet))
    }

    if (!sheet.length)
      return this

    switch (type) {
      case Sheet:
        this.batchUpdate({
          requests: sheet.map(sheet => ({
            deleteSheet: {
              sheetId: keysOf(this.sheetId)[sheet]
            }
          })),
          withoutRetry: true
        })
        resetCache()
        break
      case Protection:
        this.addRequests(
          (this.get({
            fields: `sheets(protectedRanges(protectedRangeId${key ? ',description' : ''}))`,
            ranges: range,
            sheet
          }).sheets || [])
            .flatMap((sheet: SheetsV4.Sheet) => sheet.protectedRanges || [])
            .filter((prot: SheetsV4.ProtectedRange) => prot?.protectedRangeId && (key ? prot.description === key : true))
            .map((protection: SheetsV4.ProtectedRange) => {
              log(localize({ id: 'Menghapus proteksi', en: 'Deleting the protection' }), protection.protectedRangeId)
              if (protection.description)
                delete protection.description
              return {
                deleteProtectedRange: protection
              }
            })
        )
        break
      // @ts-expect-error: sengaja lanjut ke default
      case Filter:
        this.addRequests(
          sheet.map(sheet => ({
            clearBasicFilter: {
              sheetId: keysOf(this.sheetId)[sheet]
            }
          }))
        )
      default:
        if (notSameWith(type, Row, Column) || !number) {
          log(localize({ id: 'Nomor baris belum didefinisikan atau tipe tidak valid. Skip', en: 'The row number is not defined or the type is not valid. Skip' }))
          return this
        }
        const [first, last] = typeof number === 'number' ? repeat(number, 2) : number
        this.batchUpdate({
          requests: sheet.map(sheet => ({
            deleteDimension: {
              range: {
                sheetId: keysOf(this.sheetId)[sheet],
                dimension: type as typeof Row | typeof Column,
                startIndex: first - 1,
                endIndex: last
              }
            }
          })),
          withoutRetry: true
        })
        this.resetLayoutCache()
        break
    }
    return this
  }

  /**
   * Menyalin range dari sourceSheet ke targetSheet dengan pasteType tertentu (format/formula/normal).
   *
   * Catatan: kalau `range` memakai nama header, pastikan semua sheet terpilih punya header itu. Sheet yang tidak punya
   * dilewati sebagai sumber, dan kalau sumbernya tersisa 1, `targetRange` di sheet itu terisi data dari sheet lain.
   * @param range - Range sumber. Range: notasi A1 (`'A1:C5'`), `[baris, kolom, opsi]` (kolom berupa string adalah nama header, opsinya lihat `RangeOptions`), atau array berisi beberapa range.
   * @param options.pasteType - Yang ditempel: `PasteNormal` (semuanya), `PasteValues`, `PasteFormula`, `PasteFormat`, `PasteDataValidation`, `PasteConditionalFormatting`, atau `PasteNoBorders` (default `PasteNormal`).
   * @param options.targetRange - Range tujuan (default `null`: sama dengan `range`).
   * @param options.sourceSheet - Sheet asal (default sheet terpilih pertama, atau semua sheet terpilih kalau `targetRange` diisi).
   * @param options.targetSheet - Sheet tujuan (default sheet terpilih selain `sourceSheet`, atau semua sheet terpilih kalau `targetRange` diisi tanpa `sourceSheet`).
   */
  copyPaste(range: RangeType, options: CopyPasteOptions = {}): SpreadsheetManipulation {
    const {
      pasteType = PasteNormal,
      targetRange = null,
      sourceSheet = targetRange ? this.sheet : this.sheet.get(1) as string,
      targetSheet = targetRange && !options.sourceSheet ? this.sheet : this.sheet.filter(name => name !== sourceSheet),
    } = options
    const
      sourceRanges = this.processRange(range, { sheet: sourceSheet }),
      targetRanges = this.processRange(targetRange ?? sourceRanges, { sheet: targetSheet })
    log({ sourceSheet, targetSheet })
    if (!sourceRanges.length)
      return this
    const sameLength = sourceRanges.length === targetRanges.length
    if (sourceRanges.length > 1 && !sameLength && sameWith(sourceSheet, targetSheet)) {
      log(localize({ id: 'Jumlah target range & sumber range tidak sama. SKIP.', en: 'Count of target range(s) and source range(s) is different. SKIP.' }))
      return this
    }
    let sourceIndex = 0
    return this.addRequests(targetRanges.map((rangeWithSheet, no) => {
      const [sourceSheet, sourceRange] = (sameLength ? sourceRanges[no] : (sourceRanges[sourceIndex] ?? sourceRanges[(sourceIndex = 0)])).split('!'),
        [targetSheet, targetRange] = rangeWithSheet.split('!')
      sourceIndex++
      return {
        copyPaste: {
          source: this.toGridRange(sourceSheet, sourceRange),
          destination: this.toGridRange(targetSheet, targetRange ?? sourceRange),
          pasteType
        }
      }
    }))
  }

  /**
   * Mengatur format tanggal pada range via repeatCell numberFormat request ke seluruh sheetId target.
   * @param range - Range: notasi A1 (`'A1:C5'`), `[baris, kolom, opsi]` (kolom berupa string adalah nama header, opsinya lihat `RangeOptions`), atau array berisi beberapa range.
   * @param format - Pola tanggal Sheets, misalnya `dd/mm/yyyy`.
   */
  formatDate(range: RangeType, format: string): SpreadsheetManipulation {
    const add = (sheet: string) => ({
      repeatCell: {
        range: this.toGridRange(sheet, range),
        cell: {
          userEnteredFormat: {
            numberFormat: {
              type: 'DATE' as const,
              pattern: format
            }
          }
        },
        fields: 'userEnteredFormat.numberFormat'
      }
    })
    return this.addRequests(this.sheet.map(add))
  }

  /**
   * Menyembunyikan atau menampilkan sheet/baris/kolom via updateSheetProperties atau updateDimensionProperties.
   * Kolom berupa string adalah nama header, dicari di setiap sheet.
   * @param type - `Sheet`, `Row`, atau `Column`.
   * @param view - `true` menampilkan, `false` menyembunyikan.
   * @param options.columnOrRow - Baris atau kolom pertama, mulai dari 1, atau nama header untuk kolom; wajib untuk `Row` dan `Column` (default `null`).
   * @param options.count - Jumlah baris atau kolom (default `1`).
   * @param options.except - Untuk `Sheet`: nama sheet yang tidak diubah (default `null`: tidak ada).
   * @param options.headerRow - Nomor baris header untuk nama header (default baris header sheet itu dari opsi `headerRow` atau `setHeaderRow()`, kalau tidak ada `1`).
   * @param options.headerOrder - Nama header berarti kolom ke-n dengan nama itu; error kalau tidak ada (default `1`).
   * @param options.isLastHeader - `true`: nama header berarti kolom terakhir dengan nama itu, `headerOrder` tidak dipakai (default `false`).
   */
  toggleView(type: typeof Sheet | typeof Row | typeof Column, view: boolean, options: { columnOrRow?: number | string, count?: number, except?: SheetType } & HeaderPosition = {}): SpreadsheetManipulation {
    const { columnOrRow = null, count = 1, except = null } = options
    if (!this.sheet)
      return this
    if (notSameWith(type, Sheet, Row, Column)) {
      log(localize({ id: 'Tipe', en: 'Type' }), type, localize({ id: 'tidak valid. Proses hide diskip.', en: 'is not valid. Hiding is skipped.' }))
      return this
    }
    if (type === Sheet) {
      const excluded = lazyWrap(except) as Array<SingleSheetType | null>,
        add = (sheet: string) => ({
          updateSheetProperties: {
            properties: {
              sheetId: keysOf(this.sheetId)[sheet],
              hidden: !view
            },
            fields: 'hidden'
          }
        })
      return this.addRequests(this.sheet.filter(sheet => !excluded.includes(sheet)).map(add))
    } else {
      const add = (sheet: string) => {
        const startIndex = (type === Column ? this.columnNumber(columnOrRow as SingleColumnType, sheet, options) : columnOrRow as number) - 1
        return {
          updateDimensionProperties: {
            range: {
              sheetId: keysOf(this.sheetId)[sheet],
              dimension: type,
              startIndex,
              endIndex: startIndex + count
            },
            properties: {
              hiddenByUser: !view
            },
            fields: 'hiddenByUser'
          }
        }
      }
      return this.addRequests(this.sheet.map(add))
    }
  }

  /**
   * Langsung menyisipkan baris atau kolom baru setelah posisi tertentu dengan opsi inherit format.
   * Angka mulai dari 1, string adalah nama header (hanya untuk kolom).
   * @param columnOrRow - Nomor baris atau kolom mulai dari 1, atau nama header untuk kolom. Yang baru disisipkan setelahnya.
   * @param type - `Column` untuk kolom atau `Row` untuk baris.
   * @param options.count - Jumlah baris atau kolom baru (default `1`).
   * @param options.inherit - `true`: format mengikuti baris atau kolom sebelumnya; `false`: mengikuti yang sesudahnya (default `true`).
   * @param options.headerRow - Nomor baris header untuk nama header (default baris header sheet itu dari opsi `headerRow` atau `setHeaderRow()`, kalau tidak ada `1`).
   * @param options.headerOrder - Nama header berarti kolom ke-n dengan nama itu; error kalau tidak ada (default `1`).
   * @param options.isLastHeader - `true`: nama header berarti kolom terakhir dengan nama itu, `headerOrder` tidak dipakai (default `false`).
   */
  insertAfter(columnOrRow: number | string, type: typeof Column | typeof Row, options: { count?: number, inherit?: boolean } & HeaderPosition = {}): SpreadsheetManipulation {
    if (notSameWith(type, Column, Row))
      throw Error(localize({ id: `Tipe ${type} tidak valid`, en: `The type ${type} is not valid` }))
    if (isString(columnOrRow) && type === Row)
      throw Error(localize({ id: `Baris ${columnOrRow} tidak valid`, en: `The row ${columnOrRow} is not valid` }))

    const { count = 1, inherit = true } = options,
      add = (sheet: string) => {
        const startIndex = this.columnNumber(columnOrRow, sheet, options)
        return {
          insertDimension: {
            range: {
              sheetId: keysOf(this.sheetId)[sheet],
              dimension: type,
              startIndex,
              endIndex: startIndex + count
            },
            inheritFromBefore: inherit
          }
        }
      },
      requests = this.sheet.map(add)
    if (!requests.length)
      return this
    this.batchUpdate({ requests, withoutRetry: true })
    this.resetLayoutCache()
    return this
  }

  /**
   * Langsung memindahkan baris atau kolom ke posisi `to`. Angka adalah indeks mulai dari 0, string adalah nama header (hanya untuk kolom).
   * @param columnOrRow - Baris atau kolom pertama yang dipindahkan: indeks mulai dari 0, atau nama header untuk kolom.
   * @param type - `Column` untuk kolom atau `Row` untuk baris.
   * @param to - Posisi tujuan, dihitung sebelum pemindahan: indeks mulai dari 0, atau nama header (ditaruh sebelum kolom itu).
   * @param options.sheet - Sheet yang dipakai: satu nama atau array nama (default sheet terpilih).
   * @param options.count - Jumlah baris atau kolom yang dipindahkan (default `1`).
   * @param options.headerRow - Nomor baris header untuk nama header di `columnOrRow` dan `to` (default baris header sheet itu dari opsi `headerRow` atau `setHeaderRow()`, kalau tidak ada `1`).
   * @param options.headerOrder - Nama header di `columnOrRow` berarti kolom ke-n dengan nama itu; error kalau tidak ada (default `1`).
   * @param options.isLastHeader - `true`: nama header di `columnOrRow` berarti kolom terakhir dengan nama itu, `headerOrder` tidak dipakai (default `false`).
   * @param options.toHeaderOrder - Sama dengan `headerOrder`, untuk nama header di `to` (default `1`).
   * @param options.isToLastHeader - Sama dengan `isLastHeader`, untuk nama header di `to` (default `false`).
   */
  move(columnOrRow: number | string, type: typeof Column | typeof Row, to: number | string, options: { sheet?: SheetType, count?: number, toHeaderOrder?: number, isToLastHeader?: boolean } & HeaderPosition = {}) {
    if (notSameWith(type, Column, Row))
      throw Error(localize({ id: `Tipe ${type} tidak valid`, en: `The type ${type} is not valid` }))
    if (type === Row)
      for (const row of [columnOrRow, to])
        if (isString(row))
          throw Error(localize({ id: `Baris ${row} tidak valid`, en: `The row ${row} is not valid` }))

    const { sheet = this.sheet, count = 1, headerRow, headerOrder, isLastHeader, toHeaderOrder, isToLastHeader } = options,
      /** Nama header jadi indeksnya di sheet itu, mulai dari 0; angka memang sudah berupa indeks */
      indexOf = (position: number | string, sheet: string, header: HeaderPosition) => isString(position) ? this.columnNumber(position, sheet, header) - 1 : position,
      requests = this.processSheet(sheet, null).map(sheet => {
        const startIndex = indexOf(columnOrRow, sheet, { headerRow, headerOrder, isLastHeader })
        return {
          moveDimension: {
            source: {
              sheetId: keysOf(this.sheetId)[sheet],
              dimension: type,
              startIndex,
              endIndex: startIndex + count
            },
            destinationIndex: indexOf(to, sheet, { headerRow, headerOrder: toHeaderOrder, isLastHeader: isToLastHeader })
          }
        }
      })

    if (requests.length) {
      this.batchUpdate({ requests, withoutRetry: true })
      this.resetLayoutCache()
    }

    return this
  }

  /**
   * Langsung menyisipkan cell baru pada range dengan shiftDimension Column atau Row.
   * @param range - Range: notasi A1 (`'A1:C5'`), `[baris, kolom, opsi]` (kolom berupa string adalah nama header, opsinya lihat `RangeOptions`), atau array berisi beberapa range.
   * @param type - `Column`: cell lama bergeser ke kanan; `Row`: bergeser ke bawah.
   */
  insertCell(range: RangeType, type: typeof Column | typeof Row): SpreadsheetManipulation {
    if (!type)
      throw Error(localize({ id: 'Tipe belum didefinisikan', en: 'The type is not defined' }))
    else if (notSameWith(type, Column, Row))
      throw Error(localize({ id: `Tipe ${type} tidak valid.`, en: `The type ${type} is not valid.` }))
    const requests = this.processRange(range).map(range => ({
      insertRange: {
        range: this.toGridRange(...(range.split('!') as [string, string])),
        shiftDimension: type
      }
    }))
    log(requests)
    if (!requests.length)
      return this
    this.batchUpdate({ requests, withoutRetry: true })
    this.resetLayoutCache()
    return this
  }

  /**
   * Menerapkan basic filter pada range berdasarkan kolom dan kriteria tertentu.
   * @param ranges - Range: notasi A1 (`'A1:C5'`), `[baris, kolom, opsi]` (kolom berupa string adalah nama header, opsinya lihat `RangeOptions`), atau array berisi beberapa range.
   * @param column - Kolom yang difilter: nomor mulai dari 1 atau nama header, satu atau array.
   * @param criteria - Object `FilterCriteria` Sheets API, dipakai untuk semua kolom itu.
   * @param options.resetFilter - `true`: filter lama di sheet itu dihapus dulu; `false`: tidak (default `true`).
   * @param options.headerRow - Nomor baris header untuk `column` (default `headerRow` di opsi `ranges`, kalau tidak ada baris header sheet itu, kalau tidak ada `1`).
   * @param options.headerOrder - Nama header di `column` berarti kolom ke-n dengan nama itu; `headerOrder` di opsi `ranges` hanya untuk range-nya (default `1`).
   * @param options.isLastHeader - `true`: nama header di `column` berarti kolom terakhir dengan nama itu, `headerOrder` tidak dipakai (default `isLastHeader` di opsi `ranges`, kalau tidak ada `false`).
   */
  filter(ranges: RangeType, column: ColumnType, criteria: SheetsV4.FilterCriteria, options: { resetFilter?: boolean } & HeaderPosition = {}): SpreadsheetManipulation {
    const rangeOptions: { headerRow?: number, isLastHeader?: boolean } = {}
    if (typeof ranges !== 'string') {
      const lastItem = (ranges as SingleRange[]).at(-1),
        lastOfFirst = (ranges as RawRange[]).every(Array.isArray) ? (ranges as RawRange[])[0].at(-1) : null,
        { headerRow = keysOf(this.headerRow)[this.sheet.join(', ')] ?? 1, isLastHeader = false } = (
          isObject(lastItem) ? lastItem : isObject(lastOfFirst) ? lastOfFirst : {}
        ) as RangeOptions
      rangeOptions.headerRow = headerRow
      rangeOptions.isLastHeader = isLastHeader
    }
    const processedRanges = this.processRange(ranges),
      columnObject = this.sheet.mapToObject(sheet => ({
        [keysOf(this.sheetId)[sheet]!]: isTypeOf('string', column) ? this.column(column as string | string[], {
          headerRow: options.headerRow ?? rangeOptions.headerRow,
          headerOrder: options.headerOrder,
          isLastHeader: options.isLastHeader ?? rangeOptions.isLastHeader,
          sheet
        }) : column as number | number[]
      })) as unknown as KObject<number | number[]>
    log('Filter\nRange:', processedRanges)
    const { resetFilter = true } = options,
      gridRanges = processedRanges.map(range => this.toGridRange(...(range.split('!') as [string, string])))

    if (resetFilter)
      this.addRequests(
        gridRanges.map(gridRange => ({
          clearBasicFilter: {
            sheetId: gridRange.sheetId
          }
        }))
      )

    this.addRequests(
      gridRanges.map(gridRange => ({
        setBasicFilter: {
          filter: {
            range: gridRange,
            criteria: (initArray(keysOf(columnObject)[gridRange.sheetId!]) as KArray<number>).mapToObject(column => ({
              [column - 1]: criteria
            })) as unknown as Record<string, SheetsV4.FilterCriteria>
          }
        }
      }))
    )
    return this
  }

  /**
   * Mengunci range/sheet dengan proteksi, mendukung editors, description, unprotectedRange, dan auto-delete proteksi lama.
   * @param options.description - Deskripsi proteksi (default string kosong: tanpa deskripsi).
   * @param options.editors - Email yang boleh mengedit, satu atau array (default email user yang aktif).
   * @param options.deleteOldProtection - `true`: proteksi lama di dalam range itu, atau proteksi seluruh sheet, dihapus dulu; `false`: dibiarkan (default `true`).
   * @param options.range - Range yang dikunci (default `null`: seluruh sheet terpilih).
   * @param options.unprotectedRange - Range yang tetap bisa diedit; hanya dipakai tanpa `range` (default `null`: tidak ada).
   */
  protect(options: { description?: string, editors?: string | string[], deleteOldProtection?: boolean, range?: RangeType, unprotectedRange?: RangeType } = {}): SpreadsheetManipulation {
    const {
      description = '',
      editors = me(),
      deleteOldProtection = true
    } = options
    const addConfig: SheetsV4.ProtectedRange[] = [],
      deleteConfig: KArray<number> = KArray.init([])
    let sheets: SheetsV4.Sheet[] | undefined
    const { range = null, unprotectedRange = null } = options,
      ranges = range ? this.processRange(range) : null,
      unprotectedA1 = unprotectedRange ? this.processRange(unprotectedRange) : null
    if (!this.sheet && !ranges)
      return this
    const gridRanges = parse<GridRange>(
      ranges
        ? ranges.map(range => ({ [range]: this.toGridRange(...(range.split('!') as [string, string])) }))
        : this.sheet.map(sheet => ({ [sheet]: { sheetId: keysOf(this.sheetId)[sheet] } }))
    )
    if (deleteOldProtection) {
      if (!this.deleteProtections)
        this.deleteProtections = this.get({ fields: `sheets(properties(title),protectedRanges(protectedRangeId,range))` }).sheets
      sheets = this.deleteProtections
    }

    /** Nama sheet -> range yang tetap bisa diedit, hanya kalau seluruh sheet dikunci */
    const unprotectedRanges = !ranges && unprotectedA1
      ? parse<GridRange[]>(
        this.sheet.map(sheet => ({
          [sheet]: unprotectedA1.filter(range => range.startsWith(sheet + '!')).map(range => this.toGridRange(sheet, range))
        }))
      )
      : null

    /** @param range - Notasi A1 lengkap dengan sheet-nya, atau nama sheet */
    const protect = (range: string) => {
      const gridRange = gridRanges[range]
      if (deleteOldProtection) {
        const targetSheet = sheets!.length > 1 ? sheets!.find((sheet: SheetsV4.Sheet) => sheet.properties!.title === (range.includes('!') ? range.split('!')[0] : range)) : sheets![0]
        if (targetSheet?.protectedRanges) {
          const targetProt = targetSheet.protectedRanges.filter(prot =>
            range.includes('!')
              ? between(gridRange.startRowIndex!, [prot.range!.startRowIndex!, prot.range!.endRowIndex ?? 1e9], gridRange.endRowIndex ?? 1e9, ['<=<', '<<='])
              && between(gridRange.startColumnIndex!, [prot.range!.startColumnIndex!, prot.range!.endColumnIndex ?? 1e9], gridRange.endColumnIndex ?? 1e9, ['<=<', '<<='])
              : Object.keys(prot.range!).every(key => key === 'sheetId')
          )
          if (targetProt.length)
            deleteConfig.flatPush(...targetProt.map(prot => prot.protectedRangeId!))
        }
      }
      const toInput: SheetsV4.ProtectedRange = {
        range: gridRange
      }
      if (description)
        toInput.description = description
      if (editors)
        toInput.editors = {
          users: lazyWrap(editors)
        }
      if (unprotectedRanges)
        toInput.unprotectedRanges = unprotectedRanges[range]
      addConfig.push(toInput)
      log(localize({ id: 'Mengunci range / sheet', en: 'Locking the range / sheet' }), range)
    }

    (ranges ?? this.sheet).forEach(range => protect(range))

    this.addRequests(
      deleteConfig.map(id => ({
        deleteProtectedRange: {
          protectedRangeId: id
        }
      })),
      addConfig.map((config: SheetsV4.ProtectedRange) => ({
        addProtectedRange: {
          protectedRange: config
        }
      }))
    )
    return this
  }

  /**
   * Membaca proteksi berdasarkan deskripsinya (`Get`), atau mengantrekan perubahannya: menambah (`Add`), mengganti (`Update`), atau menghapus (`Delete`) editor.
   * @param description - Deskripsi yang sama persis; string kosong mencari proteksi tanpa deskripsi.
   * @param action - `Get`, `Add`, `Update`, atau `Delete`. `Delete` tanpa `editors` menghapus proteksinya.
   * @param options.editors - Email editor yang ditambah, dipasang, atau dihapus (default `[]`).
   */
  rangeProtection<Action extends typeof Get | typeof Add | typeof Update | typeof Delete>(description: string, action: Action, options: { editors?: string[] } = {}): ProtectionResult<Action> {
    const { editors = [] } = options,
      baseField = fields().sheets().protectedRange().id().description(),
      getField = () => match<string, ProtectedRangePayload | SheetPropertiesPayload>(action, [
        [action => (action === Delete && !!editors.length) || action === Add, () => baseField.editors()],
        [Get, () => baseField.editors().then().properties().title()],
        [Update, baseField]
      ]),
      prots = this
        .get({ fields: getField() })
        .sheets!
        .flatMap((sheet: SheetsV4.Sheet) => {
          const result: SheetProtection[] = (sheet.protectedRanges ?? []).filter(prot => description ? prot.description === description : !prot.description)
          if (action === Get)
            result.forEach(prot => {
              prot.sheet = sheet.properties!.title
            })
          return result
        }),
      getEditors = (protEditors: string[] | undefined): string[] | undefined => {
        switch (action) {
          case Add:
            return protEditors!.concat(editors)
          case Update:
            return editors
          case Delete:
            return protEditors!.delete(editors)
        }
      },
      getPayload = (prot: SheetProtection): SheetsV4.Request => action === Delete && !editors.length
        ? ({
          deleteProtectedRange: {
            protectedRangeId: prot.protectedRangeId
          }
        })
        : ({
          updateProtectedRange: {
            protectedRange: {
              protectedRangeId: prot.protectedRangeId,
              editors: {
                users: getEditors(prot.editors?.users)
              }
            },
            fields: 'editors'
          }
        })
    return (action === Get
      ? initArray(prots)
      : this.addRequests(prots.map(getPayload))) as ProtectionResult<Action>
  }

  /**
   * Untuk sementara masih langsung run.
   * @param otherSpreadsheetName - Nama lengkap spreadsheet sumber di Drive.
   * @param options.asViewer - `true`: semua orang jadi `reader`; `false`: role sama dengan di spreadsheet sumber (default `false`).
   */
  copyEditorFrom(otherSpreadsheetName: string, options: { asViewer?: boolean } = {}) {
    const { asViewer = false } = options
    syncRoles(getFileIdByName(otherSpreadsheetName), this.spreadsheetId, asViewer)
  }

  /**
   * Mengosongkan nilai pada range menggunakan batchClear via addEmptyValueRequests.
   * @param ranges - Range: notasi A1 (`'A1:C5'`), `[baris, kolom, opsi]` (kolom berupa string adalah nama header, opsinya lihat `RangeOptions`), atau array berisi beberapa range.
   * @param options.sheet - Sheet yang dipakai: satu nama atau array nama (default sheet terpilih).
   * @param options.except - Nama sheet yang dilewati (default `null`: tidak ada).
   * @param options.includeInvalid - `true`: range yang headernya tidak ada tetap disertakan sebagai `<sheet>!#SKIP#`; `false`: range itu dibuang (default `false`).
   * @param options.withoutSheet - `true`: range tanpa nama sheet; `false`: diawali nama sheet (default `false`).
   */
  empty(ranges: RangeType, options: ProcessRangeOptions = {}): SpreadsheetManipulation {
    return this.addEmptyValueRequests(this.processRange(ranges, options))
  }

  /**
   * Menulis satu nilai ke satu atau banyak range, mendukung function callback untuk dynamic values, dan mendukung multi-range dengan distribusi values otomatis.
   * Range terbuka diisi sampai baris terakhir (`A2:C`) atau kolom terakhir (`A2:4`) yang ada isinya di sheet itu.
   * @param ranges - Range: notasi A1 (`'A1:C5'`), `[baris, kolom, opsi]` (kolom berupa string adalah nama header, opsinya lihat `RangeOptions`), atau array berisi beberapa range.
   * @param values - Satu value untuk semua cell, array untuk satu baris (atau satu item per range, sama untuk setiap sheet), array 2D, atau function `(sheet, hurufKolom, baris)` yang mengembalikan salah satunya.
   * @param options.sheet - Sheet yang dipakai: satu nama atau array nama (default sheet terpilih).
   * @param options.except - Nama sheet yang dilewati (default `null`: tidak ada).
   * @param options.includeInvalid - `true`: range yang headernya tidak ada tetap disertakan sebagai `<sheet>!#SKIP#`; `false`: range itu dibuang (default `false`).
   * @param options.withoutSheet - `true`: range tanpa nama sheet; `false`: diawali nama sheet (default `false`).
   * @param options.isRaw - Diterima, tapi belum berefek: pakai `inputAsRaw()` (default `false`).
   */
  setValues(ranges: RangeType, values: ValuesInput, options: ProcessRangeOptions & { isRaw?: boolean } = {}): SpreadsheetManipulation {
    const isValuesArray: boolean = Array.isArray(values),
      isValues2d: boolean = isValuesArray && (values as CellInput[]).every(Array.isArray),
      isRangesAnArray = this.isRangesAnArray(ranges),
      { isRaw = false, ...rest } = options
    if (isRangesAnArray && isTypeOf('string', ...ranges as SingleRange[]) && isValues2d && (ranges as SingleRange[]).length !== (values as CellInput[]).length)
      throw Error(localize({ id: 'Jumlah value dan range yang dimasukkan sebagai parameter tidak sama.', en: 'The number of values and ranges given as parameters is not the same.' }))
    /** Satu cell, satu baris, array 2D, atau daftar array 2D, dengan setiap `DSFormula` sudah di-build */
    const payloadParse = <Input extends ValuesInput>(value: Input): Input => {
      switch (true) {
        case value instanceof DSFormula:
          return value.build() as Input
        case Array.isArray(value):
          return (value as CellInput[]).map(payloadParse) as Input
        default:
          return value
      }
    }
    const parsed = typeof values === 'function' ? null : payloadParse(values),
      { sheet = this.sheet, except = null, includeInvalid = false, withoutSheet = false } = rest,
      // Range yang headernya tidak ada baru dibuang setelah dipasangkan, supaya value range lain tidak bergeser
      processedRanges = this.processRange(ranges, { ...rest, includeInvalid: true }),
      /** Jumlah range di setiap sheet: urutan value-nya diulang dari awal untuk setiap sheet */
      rangesPerSheet = withoutSheet ? processedRanges.length : processedRanges.length / this.processSheet(sheet, except).length
    this.addValueRequests(
      processedRanges.map((range, no) => ({ range, no: no % rangesPerSheet })).filter(({ range }) => includeInvalid || !range.endsWith('#SKIP#')).map(({ range, no }) => {
        const kRange = editRange(range),
          sheet = () => SpreadsheetApp.openById(this.spreadsheetId).getSheetByName(kRange.sheet)!
        let rowCount = kRange.rowCount(),
          columnCount = kRange.columnCount()
        if (rowCount === Infinity)
          rowCount = max(sheet().getLastRow() - (kRange.row() || 1) + 1, 1)
        else if (columnCount === Infinity)
          columnCount = max(sheet().getLastColumn() - (kRange.column() || 1) + 1, 1)
        if (typeof values === 'function') {
          const calculatedValues = (values as ValuesCallback)(range.split('!')[0], kRange.column({ isLetter: true }), kRange.row()),
            isCalculated2d: boolean = Array.isArray(calculatedValues) && (calculatedValues as CellInput[]).every(Array.isArray)
          return {
            range,
            values: isCalculated2d
              ? calculatedValues as CellInput[][]
              : repeat(Array.isArray(calculatedValues) ? calculatedValues as CellInput[] : repeat(calculatedValues as CellInput, columnCount), rowCount)
          }
        }
        const items = parsed as Array<CellInput | CellInput[] | CellInput[][]>
        return {
          range,
          values: ((isValues2d && isRangesAnArray)
            ? (items[no] as CellInput[])?.every(Array.isArray)
              ? items[no]
              : repeat(items[no], rowCount)
            : isValues2d
              ? items
              : repeat(isValuesArray ? (isRangesAnArray ? wrap(items[no]) : items) : repeat(parsed as CellInput, columnCount), rowCount)) as CellInput[][]
        }
      })
    )
    return this
  }

  /**
   * Menulis baris baru tepat di bawah baris terakhir tabel yang ada di sebuah range. Langsung ditulis ke sheet saat dipanggil, jadi tidak perlu `run()` (beda dengan `setValues()`, yang baru ditulis saat `run()`).
   * @param range - Range tabelnya: notasi A1 atau `[baris, kolom, opsi]`. Kalau ada beberapa sheet, hanya yang pertama.
   * @param values - Array 2D berisi baris yang ditambahkan.
   * @param options.sheet - Sheet yang dipakai: satu nama atau array nama (default sheet terpilih).
   * @param options.except - Nama sheet yang dilewati (default `null`: tidak ada).
   * @param options.includeInvalid - `true`: range yang headernya tidak ada tetap disertakan sebagai `<sheet>!#SKIP#`; `false`: range itu dibuang (default `false`).
   * @param options.withoutSheet - `true`: range tanpa nama sheet; `false`: diawali nama sheet (default `false`).
   * @param options.isRaw - `true`: value disimpan apa adanya; `false`: diproses seperti diketik user (default `false`).
   * @param options.overwrite - `true`: menimpa cell setelah tabel; `false`: menyisipkan baris baru (default `false`).
   */
  append(range: SingleRange, values: CellInput[][], options: ProcessRangeOptions & { isRaw?: boolean, overwrite?: boolean } = {}): SpreadsheetManipulation | void {
    const { isRaw = false, overwrite = false, ...restOptions } = options,
      [target] = this.processRange(range, restOptions)
    if (!target)
      return
    spreadsheet.Values.append({ values }, this.spreadsheetId, target, {
      valueInputOption: isRaw ? Raw : UserEntered,
      insertDataOption: overwrite ? Overwrite : InsertRows
    })
  }

  /**
   * Menandai flag untuk auto-grant IMPORTRANGE permission pada saat run dieksekusi.
   * @param range - Range berisi ID spreadsheet sumber (default `null`: dicari dari semua formula `IMPORTRANGE`).
   */
  grant(range: RangeType | null = null): SpreadsheetManipulation {
    this.customRequests.grant = range ? this.processRange(range) : null
    return this
  }

  /**
   * Mengubah valueInputOption menjadi Raw agar input tidak di-parse oleh Sheets.
   */
  inputAsRaw(): SpreadsheetManipulation {
    this.vio = Raw
    return this
  }

  /**
   * Mengeksekusi seluruh queued requests (clear, values update, batchUpdate) secara berurutan dan mengembalikan responses.
   * @param params - Argumen tambahan yang diteruskan ke `afterRun`.
   */
  run(...params: unknown[]): SheetsV4.Response[] {
    this.deleteInvalidRequest()
    const total = this.requests.length + this.valueRequests.length + this.emptyValueRequests.length
    while (this.emptyValueRequests.length) {
      log(localize({ id: 'Mengeksekusi', en: 'Executing' }), Math.min(this.batch, this.emptyValueRequests.length), 'values clear')
      spreadsheet.Values.batchClear({ ranges: this.emptyValueRequests.splice(0, this.batch) }, this.spreadsheetId)
    }
    if (this.updateValueFirst) {
      this.processEdit()
      this.processRequest(...params)
    } else {
      this.processRequest(...params)
      this.processEdit()
    }
    // Dibaca ulang oleh protect(): proteksi di spreadsheet bisa sudah berubah
    delete this.deleteProtections
    if (total)
      log(localize({ id: 'Berhasil mengeksekusi', en: 'Executed' }), total, localize({ id: 'request pada spreadsheet', en: 'request(s) on the spreadsheet' }), this.spreadsheet)
    else
      log(localize({ id: 'Request kosong, tidak ada yang perlu dieksekusi', en: 'No request, nothing to execute' }))
    const customRequestKeys = Object.keys(this.customRequests)
    if (customRequestKeys.length) {
      customRequestKeys.forEach(key => {
        switch (key) {
          case 'grant':
            const token = ScriptApp.getOAuthToken(),
              sources = new Set<string>(),
              ranges = this.customRequests.grant

            if (ranges)
              this
                .values<string>(ranges, { sheet: ranges.map(range => range.split('!')[0]).unique() } as {})
                .forEach(value => sources.add(value))
            else
              SpreadsheetApp
                .openById(this.spreadsheetId)
                .createTextFinder('IMPORTRANGE')
                .matchFormulaText(true)
                .findAll()
                .forEach(range => {
                  const formula = range.getFormula()
                  if (formula) {
                    for (const match of formula.matchAll(Regex.Importrange.SpreadsheetId)) {
                      const raw = match[2]
                      let id = raw
                      if (raw?.includes('/')) {
                        const parts = raw.split('/d/')
                        if (parts.length > 1)
                          id = parts[1].split('/')[0]
                        else
                          continue
                      }
                      if (id?.length > 10)
                        sources.add(id)
                    }
                  }
                })

            if (sources.size === 0) {
              log(localize({ id: 'Tidak ditemukan IMPORTRANGE dalam file ini.', en: 'No IMPORTRANGE found in this file.' }))
              return
            }

            // Siapkan request secara paralel
            const sourceIds = Array.from(sources)
            const requests = sourceIds.map(id => ({
              url: `https://docs.google.com/spreadsheets/d/${this.spreadsheetId || activeSpreadsheetId()}/externaldata/addimportrangepermissions?donorDocId=${id}`,
              method: 'post' as const,
              headers: { Authorization: `Bearer ${token}` },
              muteHttpExceptions: true
            }))
            // Eksekusi HTTP request secara massal
            const responses = UrlFetchApp.fetchAll(requests)
            let success = 0, fail = 0

            responses.forEach((res, no) => {
              const code = res.getResponseCode()
              if (code === 200) {
                success++
                log('✅ donorDocId:', sourceIds[no])
              } else {
                fail++
                log('❌ donorDocId:', sourceIds[no], '\n  Response Code:', code, '\n  Detail: ', res.getContentText())
              }
            })
            log(localize({ id: `grantAllImportrange selesai — Berhasil: ${success}, Gagal: ${fail}, Total: ${responses.length}`, en: `grantAllImportrange done — Succeeded: ${success}, Failed: ${fail}, Total: ${responses.length}` }))
            delete this.customRequests.grant
            break
        }
      })
    }
    return this.responses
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
  addRequests(...array: Array<SheetsV4.Request | SheetsV4.Request[]>): SpreadsheetManipulation {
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
  addValueRequests(...array: Array<ValueUpdate | ValueUpdate[]>): SpreadsheetManipulation {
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
  addEmptyValueRequests(...array: Array<string | string[]>): SpreadsheetManipulation {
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
   * Mengubah input sheet jadi `KArray` nama sheet yang benar-benar ada.
   * @param sheet - Satu nama (beberapa nama dipisah `, `) atau array nama.
   * @param except - Nama sheet yang dikeluarkan; `null`: tidak ada.
   * @internal
   */
  processSheet(sheet: SheetType, except: SheetType | null): KArray<string> {
    const sheets = this.existingSheets((initArray(
      typeof sheet === 'string'
        ? sheet.split(', ')
        : sheet
    ) as KArray<SingleSheetType>).map(sheet => sheet.toString()))
    if (!except)
      return sheets
    const excluded = (isString(except) ? initArray(except.split(', ')) : lazyWrap(except)) as SingleSheetType[]
    return sheets.filter(sheet => !excluded.includes(sheet))
  }

  /**
   * Mengonversi RawRange input (array/string/object) menjadi array A1N string lengkap dengan sheet prefix.
   * @param range - Range: notasi A1 (`'A1:C5'`), `[baris, kolom, opsi]` (kolom berupa string adalah nama header, opsinya lihat `RangeOptions`), atau array berisi beberapa range. Object `GridRange` disalin untuk setiap sheet.
   * @param options.sheet - Sheet yang dipakai: satu nama atau array nama (default sheet terpilih).
   * @param options.except - Nama sheet yang dilewati (default `null`: tidak ada).
   * @param options.includeInvalid - `true`: range yang headernya tidak ada tetap disertakan sebagai `<sheet>!#SKIP#`; `false`: range itu dibuang (default `false`).
   * @param options.withoutSheet - `true`: range tanpa nama sheet; `false`: diawali nama sheet (default `false`).
   * @internal
   */
  processRange<Input extends RangeType | GridRange | GridRange[]>(range: Input, options: ProcessRangeOptions = {}): ProcessedRange<Input> {
    let processedRange = initArray(range as SingleRange[]) as KArray<SingleRange | GridRange> | RawRange,
      {
        except = null,
        includeInvalid = false,
        sheet = this.sheet,
        withoutSheet = false
      } = options
    const processedSheet = this.processSheet(sheet, except)

    /**
     * TODO: Membuat dinamisasi output berdasarkan tipe input range
     */
    const processString = (range: SingleRange) => {
    }

    if (isTypeOf('string', processedRange)) {
      let stringProcessedRange = processedRange as KArray<string>
      if (withoutSheet) return stringProcessedRange as ProcessedRange<Input>
      /**
       * TODO: Bug di dalam percabangan ranges.map
       */
      //      stringProcessedRange = stringProcessedRange.map(range => {
      // if (isString(range) && /[^A-Z:!\d]/.test(range as string)) {
      //   const namedRange: GridRange = this.namedRanges()?.find(namedRange => namedRange.name === range)?.range as GridRange
      //   range = namedRange ? toA1Notation(this.sheetId.keyOf(namedRange.sheetId), namedRange) : '#SKIP#'
      // }
      //        return range
      //      })
      return processedSheet.flatMap(sheet =>
        stringProcessedRange.map(range =>
          range?.includes('!')
            ? range.split('!')[0] === sheet
              ? range
              : range.split('!').map((value, no) => no === 0 ? sheet : value).join('!')
            : `${sheet}!${range}`
        )
      ) as ProcessedRange<Input>
    } else if (isObject(...processedRange)) {
      const gridRangeProcessedRange = processedRange as KArray<GridRange>
      return processedSheet.flatMap(sheet =>
        gridRangeProcessedRange.map(range => ({ ...range, sheetId: keysOf(this.sheetId)[sheet] }))
      ) as ProcessedRange<Input>
    }

    let wrappedProcessedRange = (!Array.isArray(processedRange[0])
      ? wrap(processedRange)
      : processedRange) as KArray<RawRange>
    if (wrappedProcessedRange.some(range => {
      const { endRow, endColumn } = (isObject(range.at(-1)) ? range.at(-1) : {}) as RangeOptions
      return [...range.slice(0, isObject(range.at(-1)) ? -1 : undefined), endRow, endColumn].flat().includes(0)
    }))
      throw Error(localize({ id: 'Tidak valid. Baris dan kolom dimulai dari 1. Untuk sampai baris / kolom terakhir, pakai untilLastRow / untilLastColumn.', en: 'Not valid. Rows and columns start at 1. Use untilLastRow / untilLastColumn to reach the last row / column.' }))
    let rawRangesWithSheet = processedSheet.flatMap(sheet =>
      wrappedProcessedRange.map(range => {
        return typeof range?.[0] === 'number'
          ? [sheet, ...range]
          : range[0] !== sheet
            ? [sheet, ...range.slice(1)]
            : range
      })
    ) as KArray<RawRangeWithSheet>

    let
      headers: KObject<KArray<string>>
    if (rawRangesWithSheet.some(range => {
      const endColumn = (range.at(-1) as RangeOptions | undefined)?.endColumn
      return isTypeOf('string', range[2], endColumn, { logic: Or })
    })) {
      const cacheKey = `headers_${this.spreadsheetId}_${processedSheet}_mix_${this.headerRow.filter(key => processedSheet.includes(key)).mapToArray((sheet, headerRow) => `${sheet}:${headerRow}`).join(',') || rawRangesWithSheet[0][3]?.headerRow || 1}` as const
      if (!this.cache[cacheKey]) {
        const headerRows = processedSheet.mapToObject(sheet => ({ [sheet]: keysOf(this.headerRow)[sheet] ?? rawRangesWithSheet.find(range => range[0] === sheet)?.[3]?.headerRow ?? 1 })) as unknown as KObject<number>,
          [startRow, endRow] = headerRows.values().minMax()
        const headersBySheet = this.values<string, { isAll: boolean, assignKeyWith: typeof Sheet } & ValuesOption>([`${startRow}:${endRow}`], {
          fillEmpty: false,
          isAll: startRow !== endRow,
          stack: Vertical,
          sheet,
          assignKeyWith: Sheet
        })
        this.cache[cacheKey] = startRow !== endRow
          ? (headersBySheet as KObject<KArray<string[]>>).map((sheet, datas) => [sheet, initArray(datas[keysOf(headerRows)[sheet]! - startRow]) as KArray<string>])
          : headersBySheet as KObject<KArray<string>>
        if (this.withLog)
          log(this.cache[cacheKey])
      }
      headers = this.cache[cacheKey]
      if (this.withLog)
        log(headers)
    }

    let results = rawRangesWithSheet
      .flatMap(range => {
        if (this.withLog)
          log(range)
        const options = range.at(-1) as RangeOptions,
          sheet = range[0] as string,
          startRow = range[1] as number,
          startColumn = range[2] as ColumnType,
          sheetHeaders = headers && keysOf(headers)[sheet]
        let {
          endColumn = null,
          endRow = null,
          untilLastRow = false,
          untilLastColumn = false,
          isLastHeader = false,
          rowCount = null,
          columnCount = null,
          headerOrder = 1
        } = (isObject(options) ? options : {})
        const usedEndColumn = endColumn as string | string[]
        if (isAllArray(startColumn, endColumn) && (startColumn as SingleColumnType[])?.length < usedEndColumn?.length)
          throw Error(localize({ id: `Tidak valid. Jumlah endColumns lebih banyak dari startColumns.`, en: `Not valid. There are more endColumns than startColumns.` }))
        if (untilLastRow && untilLastColumn)
          throw Error(localize({ id: 'Range terbuka hanya bisa salah satu: untilLastRow (sampai baris terakhir) / untilLastColumn (sampai kolom terakhir)', en: 'Open range can only set for one of: untilLastRow / untilLastColumn' }))
        const wrappedStartColumn = lazyWrap(startColumn) as Array<SingleColumnType>,
          wrappedEndColumn = lazyWrap(endColumn) as Array<SingleColumnType>,
          process = (column: SingleColumnType, no: number) => {
            if (column instanceof String)
              column = column.toString()
            const startColumnNum = typeof column === 'string'
              ? (isLastHeader
                ? sheetHeaders?.lastIndexOf(column)
                : sheetHeaders?.findIndexInOrder(header => header === column, headerOrder))! + 1
              : column
            if (!startColumnNum) {
              log('DEBUG: sheet:', sheet, 'column=', column, 'headers=', sheetHeaders, 'startColumnNum=', startColumnNum)
              log('Sheet', sheet, localize({ id: 'tidak memiliki kolom', en: 'has no column' }), column, localize({ id: '. Range dilewati', en: '. The range is skipped' }))
              return `${sheet}!#SKIP#`
            }
            let startColumn = getColumnLetter(startColumnNum),
              result = `${sheet}!${startColumn}${startRow}`
            let endColumnLocal = wrappedEndColumn[no]
            if (endColumnLocal != null) {
              if (endColumnLocal instanceof String)
                endColumnLocal = endColumnLocal.toString()
              const endColumnNum = typeof endColumnLocal === 'string'
                ? (isLastHeader
                  ? sheetHeaders?.lastIndexOf(endColumnLocal)
                  : sheetHeaders?.findIndexInOrder(header => header === endColumnLocal, headerOrder))! + 1
                : endColumnLocal
              if (!endColumnNum) {
                log('Sheet', sheet, localize({ id: 'tidak memiliki kolom', en: 'has no column' }), endColumnLocal, localize({ id: '. Range dilewati', en: '. The range is skipped' }))
                return `${sheet}!#SKIP#`
              }
              endColumnLocal = getColumnLetter(endColumnNum)
            } else if (columnCount)
              endColumnLocal = getColumnLetter(startColumnNum + columnCount - 1)
            if (untilLastColumn || untilLastRow || endColumnLocal || endRow || rowCount)
              result += `:${!untilLastColumn ? endColumnLocal || startColumn : ''}${!untilLastRow ? rowCount ? (startRow + rowCount - 1) : endRow ?? startRow : ''}`
            if (this.withLog)
              log(result)
            return result
          }
        return wrappedStartColumn.map(process)
      }) as KArray<string>

    if (!includeInvalid)
      results.change(range => !range.endsWith('#SKIP#'))

    return (withoutSheet ? results.map(range => range.split('!')[1]).unique() : results) as ProcessedRange<Input>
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
   * Mengonversi sheet name + range menjadi objek GridRange menggunakan editRange().toGrid().
   * @param sheet - Nama atau ID sheet.
   * @param range - Range: notasi A1 (`'A1:C5'`), `[baris, kolom, opsi]` (kolom berupa string adalah nama header, opsinya lihat `RangeOptions`), atau array berisi beberapa range. Hanya range pertama yang dipakai.
   */
  toGridRange(sheet: SingleSheetType, range: RangeType): GridRange {
    let sheetName = (isString(sheet) ? sheet : this.sheetId.keyOf(sheet)) as KString,
      sheetId = (isString(sheet) ? keysOf(this.sheetId)[sheet.toString()] : sheet) as number
    if (!isString(range))
      range = this.processRange(range as RangeType, { sheet: sheetName })[0]
    return editRange(range).toGrid(sheetId)
  }

  // toDimensionRange(sheet, column, type,)

  /**
   * Menyimpan nomor header row untuk sheet pertama yang terseleksi ke cache.
   * @param headerRow - Nomor baris header, mulai dari 1.
   */
  setHeaderRow(headerRow: number): SpreadsheetManipulation {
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

/**
 * Membuat instans class SpreadsheetManipulation
 * @param spreadsheetIdOrTitle - ID spreadsheet, atau nama lengkap filenya di Drive kalau mengandung spasi (default `null`: spreadsheet yang aktif).
 * @param sheet - Sheet yang dipilih, sama seperti di `selectSheet()` (default `null`: belum ada sheet yang dipilih).
 * @param options.requests - Request Sheets API yang sudah ada di antrean `run()` (default `null`: antrean kosong).
 * @param options.valueRequests - Update value `{ range, values }` yang sudah ada di antrean `run()` (default `null`: antrean kosong).
 * @param options.customRequests - Pekerjaan tambahan untuk `run()`; hanya key `grant` yang dikenal, lihat `grant()` (default `null`: tidak ada).
 * @param options.except - Nama sheet yang dikeluarkan dari pilihan (default `null`: tidak ada).
 * @param options.batch - Jumlah maksimum request, update value, atau range yang dikosongkan dalam satu panggilan API (default `1000`).
 * @param options.withoutRetry - `true`: `batchUpdate()` hanya mencoba sekali; `false`: sampai 3 kali (default `false`).
 * @param options.afterRun - Function yang dipanggil `run()` setiap selesai satu batch request, dengan jumlah request yang tersisa lalu argumen `run()` (default `null`: tidak ada).
 * @param options.withLog - `true`: mencetak detail proses ke log; `false`: hanya log utama (default `true`).
 * @param options.headerRow - Baris header setiap sheet, `{ namaSheet: nomorBaris }`; sheet yang tidak ada di dalamnya memakai baris `1` (default kosong).
 */
export function createRequest(spreadsheetIdOrTitle: string | null = null, sheet: SheetType | null = null, options: SpreadsheetManipulationOptions = {}): SpreadsheetManipulation {
  return new SpreadsheetManipulation(spreadsheetIdOrTitle, sheet, options)
}

/** Fungsi bantu */

/**
 * Mengecek apakah sebuah `GridRange` mencakup seluruh sheet (tidak punya batas baris maupun kolom).
 * @param gridRange - Object `GridRange` yang dicek.
 */
export function isSheetProtection(gridRange: SheetsV4.GridRange) {
  const keys = ['startRowIndex', 'startColumnIndex', 'endRowIndex', 'endColumnIndex']
  return keys.every(key => !(key in gridRange))
}

export const spreadsheet = Sheets!.Spreadsheets! as unknown as SpreadsheetsService
