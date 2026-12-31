import type { SheetsV4 } from '@jund-fauz/google-apps-script-types'
import {
  containOneOf, initArray, initDate, initObject, isAllArray, isDate, isEmpty, isObject, isString, isTypeOf,
  iterate, KArray, KObject, lazyWrap, localize, log, match, max, Monthly, Or, repeat, shortMonths, sum, trim, unique, wrap
} from '@jund-fauz/j-kompact'
import { addToGlobalCache, getGlobalCache } from '../../../Etc/Cache.ts'
import { getColumnLetter } from '../../Range/Column.ts'
import { buildPayload, fields } from '../Get Fields/Functions.ts'
import { editRange } from '../../Range/Range.ts'
import type { GridRange } from '../../Range/types/Range.ts'
import type {
  CellReader, CellValue, ColumnOptions, ColumnResult, ColumnType, FindOptions, GetOptions, GetRequest,
  HeaderOptions, HeaderPosition, MaxResult, ProcessedRange, ProcessRangeOptions, RangeOptions, RangeType,
  RawRange, RawRangeWithSheet, SelectedColumn, SelectedItem, SelectedItems, SheetType, SingleColumnType,
  SingleRange, SingleSheetType, SpreadsheetManipulationOptions, ValueOptions, ValuesOption, ValuesResult
} from './types/RequestBuilder.ts'
import { me } from '../../Session/Session.ts'
import { keysOf, retryValue } from '../../../AppScript/Internal.ts'
import { initString, type KString } from '../../../Etc/JS-String.ts'
import {
  Active, All, AsFormatted, Background, CacheType, Column, Daily, DailyHelper, Header, Horizontal, NotEmpty,
  Range, RangeAndSheet, Row, Sheet, Vertical
} from '../../../Etc/Z Type.ts'
import { BaseTypedPayload } from '../Get Fields/BasePayload.ts'
import { RequestBase, spreadsheet } from './RequestBase.ts'

/**
 * Lapisan baca `SpreadsheetManipulation`: pilihan sheet, pembacaan data, dan pengolahan range.
 */
export class RequestRead extends RequestBase {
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
    super(spreadsheetIdOrTitle, options)
    this.selectSheet(sheet ?? 'INITIALIZATION', options.except ?? null)
  }

  /**
   * Memilih sheet target berdasarkan nama/preset (Daily/Monthly/Active/All) dan meng-cache sheetId mapping.
   * @param sheet - `Daily`, `DailyHelper`, `Monthly`, `Active`, `All`, atau satu atau beberapa nama sheet. Nama yang tidak ada dilewati.
   * @param except - Nama sheet yang dikeluarkan dari pilihan (default `null`: tidak ada).
   */
  selectSheet(sheet: SheetType, except: SheetType | null = null): this {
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
}
