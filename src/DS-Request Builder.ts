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
  HorizontalAlignment,
  ManipulationCache,
  MaxResult, ProcessedRange,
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
    this.spreadsheetId = this.spreadsheet.includes(' ') ? getFileIdByName(this.spreadsheet) as string : this.spreadsheet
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
        this.sheet = initArray(iterate(i => `H${i}`, { until: 31 }) as string[])
        break
      case Daily:
        this.sheet = initArray(iterate(i => `${i}`, { until: 31 }) as string[])
        break
      case Monthly:
        this.sheet = shortMonths as KArray<string>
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
   * @param isFresh - `true` kalau daftar sheet baru saja dibaca, jadi tidak perlu dibaca ulang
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
   * @internal
   */
  columnNumber(column: SingleColumnType, sheet: string): number {
    return isString(column) ? this.column(column.toString(), { sheet }) : column as number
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
    // MailApp.sendEmail({ to: 'bintangmasuli@gmail.com', subject: 'debugging ru lm', htmlBody: ranges.join('<br>') })
    if (notFiltered || assignKeyWith === Header) {
      sampleRange = a1Ranges[0]
      sheet = sampleRange.split('!')[0]
    }
    if (filterViewName || assignKeyWith === Header)
      columns = a1Ranges.map(range => editRange(range).column({ withLastColumn: true }) as number[])
    /** The rows of each range */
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
    /** The blocks of the ranges (with `assignKeyWith`, except `Header`), else rows with `isAll`, else cells */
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
    /** The `[first, last]` row numbers of each group of visible rows, with `notFiltered` and `withRows` */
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
              { hiddenValues, visibleBackgroundColor } = keysOf(specsMap)[columnIndex]!
            // noinspection JSDeprecatedSymbols
            if (
              containOneOf(String(rowData[realIndex] || ''), hiddenValues)
              || (visibleBackgroundColor && !sameWith(metadatas?.[columnIndex]?.[row]?.values![0]?.effectiveFormat?.backgroundColor, visibleBackgroundColor, { withLog: this.withLog }))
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
   * Menduplikasi sheet pertama yang terseleksi ke sheet baru dengan nama baru.
   */
  duplicateSheet(newName: string): SpreadsheetManipulation {
    if (!this.sheet.length)
      return this
    const { sheetId } = spreadsheet.Sheets.copyTo({ destinationSpreadsheetId: this.spreadsheetId }, this.spreadsheetId, keysOf(this.sheetId)[this.sheet[0]]!),
      cache = getGlobalCache()[CacheType.SheetIds][this.spreadsheetId]
    if (cache)
      cache[newName] = sheetId
    this.sheet = initArray(newName).castToString()
    this.sheetId.set(newName, sheetId)
    return this.renameSheet(newName)
  }

  /**
   * Mengganti nama sheet yang terseleksi via updateSheetProperties request.
   */
  renameSheet(newName: string): SpreadsheetManipulation {
    if (!this.sheet.length)
      return this
    this.batchUpdate({
      requests: [{
        updateSheetProperties: {
          properties: {
            sheetId: keysOf(this.sheetId)[this.sheet[0]],
            title: newName.toString()
          },
          fields: 'title'
        }
      }]
    })
    resetCache()
    return this
  }

  /**
   * Memindahkan fokus cursor aktif ke range A1N target pada sheet aktif.
   * @param to A1Notation
   */
  moveFocus(to: RangeType): SpreadsheetManipulation {
    this.selectedSheet().setActiveRange(
      this.selectedSheet().getRange(this.processRange(to, { sheet: this.selectedSheet().getName() })[0])
    )
    return this
  }

  /**
   * Mencari baris/kolom yang mengandung searchValues menggunakan createTextFinder pada range tertentu.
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
        optionsForRange.endColumn = 0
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

  updateDate(date: KDate): SpreadsheetManipulation {
    return this
      .setValues([1, 0], date.year)
      .setValues([2, 0], date.month)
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
   * @param type MergeType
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
   * Menambahkan request mergeCells pada range yang diproses ke seluruh sheet target.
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

  addConditionalFormatting(range: RangeType, type: typeof BooleanRule | typeof GradientRule, rule: SheetsV4.BooleanRule | SheetsV4.GradientRule) {
    return this.addRequests(
      this.processRange(range).map(range => ({
        addConditionalFormatRule: {
          rule: {
            // The API takes one GridRange in place of the list
            ranges: this.toGridRange(range.split('!')[0], range) as GridRange[],
            [type]: rule
          }
        }
      }))
    )
  }

  /**
   * Mengubah lebar pixel kolom tertentu via updateDimensionProperties request. Kolom berupa string adalah nama header.
   */
  resize(columns: ColumnType, sizeInPixel: number): SpreadsheetManipulation {
    const toProcessedColumns = (initArray(columns) as KArray<SingleColumnType>).unique()

    return this.addRequests(
      this.sheet.flatMap((sheet: string) => toProcessedColumns.map(nameOrNumber => {
        const column = this.columnNumber(nameOrNumber, sheet)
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
      // @ts-expect-error: falls through to default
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
   */
  toggleView(type: typeof Sheet | typeof Row | typeof Column, view: boolean, options: { columnOrRow?: number | string, count?: number, except?: SheetType } = {}): SpreadsheetManipulation {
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
        const startIndex = (type === Column ? this.columnNumber(columnOrRow as SingleColumnType, sheet) : columnOrRow as number) - 1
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
   */
  insertAfter(columnOrRow: number | string, type: typeof Column | typeof Row, options: { count?: number, inherit?: boolean } = {}): SpreadsheetManipulation {
    if (notSameWith(type, Column, Row))
      throw Error(localize({ id: `Tipe ${type} tidak valid`, en: `The type ${type} is not valid` }))
    if (isString(columnOrRow) && type === Row)
      throw Error(localize({ id: `Baris ${columnOrRow} tidak valid`, en: `The row ${columnOrRow} is not valid` }))

    const { count = 1, inherit = true } = options,
      add = (sheet: string) => {
        const startIndex = this.columnNumber(columnOrRow, sheet)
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
   */
  move(columnOrRow: number | string, type: typeof Column | typeof Row, to: number | string, options: { sheet?: SheetType, count?: number } = {}) {
    if (notSameWith(type, Column, Row))
      throw Error(localize({ id: `Tipe ${type} tidak valid`, en: `The type ${type} is not valid` }))
    if (type === Row)
      for (const row of [columnOrRow, to])
        if (isString(row))
          throw Error(localize({ id: `Baris ${row} tidak valid`, en: `The row ${row} is not valid` }))

    const { sheet = this.sheet, count = 1 } = options,
      /** A header name becomes its zero-based index in the sheet; a number already is one */
      indexOf = (position: number | string, sheet: string) => isString(position) ? this.columnNumber(position, sheet) - 1 : position,
      requests = this.processSheet(sheet, null).map(sheet => {
        const startIndex = indexOf(columnOrRow, sheet)
        return {
          moveDimension: {
            source: {
              sheetId: keysOf(this.sheetId)[sheet],
              dimension: type,
              startIndex,
              endIndex: startIndex + count
            },
            destinationIndex: indexOf(to, sheet)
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
   */
  filter(ranges: RangeType, column: ColumnType, criteria: SheetsV4.FilterCriteria, options: { resetFilter?: boolean } = {}): SpreadsheetManipulation {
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
          ...rangeOptions,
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

    /** Sheet name -> its unprotected ranges, only when whole sheets are protected */
    const unprotectedRanges = !ranges && unprotectedA1
      ? parse<GridRange[]>(
        this.sheet.map(sheet => ({
          [sheet]: unprotectedA1.filter(range => range.startsWith(sheet + '!')).map(range => this.toGridRange(sheet, range))
        }))
      )
      : null

    /** @param range - An A1 notation with its sheet, or a sheet name */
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
          const result: SheetProtection[] = sheet.protectedRanges!.filter(prot => description ? prot.description === description : !prot.description)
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
   */
  copyEditorFrom(otherSpreadsheetName: string, options: { asViewer?: boolean } = {}) {
    const { asViewer = false } = options
    syncRoles(getFileIdByName(otherSpreadsheetName) as string, this.spreadsheetId, asViewer)
  }

  /**
   * Mengosongkan nilai pada range menggunakan batchClear via addEmptyValueRequests.
   */
  empty(ranges: RangeType, options: ProcessRangeOptions = {}): SpreadsheetManipulation {
    return this.addEmptyValueRequests(this.processRange(ranges, options))
  }

  /**
   * Menulis satu nilai ke satu atau banyak range, mendukung function callback untuk dynamic values, dan mendukung multi-range dengan distribusi values otomatis.
   * Range terbuka diisi sampai baris terakhir (`A2:C`) atau kolom terakhir (`A2:4`) yang ada isinya di sheet itu.
   */
  setValues(ranges: RangeType, values: ValuesInput, options: ProcessRangeOptions & { isRaw?: boolean } = {}): SpreadsheetManipulation {
    const isValuesArray: boolean = Array.isArray(values),
      isValues2d: boolean = isValuesArray && (values as CellInput[]).every(Array.isArray),
      isRangesAnArray = this.isRangesAnArray(ranges),
      { isRaw = false, ...rest } = options
    if (isRangesAnArray && isTypeOf('string', ...ranges as SingleRange[]) && isValues2d && (ranges as SingleRange[]).length !== (values as CellInput[]).length)
      throw Error(localize({ id: 'Jumlah value dan range yang dimasukkan sebagai parameter tidak sama.', en: 'The number of values and ranges given as parameters is not the same.' }))
    /** A cell, a row, a 2D array or a list of 2D arrays, with each `DSFormula` built */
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
    const parsed = typeof values === 'function' ? null : payloadParse(values)
    this.addValueRequests(
      this.processRange(ranges, rest).map((range, no) => {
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
   */
  addRequests(...array: Array<SheetsV4.Request | SheetsV4.Request[]>): SpreadsheetManipulation {
    const flattened = array.lazyFlat() as SheetsV4.Request[]
    if (flattened.length)
      this.requests.flatPush(...[flattened] as unknown as SheetsV4.Request[])
    return this
  }

  /**
   * Menambahkan satu atau banyak value update object ke antrian valueRequests.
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
      headers: KObject<KArray<string>>,
      lastRows: Record<string, number>,
      lastColumns: Record<string, number>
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

    if (rawRangesWithSheet.some(range => sameWith(0, range[1], range[2], range[3]?.endRow, range[3]?.endColumn, {
      logic: Or,
      withLog: false
    }))) {
      const key = `max_${sheet}_mix` as const
      if (!this.cache[key])
        this.cache[key] = this.get({ fields: 'sheets(properties(title,gridProperties(rowCount,columnCount)))' }).sheets as SheetsV4.Sheet[]
      lastRows = parse<number>(this.cache[key].map(({ properties }) => ({ [properties!.title!]: properties!.gridProperties!.rowCount! })))
      lastColumns = parse<number>(this.cache[key].map(({ properties }) => ({ [properties!.title!]: properties!.gridProperties!.columnCount! })))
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
              : column || lastColumns[sheet]
            if (!startColumnNum) {
              log('DEBUG: sheet:', sheet, 'column=', column, 'headers=', sheetHeaders, 'startColumnNum=', startColumnNum)
              log('Sheet', sheet, localize({ id: 'tidak memiliki kolom', en: 'has no column' }), column, localize({ id: '. Range dilewati', en: '. The range is skipped' }))
              return `${sheet}!#SKIP#`
            }
            let startColumn = getColumnLetter(startColumnNum),
              result = `${sheet}!${startColumn}${startRow || lastRows[sheet]}`
            let endColumnLocal = wrappedEndColumn[no]
            if (endColumnLocal != null) {
              if (endColumnLocal instanceof String)
                endColumnLocal = endColumnLocal.toString()
              const endColumnNum = typeof endColumnLocal === 'string'
                ? (isLastHeader
                  ? sheetHeaders?.lastIndexOf(endColumnLocal)
                  : sheetHeaders?.findIndexInOrder(header => header === endColumnLocal, headerOrder))! + 1
                : endColumnLocal || lastColumns[sheet]
              if (!endColumnNum) {
                log('Sheet', sheet, localize({ id: 'tidak memiliki kolom', en: 'has no column' }), endColumnLocal, localize({ id: '. Range dilewati', en: '. The range is skipped' }))
                return `${sheet}!#SKIP#`
              }
              endColumnLocal = getColumnLetter(endColumnNum)
            } else if (columnCount)
              endColumnLocal = getColumnLetter(startColumnNum + columnCount - 1)
            if (untilLastColumn || untilLastRow || endColumnLocal || endRow || rowCount)
              result += `:${!untilLastColumn ? endColumnLocal || startColumn : ''}${!untilLastRow ? rowCount ? (startRow + rowCount - 1) : endRow ?? startRow ?? lastRows[sheet] : ''}`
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
   * @internal
   */
  isRangesAnArray(ranges: RangeType): boolean {
    return Array.isArray(ranges) && (isTypeOf('string', ...ranges as SingleRange[]) || isAllArray(...ranges as SingleRange[]) || isObject(...ranges as SingleRange[]) || Array.isArray((ranges as SingleRange[])[1]))
  }

  /**
   * Mengonversi sheet name + range menjadi objek GridRange menggunakan editRange().toGrid().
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
   */
  setHeaderRow(headerRow: number): SpreadsheetManipulation {
    this.sheet.iterate(sheet => keysOf(this.headerRow)[sheet] = headerRow)
    return this
  }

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
 */
export function createRequest(spreadsheetIdOrTitle: string | null = null, sheet: SheetType | null = null, options: SpreadsheetManipulationOptions = {}): SpreadsheetManipulation {
  return new SpreadsheetManipulation(spreadsheetIdOrTitle, sheet, options)
}

/** Helper */

export function isSheetProtection(gridRange: SheetsV4.GridRange) {
  const keys = ['startRowIndex', 'startColumnIndex', 'endRowIndex', 'endColumnIndex']
  return keys.every(key => !(key in gridRange))
}

export const spreadsheet = Sheets!.Spreadsheets! as unknown as SpreadsheetsService
