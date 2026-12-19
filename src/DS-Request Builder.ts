import {
  between, containOneOf, formatDate, initArray, initDate, initObject, isAllArray, isArray, isDate, isEmpty, isObject,
  isString, isTypeOf, iterate, KArray, type KDate, KObject, lazyWrap, log, match, max, merge, Monthly, notSameWith,
  localize, Or, parse, repeat, retry, sameWith, shortMonths, sum, trim, unique, wrap
} from '@jund-fauz/j-kompact'
import { addToGlobalCache, getGlobalCache, resetCache } from './Cache.ts'
import { toSheetsAPIColor } from './DS-Color.ts'
import { getColumnLetter, getColumnNum } from './DS-Column.ts'
import { DSFormula, formula } from './DS-Formula.ts'
import { BaseTypedPayload, buildPayload, fields, type ProtectedRangePayload } from './DS-Payload.ts'
import { editRange, toA1Notation } from './DS-Range.ts'
import { me } from './DS-Session.ts'
import { getFileIdByName } from './F-Drive.ts'
import { syncRoles } from './F-Permission.ts'
import { initString, type KString } from './JS-String.ts'
import {
  Active, Add, All, AsFormatted, AsFormula, AsUnformatted, Background, BooleanRule, CacheType, Center, Column, Daily,
  DailyHelper, Delete, Filter, Get, GradientRule, Header, Horizontal, InsertRows, Left, MergeAll, MergeHorizontally,
  MergeVertically, NotEmpty, Overwrite, PasteConditionalFormatting, PasteDataValidation, PasteFormat, PasteFormula,
  PasteNoBorders, PasteNormal, PasteValues, Protection, Range, RangeAndSheet, Raw, Regex, Right, Row, Sheet,
  Spreadsheet, Text, Update, UserEntered, Vertical
} from './Z Type.ts'

// Defined in Z Internal Email.js (private, not in git)
declare function ct(who: any): any
// Not defined anywhere: kept like master-library (only reached when spreadsheetId is empty)
declare const ss: any

export type GridRange = GoogleAppsScript.Sheets.Schema.GridRange
export type RangeOptions = {
  endColumn?: string | number,
  endRow?: number,
  untilLastRow?: boolean,
  isLastHeader?: boolean,
  rowCount?: number,
  columnCount?: number,
  headerRow?: number,
  headerOrder?: number
}
export type ColumnType = string | number | string[] | number[]
export type SingleRawRange = [number, ColumnType, RangeOptions?] | string
export type RawRange = SingleRawRange | SingleRawRange[]
export type PasteType = typeof PasteNormal | typeof PasteValues | typeof PasteFormula | typeof PasteFormat | typeof PasteDataValidation | typeof PasteConditionalFormatting | typeof PasteNoBorders
export type ValueRenderOption = typeof AsFormatted | typeof AsUnformatted | typeof AsFormula
export type Stack = typeof Horizontal | typeof Vertical
export type HorizontalAlignment = typeof Left | typeof Center | typeof Right
export type SheetType = string | number | string[] | number[] | KArray<string | number>
export type ValuesOption = {
  isAll?: boolean,
  notFiltered?: boolean,
  filterViewName?: string,
  withRows?: boolean,
  dateFormat?: string,
  stack?: Stack,
  vro?: ValueRenderOption,
  fillEmpty?: boolean,
  assignKeyWith?: typeof Sheet | typeof Header | typeof Range | typeof RangeAndSheet,
  sheet?: SheetType
}
export type SpreadsheetManipulationOptions = {
  requests?: KArray<any>,
  valueRequests?: KArray<any>,
  customRequests?: any,
  except?: SheetType,
  batch?: number,
  withoutRetry?: boolean,
  afterRun?: Function,
  withLog?: boolean,
  headerRow?: Record<string, number> | KObject<number>
}
export type ProcessRangeOptions = { except?: SheetType | null, includeInvalid?: boolean, sheet?: SheetType, withoutSheet?: boolean }
export type FindOptions = {
  matchEntire?: boolean,
  matchCase?: boolean,
  regex?: boolean,
  includeFormula?: boolean
}

export class SpreadsheetManipulation {
  requests: KArray<any>
  valueRequests: KArray<any>
  emptyValueRequests: KArray<any>
  customRequests: any
  responses: any[]
  spreadsheet: string
  spreadsheetId: string
  batch: number
  withoutRetry: boolean
  withLog: boolean
  vio: string
  headerRow: KObject<number> | any
  valuesOption: ValuesOption
  cache: { activeSheet: GoogleAppsScript.Spreadsheet.Sheet, timezone: string, namedRanges: GoogleAppsScript.Sheets.Schema.NamedRange[] } | any
  updateValueFirst: boolean
  delay: number | null
  afterRun?: Function
  sheet: KArray<string> | any
  sheetId: KObject<number> | any
  deleteProtections: any

  constructor(spreadsheetIdOrTitle: string|null = null, sheet: SheetType|null = null, options: SpreadsheetManipulationOptions = {}) {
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
    this.valueRequests = initArray(valueRequests ?? [])
    this.emptyValueRequests = initArray([])
    this.customRequests = customRequests ?? {}
    this.responses = []
    this.spreadsheet = spreadsheetIdOrTitle ?? SpreadsheetApp.getActiveSpreadsheet().getId()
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
    let cache: KObject<any> = getGlobalCache()[CacheType.SheetIds][this.spreadsheetId]
    if (!cache) {
      const sp: GoogleAppsScript.Sheets.Schema.Sheet[] = retry(() => this.get({fields: 'sheets.properties(sheetId,title)'}).sheets, {withReturnValue: true}),
        result: {[keys: string]: number} = {}
      sp.forEach((sheet: any) => result[sheet.properties.title] = sheet.properties.sheetId)
      addToGlobalCache(CacheType.SheetIds, this.spreadsheetId, result)
      cache = initObject({...result})
    } else
      cache = initObject({...cache})

    switch (sheet) {
      case DailyHelper:
        this.sheet = initArray(iterate(i => `H${i}`, {until: 31}))
        break
      case Daily:
        this.sheet = initArray(iterate(i => `${i}`, {until: 31}))
        break
      case Monthly:
        this.sheet = shortMonths
        break
      case Active:
        this.sheet = initArray(this.selectedSheet().getName())
        break
      case All:
        this.sheet = cache.keys()
        break
      default:
        this.sheet = initArray(sheet).castToString().unique()
    }

    if (!this.sheetId) {
      this.sheetId = initObject(cache)
      if (this.withLog)
        log(this.sheetId)
    }

    cache.keys().forEach((key: any) => {
      if (!this.sheet.includes(key))
        cache.delete(key)
    })

    if (except) {
      except = initArray(except)
      this.sheet.change((sheet: any) => !(except as any).includes(sheet))
      cache.delete(except as any)
    }

    if (this.withLog)
      log(cache.keys())

    if (cache.keys().length !== this.sheet.length && sheet !== 'INITIALIZATION')
      log('Sheet', this.sheet.filter((sheet: any) => !cache.keysVersion.includes(sheet)).join(), localize({ id: 'tidak ada. SKIP.', en: 'does not exist. SKIP.' }))

    return this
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
  selectedItems(): any {
    const activeSheet = this.selectedSheet(),
      range = activeSheet.getActiveRange()!
    return {
      sheet: activeSheet.getName(),
      range: range.getA1Notation(),
      startColumn: getColumnLetter(range.getColumn()),
      endColumn: getColumnLetter(range.getColumn()),
      startRow: range.getRow(),
      endRow: range.getLastRow(),
      value: range.getValue()
    }
  }

  /**
   * Mengembalikan objek detail cell aktif tunggal (sheet, range, column, row, value).
   */
  selectedItem(options: {columnInNumber?: boolean} = {}): any {
    const {columnInNumber = false} = options,
      activeSheet = this.selectedSheet(),
      cell = activeSheet.getActiveCell()

    return {
      sheet: activeSheet.getName(),
      range: cell.getA1Notation(),
      column: columnInNumber
        ? cell.getColumn()
        : getColumnLetter(cell.getColumn()),
      row: cell.getRow(),
      value: cell.getValue()
    }
  }

  /**
   * Wrapper Sheets.Spreadsheets.get dengan parameter fields dan ranges, mendukung opsi sheet filter.
   */
  get(optionParams: {ranges?: RawRange, sheet?: SheetType|null, fields?: string|BaseTypedPayload<any>} = {}): GoogleAppsScript.Sheets.Schema.Spreadsheet | any {
    const {ranges = null, sheet = this.sheet, ...options}: any = optionParams
    if (!options.fields && !ranges)
      log(localize({ id: '⚠️WARNING! Ini akan me-load semua data spreadsheet!', en: '⚠️WARNING! This will load all the data of the spreadsheet!' }))
    else if (options.fields instanceof BaseTypedPayload)
      options.fields = buildPayload(options.fields)
    switch (true) {
      case !!ranges:
        options.ranges = this.processRange(ranges, {sheet})
        break
      case !!sheet:
        options.ranges = lazyWrap(sheet).map(String)
        break
    }
    const result = spreadsheet.get(this.spreadsheetId, options)
    if (result.sheets)
      result.sheets = initArray(result.sheets)
    if (result.namedRanges)
      result.namedRanges = initArray(result.namedRanges)
    return result
  }

  getVisibleRows(options: {sheet?: SheetType, range?: RawRange, addition?: number} = {}): [number, number][] {
    const {sheet = this.sheet, range = null, addition = 0} = options,
      parameter: any = {fields: 'sheets.data.rowMetadata.hiddenByFilter', sheet}
    if (range)
      parameter.range = range
    const gridData = this
        .get(parameter)
        .sheets[0]
        .data[0],
      rowMetadata = gridData.rowMetadata || [],
      visibleRows = [];
    let lastRow = 0
    rowMetadata.forEach((metadata: any, index: any) => {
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
    return visibleRows as [number, number][]
  }

  /**
   * Mengambil baris header dari sheet dengan caching global, mengembalikan KArray dengan unshift placeholder.
   */
  headers(options: {headerRow?: number, unshiftCounts?: number, sheet?: string} = {}): KArray<string> {
    const {
        unshiftCounts = 1,
        sheet = this.sheet[0],
        headerRow = this.headerRow[sheet] ?? 1
      } = options,
      cacheKey = `${this.spreadsheetId}_${sheet}_${headerRow}`,
      cache = getGlobalCache()
    if (!cache.headers[cacheKey])
      addToGlobalCache(
        CacheType.Header,
        cacheKey,
        this.values(`${headerRow}:${headerRow}`, {fillEmpty: false, sheet})
      )
    const headers = [...cache.headers[cacheKey]],
      unshiftArr = Array.from({length: unshiftCounts}, () => '')
    headers.unshift(...unshiftArr)
    return KArray.init(headers)
  }

  namedRanges(): GoogleAppsScript.Sheets.Schema.NamedRange[] {
    if (!this.cache.namedRanges)
      this.cache.namedRanges = this.get({fields: 'namedRanges'}).namedRanges
    return this.cache.namedRanges
  }

  /**
   * Resolver nama kolom ke nomor/huruf kolom berdasarkan header row, mendukung multi-kolom dan prefix.
   */
  column(columnName: string|string[], options: { headerRow?: number, isLastHeader?: boolean, lastHeaders?: string|string[], isLetter?: boolean, unshiftCounts?: number, assignKeyWith?: typeof Sheet|typeof Header|typeof Range|typeof RangeAndSheet, withHeader?: boolean, prefix?: string, lastHeaderPrefix?: string, sheet?: string, headerOrder?: number } = {}): string|string[]|number|number[]|KObject<any> {
    const {
        isLastHeader = false,
        isLetter = false,
        unshiftCounts = 1,
        withHeader = false,
        prefix = '',
        lastHeaderPrefix = '',
        sheet = this.sheet[0],
        headerRow = this.headerRow[sheet] ?? 1,
        headerOrder = 1
      } = options,
      headers = this.headers({headerRow, sheet, unshiftCounts}),
      cols: any = []
    columnName = lazyWrap(columnName)
    let {lastHeaders = null}: any = options,
      result: any = {}
    const process = (column: any, isLastHeader: any) => {
      const colNum = isLastHeader ? headers.lastIndexOf(column) : headers.findIndexInOrder(column, headerOrder)
      if (!colNum || colNum < 1) throw Error(localize({ id: `Kolom dengan judul ${column} tidak ada pada sheet ${sheet}. Spreadsheet: ${this.spreadsheetId}`, en: `There is no column titled ${column} in the sheet ${sheet}. Spreadsheet: ${this.spreadsheetId}` }))
      const col = isLetter ? getColumnLetter(colNum) : colNum
      if (withHeader) {
        column = column.toLowerCase()
        if (prefix && !isLastHeader)
          column = prefix + ' ' + column
        if (lastHeaderPrefix && isLastHeader)
          column = lastHeaderPrefix + ' ' + column
        result[initString(column).toCamelCase() as any] = col
      } else
        cols.push(col)
    }
    columnName.forEach((column) => process(column, isLastHeader))
    if (lastHeaders) {
      lastHeaders = lazyWrap(lastHeaders)
      lastHeaders.forEach((column: any) => process(column, true))
    }
    if (!withHeader)
      result = cols.length >= 2 ? cols : cols[0]
    else
      result = initObject(result)
    if (this.withLog)
      log('\nHeader:', headers, '\nCols:', cols, '\nResult:', result instanceof KObject ? result.entries() : result)
    return result
  }

  /**
   * Mengambil jumlah maksimum baris atau kolom dari grid properties sheet dengan caching.
   */
  max(type: typeof Column|typeof Row, options: {isLetter?: boolean, sheet?: SheetType} = {}): number|string {
    const {isLetter = false, sheet = this.sheet[0]} = options,
      key = `max_${type}`
    switch (type) {
      case Column:
        if (!this.cache[key])
          this.cache[key] = this.get({
            fields: 'sheets(properties(title,gridProperties(columnCount)))'
          }).sheets.mapToObject((sheet: any) => ({[sheet.properties.title]: sheet.properties.gridProperties.columnCount}))
        let column = this.cache[key][sheet]
        if (isLetter)
          column = getColumnLetter(column)
        return column
      case Row:
        if (!this.cache[key])
          this.cache[key] = this.get({
            fields: 'sheets(properties(title,gridProperties(rowCount)))'
          }).sheets.mapToObject((sheet: any) => ({[sheet.properties.title]: sheet.properties.gridProperties.rowCount}))
        return this.cache[key][sheet]
    }
  }

  /**
   * Mengambil timezone spreadsheet dari properties disertai sistem caching.
   */
  timezone(): string {
    if (!this.cache.timezone)
      this.cache.timezone = this.get({sheet: null, fields: 'properties.timeZone'}).properties.timeZone
    return this.cache.timezone
  }

  /**
   * Mengambil satu nilai tunggal dari range menggunakan Sheets.Values.get, return undefined jika kosong.
   */
  value(ranges: RawRange, options: {vro?: ValueRenderOption, sheet?: string}|any = {}): undefined|any {
    const {vro = AsFormatted, sheet = this.sheet[0], ...optionsForAPI} = options
    ranges = this.processRange(ranges, {includeInvalid: true, sheet})[0]
    if (ranges.endsWith('#SKIP#'))
      return undefined
    let values = spreadsheet.Values.get(this.spreadsheetId, ranges, {...optionsForAPI, valueRenderOption: vro}).values
    if (values)
      values = values.flat(2)
    return !values?.length ? undefined : trim(values[0])
  }

  /**
   * Mengambil data multi-range dengan batchGet, mendukung stack Horizontal/Vertical, filter, dateFormat, withHeader, dan notFiltered.
   */
  values<T>(ranges: RawRange, options: ValuesOption = {}): KArray<T>|KArray<T[]>|KObject<KArray<T>> {
    ranges = lazyWrap(ranges)
    if (!ranges.some(isArray) && !isTypeOf('string', ranges))
      ranges = wrap(ranges)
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
      } = isEmpty(options) ? this.valuesOption : options,
      /**
       * @template T
       * @param {T[][]} vals
       * @param {number} rowCount
       * @return {Array<T>}
       */
      dataProcess = (vals: any, rowCount: any) => {
        if (rowCount !== Infinity && vals.length < rowCount)
          vals = vals.concat(repeat(() => [], rowCount - vals.length))
        return vals.length ? vals : KArray.repeat(() => [], rowCount === Infinity ? 1 : rowCount)
      }
    let headerRow = this.headerRow[this.sheet[0]] ?? 1,
      columns = [],
      sampleRange = '',
      keys = initArray(),
      {sheet = this.sheet, ...optionsForAPI} = rest
    if (ranges.every(isArray))
      headerRow = unique(ranges.map((range: any) => range.at(-1)?.headerRow ?? 1))[0] ?? 1
    if (ranges.every(range => typeof range !== 'string' || !range.includes('!')))
      ranges = this.processRange(ranges, {sheet})
    // MailApp.sendEmail({ to: 'bintangmasuli@gmail.com', subject: 'debugging ru lm', htmlBody: ranges.join('<br>') })
    if (notFiltered || assignKeyWith === Header) {
      sampleRange = ranges[0] as string
      sheet = sampleRange.split('!')[0]
    }
    if (filterViewName || assignKeyWith === Header)
      columns = ranges.map((range: any) => editRange(range).column({withLastColumn: true}))
    let values: any = initArray(spreadsheet.Values.batchGet(this.spreadsheetId, {
      ranges, ...optionsForAPI,
      valueRenderOption: vro
    }).valueRanges.map((result: any, index: any) => {
      let vals = initArray(result.values || [])
      const rowCount = editRange(ranges[index] as string).rowCount()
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
    }))
    if (this.withLog)
      log('Options:', options)
    let combinedHeaders: any = [], widths: any
    if (assignKeyWith === Header || (isAll && stack === Horizontal))
      widths = ranges.map((range: any) => editRange(range).columnCount())
    if (assignKeyWith === Header) {
      const headers = this.headers({sheet, headerRow, unshiftCounts: 0})
      combinedHeaders = stack === Horizontal
        ? ranges.flatMap((range, no) => {
          const startCol = editRange(range as string).column() || 1,
            sliced = headers.slice(startCol, startCol + widths[no])
          return Array.from({length: widths[no]}, (_, i) => sliced[i] || '')
        })
        : headers.slice(columns[0][0], columns.at(-1)[1])
    }
    if (values.length && (!assignKeyWith || assignKeyWith === Header))
      if (isAll)
        if (stack === Vertical)
          values = values.flat(1)
        else if (fillEmpty) {
          const totalWidth = sum(widths),
            newValues = new KArray(values.map((data: any) => data?.length ?? 0).max())
          values = values.asKArray()
          newValues.iterate((_, r) => {
            const newRow = new Array(totalWidth)
            let colOffset = 0
            values.iterate((value: any, b: any) => {
              const rowData = value?.[r] ?? [],
                blockWidth = widths[b]

              for (let c = 0; c <= blockWidth; c++)
                newRow[colOffset + c] = rowData?.[c] ?? ''

              colOffset += blockWidth
            })
            newValues[r] = newRow
          })
          values = newValues
        } else
          values = KArray.from({length: values.map((block: any) => block.length).max()}, (_, row) => values.map((block: any) => (block[row] || [])).lazyFlat())
      else {
        values = values.flat(1)
        if (fillEmpty)
          values = values.map((row: any) => row?.length ? row : [''])
        values = values.flat(1)
      }
    if (notFiltered) {
      let rangeRows = editRange(sampleRange).row({withLastRow: true}),
        rows = [],
        firstRow = 0,
        currentRow = 0
      const rowProcess = (isHidden: any, index: any) => {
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
        const specsMap: KObject<any> = initObject({})
        // noinspection JSUnresolvedReference
        const metadatas: any = {},
          filterSpecs: {[key: string]: any} = this.get({ranges: sampleRange, fields: 'sheets(filterViews)', sheet}).sheets[0].filterViews
            .find((fV: any) => fV.title === filterViewName)
            ?.filterSpecs || []
        filterSpecs.forEach((spec: any) => {
          specsMap[spec.columnIndex] = spec.filterCriteria
          if (this.withLog)
            log('Hidden Values:', spec.filterCriteria.hiddenValues, '\nVisible Background Color:', spec.filterCriteria.visibleBackgroundColor)
        })
        if (filterSpecs.some((filter: any) => filter.filterCriteria?.visibleBackgroundColor)) {
          const columnWithBgColor = specsMap.keys().filter(key => specsMap[key].visibleBackgroundColor),
            bgColorData = this.get({
              ranges: columnWithBgColor.map(key => [rangeRows[0], Number(key) + 1, {endRow: rangeRows[1]}]) as any,
              fields: 'sheets(data(rowData(values(effectiveFormat(backgroundColor)))))',
              sheet
            }).sheets[0].data
          columnWithBgColor.forEach((columnIndex, realIndex) => {
            metadatas[columnIndex] = bgColorData[realIndex]?.rowData || []
          })
        }
        values.change((rowData: any, row: any) => {
          let isHidden = false
          for (const columnIndex in specsMap) {
            const realIndex = (columnIndex as any) - columns[0][0] + 1,
              {hiddenValues, visibleBackgroundColor} = specsMap[columnIndex]
            // noinspection JSDeprecatedSymbols
            if (
              containOneOf(String(rowData[realIndex] || ''), hiddenValues)
              || (visibleBackgroundColor && !sameWith(metadatas?.[columnIndex]?.[row]?.values[0]?.effectiveFormat?.backgroundColor, visibleBackgroundColor, {withLog: this.withLog}))
            )
              isHidden = true
          }
          if (withRows)
            rowProcess(isHidden, row)
          return !isHidden
        })
      } else {
        let rowMetadata: any = []
        try {
          const sheetsData = this.get({
            ranges,
            fields: 'sheets(data(rowMetadata(hiddenByFilter)))',
            sheet
          }).sheets[0].data
          rowMetadata = isAll && stack === Vertical
            ? sheetsData.map((data: any) => data.rowMetadata || []).flat(1)
            : sheetsData[0].rowMetadata || []
          values.change((_: any, index: any) => {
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
        values = {values, rows}
      }
    }
    if (values && dateFormat) {
      let currentValues = values?.rows ? values.values : values
      const formattingFunc = (cell: any) => isDate(cell) ? initDate(cell).format(dateFormat) : cell,
        /** Untuk memangkas looping, baris 1 digunakan sebagai sample */
        dateColumns = isAll && currentValues[0].search((value: any) => isDate(value))

      for (let r = 0; r < currentValues.length; r++)
        if (isAll)
          for (let c = 0; c < dateColumns.length; c++)
            currentValues[r][dateColumns[c]] = formattingFunc(currentValues[r][dateColumns[c]])
        else
          currentValues[r] = formattingFunc(currentValues[r])

      if (values?.rows)
        values.values = currentValues
      else
        values = currentValues
    }
    let tempValues: any = {}
    switch (assignKeyWith) {
      case Header:
        combinedHeaders.forEach((header: any, index: any) => {
          // if (columns.every(column => !between(column[0], index, column[1]))) return
          const result = (values?.rows ? values.values : values).map((value: any) => value[index])
          tempValues[initString(header).toCamelCase() as any] = result.length > 1 ? result : result[0]
        })
        break
      case Range:
      case Sheet:
      case RangeAndSheet:
        keys.iterate((sheet, no) => {
          const datas = (values?.rows ? values.values : values)[no]
          tempValues[sheet as any] = !isAll ? datas?.lazyFlat() : datas
        })
        break
    }
    if (assignKeyWith)
      if (values?.rows)
        values.values = tempValues
      else
        values = tempValues
    return !values ? [] as any : trim(values)
  }

  /**
   * Menduplikasi sheet pertama yang terseleksi ke sheet baru dengan nama baru.
   */
  duplicateSheet(newName: string): SpreadsheetManipulation {
    const {sheetId} = spreadsheet.Sheets.copyTo({destinationSpreadsheetId: this.spreadsheetId}, this.spreadsheetId, this.sheetId[this.sheet[0]]),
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
    this.batchUpdate({
      requests: [{
        updateSheetProperties: {
          properties: {
            sheetId: this.sheetId[this.sheet[0]],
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
  moveFocus(to: RawRange): SpreadsheetManipulation {
    this.selectedSheet().setActiveRange(
      this.selectedSheet().getRange(this.processRange(to, {sheet: this.selectedSheet().getName()})[0])
    )
    return this
  }

  /**
   * Mencari baris/kolom yang mengandung searchValues menggunakan createTextFinder pada range tertentu.
   */
  search(startRowOrRow: number|string, startColumnOrColumn: string|number, searchValues: string|string[], type: typeof Column|typeof Row, options: {defaultValue?: number} & RangeOptions & FindOptions & {sheet?: string} = {}): number {
    let {
      sheet = this.sheet[0],
      headerRow = this.headerRow[sheet] ?? 1,
      defaultValue = 0,
      matchEntire = false,
      matchCase = false,
      regex = false,
      includeFormula = false,
      ...optionsForRange
    }: any = options
    optionsForRange = {...optionsForRange, headerRow}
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
      .getRange(this.processRange([startRowOrRow, startColumnOrColumn, optionsForRange], {sheet})[0].split('!')[1])
    searchValues = lazyWrap(searchValues)
    let result = 0, i = 0
    while (i < searchValues.length && !result) {
      if (searchValues[i] === NotEmpty || !searchValues[i])
        result = (range.createTextFinder('.+').matchEntireCell(true).useRegularExpression(true).findPrevious()?.getRow() ?? (!searchValues[i] ? range.getRow() - 1 : 0)) + (!searchValues[i] as any)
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
   * Mengubah posisi sheet
   * @param position - one-based index
   */
  changeSheetPosition(position: number): SpreadsheetManipulation {
    position--
    return this.addRequests(
      this.sheet.map((sheet: any) => ({
        updateSheetProperties: {
          properties: {
            sheetId: this.sheetId[sheet],
            index: position++
          },
          fields: 'index'
        }
      }))
    )
  }

  /**
   * Mengubah posisi sheet sebelum sheet tertentu
   */
  placeSheetBefore(sheet: string|number): SpreadsheetManipulation {
    return this.changeSheetPosition(
      this.get({sheet: sheet.toString(), fields: 'sheets.properties.index'}).sheets[0].properties.index + 1
    )
  }

  /**
   * Mengatur perataan horizontal (horizontalAlignment) pada range via repeatCell request ke seluruh sheet target.
   * @return SpreadsheetManipulation
   */
  alignHorizontal(range: RawRange, alignment: HorizontalAlignment, options: {sheet?: SheetType} = {}) {
    const {sheet = this.sheet} = options
    return this.addRequests(
      sheet.map((sheet: any) => ({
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
  merge(range: RawRange, type: typeof MergeAll|typeof MergeVertically|typeof MergeHorizontally = MergeAll): SpreadsheetManipulation {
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
  unmerge(range: RawRange): SpreadsheetManipulation {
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
  setColor(range: RawRange, color: string|any, type: typeof Text|typeof Background, options: {sheet?: SheetType} = {}): SpreadsheetManipulation {
    if (notSameWith(type, Text, Background)) {
      log(localize({ id: 'Tipe:', en: 'Type:' }), type, localize({ id: 'tidak valid. SKIP.', en: 'is not valid. SKIP.' }))
      return this
    }
    const {sheet = this.sheet} = options
    if (typeof color === 'string')
      color = toSheetsAPIColor(color)
    const isColorEmpty = isEmpty(color)
    if (!('alpha' in color) && !isColorEmpty)
      color.alpha = 1
    const buildColor = () => {
      switch (type) {
        case Text:
          return {
            cell: {
              userEnteredFormat: isColorEmpty
                ? color
                : {
                  textFormat: {
                    foregroundColor: color
                  }
                }
            },
            fields: 'userEnteredFormat.textFormat.foregroundColor'
          }
        case Background:
          return {
            cell: {
              userEnteredFormat: isColorEmpty
                ? color
                : {
                  backgroundColor: color
                }
            },
            fields: 'userEnteredFormat.backgroundColor'
          }
      }
    }
    return this.addRequests(
      sheet.map((sheet: any) => ({
        repeatCell: {
          range: this.toGridRange(sheet, range),
          ...buildColor()
        }
      }))
    )
  }

  addConditionalFormatting(range: RawRange, type: typeof BooleanRule|typeof GradientRule, rule: GoogleAppsScript.Sheets.Schema.BooleanRule|GoogleAppsScript.Sheets.Schema.GradientRule) {
    range = this.processRange(range)
    return this.addRequests(
      range.map((range: any): any => ({
          addConditionalFormatRule: {
            rule: {
              ranges: this.toGridRange((range as any).split('!')[0], range),
              [type]: rule
            }
          }
        })
      )
    )
  }

  /**
   * Mengubah lebar pixel kolom tertentu via updateDimensionProperties request.
   */
  resize(columns: ColumnType, sizeInPixel: number): SpreadsheetManipulation {
    columns = initArray(columns).map(column => isString(column) ? getColumnNum(column) : column).unique()

    return this.addRequests(
      this.sheet.flatMap((sheet: any) => columns.map(column => ({
        updateDimensionProperties: {
          range: {
            sheetId: this.sheetId[sheet],
            dimension: 'COLUMNS',
            startIndex: column - 1,
            endIndex: column
          },
          properties: {
            pixelSize: sizeInPixel
          },
          fields: 'pixelSize'
        }
      })))
    )
  }

  /**
   * Menambahkan request autoFill pada range untuk mengisi pola data secara otomatis.
   */
  autoFill(range: RawRange): SpreadsheetManipulation {
    return this.addRequests(this.sheet.map((sheet: any) => ({
      autoFill: {
        range: this.toGridRange(sheet, range),
        useAlternateSeries: false
      }
    })))
  }

  /**
   * Replikasi Find & Replace (Ctrl+H) via findReplace request, mendukung regex, matchCase, matchEntire.
   */
  replace(options: { find?: string, replace?: string, range?: RawRange, sheet?: SheetType, except?: SheetType } & FindOptions = {}): SpreadsheetManipulation {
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
    const request: any = {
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
      if (sameWith(All, sheet, sheet[0], {logic: Or, withLog: this.withLog})) {
        request.allSheets = true
        return this.addRequests({findReplace: request})
      }
      return this.addRequests(this.processSheet(sheet, except).map(sheet => ({
        findReplace: {
          ...request,
          sheetId: this.sheetId[sheet]
        }
      })))
    }
    return this.addRequests(
      this.processRange(range, {sheet, except}).map(range => ({
        findReplace: {...request, range: this.toGridRange(...(range.split('!') as [any, any]))}
      }))
    )
  }

  /**
   * Menghapus sheet, proteksi, filter, baris, atau kolom berdasarkan tipe dengan opsi include/except.
   */
  delete(type: typeof Row|typeof Column|typeof Sheet|typeof Protection|typeof Filter, options: {include?: number, except?: number, number?: number|number[], key?: number, range?: RawRange} = {}): SpreadsheetManipulation {
    let {include = null, except = null, number = null, key = null, range = null}: any = options,
      sheet = this.sheet

    if (include && except)
      log(localize({ id: 'WARNING! Sintaks redundan. Pilih antara \'include\' ataupun \'except\'', en: 'WARNING! Redundant syntax. Choose either \'include\' or \'except\'' }))
    if (include) {
      include = lazyWrap(include)
      sheet.change((sheet: any) => include.includes(sheet))
    }
    if (except) {
      except = lazyWrap(except)
      sheet.change((sheet: any) => !except.includes(sheet))
    }

    switch (type) {
      case Sheet:
        this.batchUpdate({
          requests: sheet.map((sheet: any) => ({
            deleteSheet: {
              sheetId: this.sheetId[sheet]
            }
          }))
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
            .flatMap((sheet: any) => sheet.protectedRanges || [])
            .filter((prot: any) => prot?.protectedRangeId && (key ? prot.description === key : true))
            .map((protection: any) => {
              log(localize({ id: 'Menghapus proteksi', en: 'Deleting the protection' }), protection.protectedRangeId)
              if (protection.description)
                delete protection.description
              return {
                deleteProtectedRange: protection
              }
            })
        )
        break
      // @ts-expect-error: falls through to default, like master-library
      case Filter:
        this.addRequests(
          sheet.map((sheet: any) => ({
            clearBasicFilter: {
              sheetId: this.sheetId[sheet]
            }
          }))
        )
      default:
        if (notSameWith(type, Row, Column) || !number) {
          log(localize({ id: 'Nomor baris belum didefinisikan atau tipe tidak valid. Skip', en: 'The row number is not defined or the type is not valid. Skip' }))
          return this
        }
        if (typeof number === 'number')
          number = repeat(number, 2)
        this.batchUpdate({
          requests: sheet.map((sheet: any) => ({
            deleteDimension: {
              range: {
                sheetId: this.sheetId[sheet],
                dimension: type,
                startIndex: number[0] - 1,
                endIndex: number[1]
              }
            }
          }))
        })
        resetCache()
        break
    }
    return this
  }

  /**
   * Menyalin range dari sourceSheet ke targetSheet dengan pasteType tertentu (format/formula/normal).
   */
  copyPaste(range: RawRange, options: {pasteType?: PasteType, sourceSheet?: string, targetSheet?: string|string[], targetRange?: RawRange} = {}): SpreadsheetManipulation {
    let {
      pasteType = PasteNormal,
      sourceSheet = this.sheet.get(1),
      targetSheet = this.sheet.filter((name: any) => name !== sourceSheet),
      targetRange = null
    }: any = options
    range = this.processRange(range, {sheet: sourceSheet})
    targetRange = this.processRange(targetRange ?? range, {sheet: targetSheet})
    const sameLength = range.length === targetRange.length
    let sourceIndex = 0
    return this.addRequests(targetRange.map((rangeWithSheet: any, no: any) => {
      const [sourceSheet, sourceRange] = ((sameLength ? range[no] : (range[sourceIndex++] ?? range[(sourceIndex = 0)])) as any).split('!'),
        [targetSheet, targetRange] = rangeWithSheet.split('!')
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
  formatDate(range: RawRange, format: string): SpreadsheetManipulation {
    const add = (sheet: any) => ({
      repeatCell: {
        range: this.toGridRange(sheet, range),
        cell: {
          userEnteredFormat: {
            numberFormat: {
              type: 'DATE',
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
   */
  toggleView(type: typeof Sheet|typeof Row|typeof Column, view: boolean, options: {columnOrRow?: number|string, count?: number, except?: SheetType} = {}): SpreadsheetManipulation {
    let {columnOrRow = null, count = 1, except = null}: any = options
    if (!this.sheet)
      return this
    if (notSameWith(type, Sheet, Row, Column)) {
      log(localize({ id: 'Tipe', en: 'Type' }), type, localize({ id: 'tidak valid. Proses hide diskip.', en: 'is not valid. Hiding is skipped.' }))
      return this
    }
    except = lazyWrap(except)

    let add
    if (type === Sheet) {
      add = (sheet: any) => ({
        updateSheetProperties: {
          properties: {
            sheetId: this.sheetId[sheet],
            hidden: !view
          },
          fields: 'hidden'
        }
      })
      return this.addRequests(this.sheet.filter((sheet: any) => !except.includes(sheet)).map(add))
    } else {
      columnOrRow = (type === Column && typeof columnOrRow === 'string' ? getColumnNum(columnOrRow) : columnOrRow) - 1
      add = (sheet: any) => ({
        updateDimensionProperties: {
          range: {
            sheetId: this.sheetId[sheet],
            dimension: type,
            startIndex: columnOrRow,
            endIndex: columnOrRow + count
          },
          properties: {
            hiddenByUser: !view
          },
          fields: 'hiddenByUser'
        }
      })
      return this.addRequests(this.sheet.map(add))
    }
  }

  /**
   * Menyisipkan baris atau kolom baru setelah posisi tertentu dengan opsi inherit format.
   */
  insertAfter(columnOrRow: number|string, type: typeof Column|typeof Row, options: {count?: number, inherit?: boolean} = {}): SpreadsheetManipulation {
    if (notSameWith(type, Column, Row))
      throw Error(localize({ id: `Tipe ${type} tidak valid`, en: `The type ${type} is not valid` }))
    if (isString(columnOrRow))
      if (type === Column)
        columnOrRow = getColumnNum(columnOrRow)
      else throw Error(localize({ id: `Baris ${columnOrRow} tidak valid`, en: `The row ${columnOrRow} is not valid` }))

    const {count = 1, inherit = true} = options,
      add = (sheet: any) => ({
        insertDimension: {
          range: {
            sheetId: this.sheetId[sheet],
            dimension: type,
            startIndex: columnOrRow,
            endIndex: columnOrRow + count
          },
          inheritFromBefore: inherit
        }
      }),
      requests = this.sheet.map(add)
    this.batchUpdate({requests, withoutRetry: true})
    resetCache()
    return this
  }

  move(columnOrRow: number|string, type: typeof Column|typeof Row, to: number|string, options: {sheet?: SheetType, count?: number} = {}) {
    if (notSameWith(type, Column, Row))
      throw Error(localize({ id: `Tipe ${type} tidak valid`, en: `The type ${type} is not valid` }))
    if (isString(columnOrRow))
      if (type === Column)
        columnOrRow = getColumnNum(columnOrRow) - 1
      else throw Error(localize({ id: `Baris ${columnOrRow} tidak valid`, en: `The row ${columnOrRow} is not valid` }))
    if (isString(to))
      if (type === Column)
        to = getColumnNum(to) - 1
      else throw Error(localize({ id: `Baris ${to} tidak valid`, en: `The row ${to} is not valid` }))

    const {sheet = this.sheet, count = 1} = options

    return this
      .addRequests(sheet.map((sheet: any) => ({
        moveDimension: {
          source: {
            sheetId: this.sheetId[sheet],
            dimension: type,
            startIndex: columnOrRow,
            endIndex: columnOrRow + count
          },
          destinationIndex: to
        }
      })))
  }

  /**
   * Menyisipkan cell baru pada range dengan shiftDimension Column atau Row.
   */
  insertCell(range: RawRange, type: typeof Column|typeof Row): SpreadsheetManipulation {
    if (!type)
      throw Error(localize({ id: 'Tipe belum didefinisikan', en: 'The type is not defined' }))
    else if (notSameWith(type, Column, Row))
      throw Error(localize({ id: `Tipe ${type} tidak valid.`, en: `The type ${type} is not valid.` }))
    range = this.processRange(range)

    const requests = range.map(range => ({
      insertRange: {
        range: this.toGridRange(...((range as any).split('!') as [any, any])),
        shiftDimension: type
      }
    }))
    log(requests)
    this.batchUpdate({requests, withoutRetry: true})
    resetCache()
    return this
  }

  /**
   * Menerapkan basic filter pada range berdasarkan kolom dan kriteria tertentu.
   */
  filter(ranges: RawRange, column: ColumnType, criteria: GoogleAppsScript.Sheets.Schema.FilterCriteria, options: {resetFilter?: boolean} = {}): SpreadsheetManipulation {
    const rangeOptions: any = {}
    if (typeof ranges !== 'string') {
      const {headerRow = this.headerRow[this.sheet.join(', ')] ?? 1, isLastHeader = false} = isObject((ranges as any).at(-1))
        ? (ranges as any).at(-1)
        : ranges.every(isArray) && isObject((ranges[0] as any).at(-1))
          ? (ranges[0] as any).at(-1)
          : {} as any
      rangeOptions.headerRow = headerRow
      rangeOptions.isLastHeader = isLastHeader
    }
    ranges = this.processRange(ranges)
    const columnObject = this.sheet.mapToObject((sheet: any) => ({
      [this.sheetId[sheet]]: isTypeOf('string', column) ? this.column(column as any, {
        ...rangeOptions,
        sheet
      }) : column
    }))
    log('Filter\nRange:', ranges)
    const {resetFilter = true} = options,
      gridRanges = ranges.map(range => this.toGridRange(...((range as any).split('!') as [any, any])))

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
            criteria: initArray(columnObject[gridRange.sheetId!]).mapToObject(column => ({
              [column - 1]: criteria
            }))
          }
        }
      }))
    )
    return this
  }

  /**
   * Mengunci range/sheet dengan proteksi, mendukung editors, description, unprotectedRange, dan auto-delete proteksi lama.
   */
  protect(options: { description?: string, editors?: string|string[], deleteOldProtection?: boolean, range?: RawRange, unprotectedRange?: RawRange } = {}): SpreadsheetManipulation {
    const {
      description = '',
      editors = me(),
      deleteOldProtection = true
    } = options
    const addConfig: any = [],
      deleteConfig = KArray.init([])
    /** @type {GoogleAppsScript.Sheets.Schema.Sheet[]} */
    let sheets: any,
      {range = null, unprotectedRange = null}: any = options
    if (range)
      range = this.processRange(range)
    if (unprotectedRange)
      unprotectedRange = this.processRange(unprotectedRange)
    if (!this.sheet && !range)
      return this
    let gridRanges: Record<string, GridRange> | null = null
    if (!isObject(range))
      gridRanges = parse(
        range
          ? (range as any).map((range: any) => ({[range]: this.toGridRange(...(range.split('!') as [any, any]))}))
          : this.sheet.map((sheet: any) => ({[sheet]: {sheetId: this.sheetId[sheet]}}))
      )
    if ((!this.sheet || range) && unprotectedRange)
      unprotectedRange = null
    if (deleteOldProtection) {
      if (!this.deleteProtections)
        this.deleteProtections = this.get({fields: `sheets(properties(title),protectedRanges(protectedRangeId,range))`}).sheets
      sheets = this.deleteProtections
    }

    if (unprotectedRange)
      unprotectedRange = parse<any>(
        this.sheet.map((sheet: any) => ({
          [sheet]: (unprotectedRange as any).filter((range: any) => range.startsWith(sheet + '!')).map((range: any) => this.toGridRange(sheet, range))
        }))
      )

    const protect = (range: any) => {
      if (deleteOldProtection) {
        const targetSheet = sheets.length > 1 ? sheets.find((sheet: any) => sheet.properties.title === (range.includes('!') ? range.split('!')[0] : range)) : sheets[0]
        if (targetSheet?.protectedRanges) {
          const gridRange = gridRanges?.[range] ?? range,
            targetProt = targetSheet.protectedRanges.filter((prot: any) =>
              range.includes('!')
                ? between(gridRange.startRowIndex!, [prot.range.startRowIndex, prot.range.endRowIndex ?? 1e9], gridRange.endRowIndex ?? 1e9, ['<=<', '<<='])
                && between(gridRange.startColumnIndex!, [prot.range.startColumnIndex, prot.range.endColumnIndex ?? 1e9], gridRange.endColumnIndex ?? 1e9, ['<=<', '<<='])
                : Object.keys(prot.range).every(key => key === 'sheetId')
            )
          if (targetProt.length)
            deleteConfig.flatPush(targetProt.map((prot: any) => prot.protectedRangeId))
        }
      }
      const toInput: any = {
        range: gridRanges?.[range] ?? range
      }
      if (description)
        toInput.description = description
      if (editors)
        toInput.editors = {
          users: lazyWrap(editors)
        }
      if (unprotectedRange)
        toInput.unprotectedRanges = unprotectedRange[range]
      addConfig.push(toInput)
      log(localize({ id: 'Mengunci range / sheet', en: 'Locking the range / sheet' }), range)
    }

    (range ?? this.sheet).forEach(protect)

    this.addRequests(
      deleteConfig.map(id => ({
        deleteProtectedRange: {
          protectedRangeId: id
        }
      })),
      addConfig.map((config: any) => ({
        addProtectedRange: {
          protectedRange: config
        }
      }))
    )
    return this
  }

  rangeProtection(description: string, action: typeof Get|typeof Add|typeof Update|typeof Delete, options: {editors?: string[]|number[]} = {}): SpreadsheetManipulation|KArray<GoogleAppsScript.Sheets.Schema.ProtectedRange> {
    let {editors = []}: any = options,
      baseField: ProtectedRangePayload = fields().sheets().protectedRange().id().description(),
      getField = () => {
      if ((action === Delete && editors.length) || action === Add)
        return baseField.editors()
      return match(action, {
        [Get]: baseField.editors().then().properties().title(),
        [Update]: baseField
      })
    },
      prots = this
        .get({fields: getField()})
        .sheets
        .flatMap((sheet: any) => {
          let result = sheet.protectedRanges.filter((prot: any) => description ? prot.description === description : !prot.description)
          if (action === Get)
            result = result.map((prot: any) => {
              prot.sheet = sheet.properties.title
              return prot
            })
          return result
        }),
      getEditors = (protEditors: any) => {
        editors = editors.map((email: any) => typeof email === 'number' ? ct(email) : email)
        switch (action) {
          case Add:
            return protEditors.concat(editors)
          case Update:
            return editors
          case Delete:
            return protEditors.delete(editors)
        }
      },
      getPayload = (prot: any) => action === Delete && !editors.length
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
    return action === Get
      ? initArray(prots)
      : this.addRequests(prots.map(getPayload))
  }

  /**
   * Untuk sementara masih langsung run.
   */
  copyEditorFrom(otherSpreadsheetName: string, options: {asViewer?: boolean} = {}) {
    const {asViewer = false} = options
    syncRoles(getFileIdByName(otherSpreadsheetName) as string, this.spreadsheetId, asViewer)
  }

  /**
   * Mengosongkan nilai pada range menggunakan batchClear via addEmptyValueRequests.
   */
  empty(ranges: RawRange, options: ProcessRangeOptions = {}): SpreadsheetManipulation {
    ranges = this.processRange(ranges, options)
    return this.addEmptyValueRequests(ranges)
  }

  /**
   * Menulis satu nilai ke satu atau banyak range, mendukung function callback untuk dynamic values, dan mendukung multi-range dengan distribusi values otomatis.
   */
  setValues(ranges: RawRange, values: any|any[]|any[][]|any[][][], options: ProcessRangeOptions & {isRaw?: boolean} = {}): SpreadsheetManipulation {
    const isValuesArray = isArray(values),
      isValues2d = isValuesArray && values.every(isArray),
      isRangesAnArray = this.isRangesAnArray(ranges),
      {isRaw = false, ...rest} = options
    if (isRangesAnArray && isTypeOf('string', ...ranges) && isValues2d && ranges.length !== values.length)
      throw Error(localize({ id: 'Jumlah value dan range yang dimasukkan sebagai parameter tidak sama.', en: 'The number of values and ranges given as parameters is not the same.' }))
    ranges = this.processRange(ranges, rest)
    this.addValueRequests(
      ranges.map((range: any, no: number): any => {
        const dsRange = editRange(range as string),
          rowCount = dsRange.rowCount(),
          columnCount = dsRange.columnCount()
        if (typeof values === 'function') {
          const calculatedValues = values((range as any).split('!')[0], dsRange.column({isLetter: true}), dsRange.row()),
            isCalculated2d = isArray(calculatedValues) && calculatedValues.every(isArray)
          return {
            range,
            values: isCalculated2d
              ? calculatedValues
              : repeat(isArray(calculatedValues) ? calculatedValues : repeat(calculatedValues, columnCount), rowCount)
          }
        }
        const payloadParse = (value: any): any => {
          switch (true) {
            case value instanceof DSFormula:
              return value.build()
            case isArray(value):
              return value.map(payloadParse)
            default:
              return value
          }
        }
        values = payloadParse(values)
        return {
          range,
          values: (isValues2d && isRangesAnArray)
            ? values[no]?.every(isArray)
              ? values[no]
              : repeat(values[no], rowCount)
            : isValues2d
              ? values
              : repeat(isValuesArray ? (isRangesAnArray ? wrap(values[no]) : values) : repeat(values, columnCount), rowCount)
        }
      })
    )
    return this
  }

  append(range: SingleRawRange, values: any[][], options: ProcessRangeOptions & {isRaw?: boolean, overwrite?: boolean} = {}): SpreadsheetManipulation | void {
    const {isRaw = false, overwrite = false, ...restOptions} = options
    range = this.processRange(range, restOptions)[0]
    Sheets!.Spreadsheets!.Values!.append({values}, this.spreadsheetId, range, {
      valueInputOption: isRaw ? Raw : UserEntered,
      insertDataOption: overwrite ? Overwrite : InsertRows
    })
  }

  /**
   * Menandai flag untuk auto-grant IMPORTRANGE permission pada saat run dieksekusi.
   */
  grant(range: RawRange|null = null): SpreadsheetManipulation {
    if (range)
      range = this.processRange(range)
    this.customRequests.grant = range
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
  run(...params: any[]): any[] {
    this.deleteInvalidRequest()
    const total = this.requests.length + this.valueRequests.length + this.emptyValueRequests.length
    while (this.emptyValueRequests.length) {
      log(localize({ id: 'Mengeksekusi', en: 'Executing' }), Math.min(this.batch, this.emptyValueRequests.length), 'values clear')
      spreadsheet.Values.batchClear({ranges: this.emptyValueRequests.splice(0, this.batch)}, this.spreadsheetId)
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
              sources = new Set(),
              ranges = this.customRequests.grant

            if (ranges)
              this
                .values(ranges, {sheet: ranges.map((range: any) => range.split('!')[0]).unique()})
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
              url: `https://docs.google.com/spreadsheets/d/${this.spreadsheetId || ss.getId()}/externaldata/addimportrangepermissions?donorDocId=${id}`,
              method: 'post',
              headers: {Authorization: `Bearer ${token}`},
              muteHttpExceptions: true
            }))
            // Eksekusi HTTP request secara massal
            const responses = UrlFetchApp.fetchAll(requests as any)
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
  processRequest(...params: any[]) {
    if (this.withLog)
      log(this.requests)
    while (this.requests.length) {
      log(localize({ id: 'Mengeksekusi', en: 'Executing' }), Math.min(this.batch, this.requests.length), 'request')
      const toExecuteRequests = this.requests.splice(0, this.batch)
      log(localize({ id: 'Kurang', en: 'Remaining:' }), this.requests.length, localize({ id: 'request lagi.', en: 'more request(s).' }))
      this.responses.push(...(this.batchUpdate({requests: toExecuteRequests})?.replies || []))
      if (this.afterRun)
        this.afterRun(this.requests.length, ...params)
    }
    // delete this.cache[`max_${Column}`]
    // delete this.cache[`max_${Row}`]
  }

  /**
   * Menambahkan satu atau banyak request object ke antrian requests setelah di-flat.
   */
  addRequests(...array: Array<GoogleAppsScript.Sheets.Schema.Request | GoogleAppsScript.Sheets.Schema.Request[]>): SpreadsheetManipulation {
    array = array.lazyFlat() as any
    if (array.length)
      this.requests.flatPush(array)
    return this
  }

  /**
   * Menambahkan satu atau banyak value update object ke antrian valueRequests.
   * @internal
   */
  addValueRequests(...array: Array<GoogleAppsScript.Sheets.Schema.BatchUpdateValuesRequest | GoogleAppsScript.Sheets.Schema.BatchUpdateValuesRequest[]>): SpreadsheetManipulation {
    array = array.lazyFlat() as any
    if (array.length)
      this.valueRequests.flatPush(array)
    return this
  }

  /**
   * Menambahkan range string ke antrian emptyValueRequests untuk batchClear.
   * @internal
   */
  addEmptyValueRequests(...array: Array<GoogleAppsScript.Sheets.Schema.BatchClearValuesRequest | GoogleAppsScript.Sheets.Schema.BatchClearValuesRequest[] | any>): SpreadsheetManipulation {
    array = array.lazyFlat() as any
    if (array.length)
      this.emptyValueRequests.flatPush(array)
    return this
  }

  /**
   * Membersihkan request yang tidak valid (empty object atau tipe salah) dari ketiga antrian.
   * @internal
   */
  deleteInvalidRequest() {
    if (this.requests.length)
      this.requests = trim(this.requests.change(req => (isObject(req) && Object.keys(req).length) as boolean), {useJsObject: true})
    if (this.valueRequests.length)
      this.valueRequests = trim(this.valueRequests.change(req => (isObject(req) && Object.keys(req).length) as boolean), {useJsObject: true})
    if (this.emptyValueRequests.length)
      this.emptyValueRequests = trim(this.emptyValueRequests.change(req => isString(req)), {useJsObject: true})
  }

  /**
   * @internal
   */
  processSheet(sheet: SheetType, except: SheetType | null): KArray<string> {
    sheet = initArray(
      isString(sheet as any)
        ? (sheet as string).split(', ')
        : sheet
    ).map(sheet => sheet.toString())
    if (except) {
      if (isString(except))
        except = initArray(except.split(', '))
      sheet = (sheet as any).filter((sheet: any) => !(except as any).includes(sheet))
    }
    return sheet as KArray<string>
  }

  /**
   * Mengonversi RawRange input (array/string/object) menjadi array A1N string lengkap dengan sheet prefix.
   * @internal
   */
  processRange(ranges: RawRange | any, options: ProcessRangeOptions = {}): string[] {
    ranges = lazyWrap(ranges)
    let {
      except = null,
      includeInvalid = false,
      sheet = this.sheet,
      withoutSheet = false
    }: any = options
    sheet = this.processSheet(sheet, except)

    /**
     * TODO: Membuat dinamisasi output berdasarkan tipe input range
     */
    const processString = (range: any) => {
    }

    if (isTypeOf('string', ranges)) {
      if (withoutSheet) return ranges as string[]
      ranges = ranges.map((/** @param {string} range */range: any) => {
        if (isString(range) && /[^A-Z:!\d]/.test(range as string)) {
          const namedRange: GridRange = this.namedRanges()?.find(namedRange => namedRange.name === range)?.range as GridRange
          range = namedRange ? toA1Notation(this.sheetId.getKeyByValue(namedRange.sheetId), namedRange) : '#SKIP#'
        }
        return range
      })
      return sheet.flatMap((sheet: any) =>
        ranges.map((range: any) =>
          range?.includes('!')
            ? range.split('!')[0] === sheet
              ? range
              : range.replace(/^[a-zA-Z1-9]+!/, `${sheet}!`)
            : `${sheet}!${range}`
        )
      )
    } else if (isObject(...ranges)) {
      return sheet.flatMap((sheet: any) =>
        ranges.map((range: any) => ({...range, sheetId: this.sheetId[sheet]}))
      )
    }

    if (!isArray(ranges[0]))
      ranges = wrap(ranges)
    ranges = sheet.flatMap((sheet: any) =>
      ranges.map((/** @type {Object[]} */ range: any) => {
        return typeof range?.[0] === 'number'
          ? [sheet, ...range]
          : range[0] !== sheet
            ? [sheet, ...range.slice(1)]
            : range
      })
    )

    let
      /** @type {KObject<KArray>} */
      headers: any,
      lastRows: any, lastColumns: any
    if (ranges.some((range: any) => isTypeOf('string', range[2], range.at(-1)?.endColumn, {logic: Or}) && initArray([range[2]?.length ?? 1, range.at(-1)?.endColumn?.length ?? 1]).max() > 1)) {
      const cacheKey = `headers_${this.spreadsheetId}_${sheet}_mix_${this.headerRow.filter((key: any) => sheet.includes(key)).map((sheet: any, headerRow: any) => `${sheet}:${headerRow}`).join(',') || ranges[0].at(-1).headerRow || 1}`
      if (!this.cache[cacheKey]) {
        const headerRows = sheet.mapToObject((sheet: any) => ({[sheet]: this.headerRow[sheet] ?? ranges.find((range: any) => range[0] === sheet).at(-1)?.headerRow ?? 1})),
          [startRow, endRow] = headerRows.values().minMax()
        this.cache[cacheKey] =
          this.values([`${startRow}:${endRow}`], {
            fillEmpty: false,
            isAll: startRow !== endRow,
            stack: Vertical,
            sheet,
            assignKeyWith: Sheet
          })
        if (startRow !== endRow)
          this.cache[cacheKey] = this.cache[cacheKey].reEntries((sheet: any, datas: any) => [sheet, initArray(datas[headerRows[sheet] - startRow])])
        if (this.withLog)
          log(this.cache[cacheKey])
      }
      headers = this.cache[cacheKey]
      if (this.withLog)
        log(headers)
    }

    if (ranges.some((range: any) => sameWith(0, range[1], range[2], range.at(-1)?.endRow, range.at(-1)?.endColumn, {
      logic: Or,
      withLog: false
    }))) {
      const key = `max_${sheet}_mix`
      if (!this.cache[key])
        this.cache[key] = this.get({fields: 'sheets.properties(title,gridProperties(rowCount,columnCount))'}).sheets
      lastRows = parse(this.cache[key].map(({properties}: any) => ({[properties.title]: properties.gridProperties.rowCount})))
      lastColumns = parse(this.cache[key].map(({properties}: any) => ({[properties.title]: properties.gridProperties.columnCount})))
    }

    ranges = ranges
      .flatMap((range: any) => {
        if (this.withLog)
          log(range)
        const options = range.at(-1)
        let {
            endColumn = null,
            endRow = null,
            untilLastRow = false,
            isLastHeader = false,
            rowCount = null,
            columnCount = null,
            headerOrder = 1
          } = isObject(options) ? options : {},
          startColumn = range[2]
        if (isAllArray(startColumn, endColumn) && startColumn?.length < endColumn?.length)
          throw Error(localize({ id: `Tidak valid. Jumlah endColumns lebih banyak dari startColumns.`, en: `Not valid. There are more endColumns than startColumns.` }))
        startColumn = lazyWrap(startColumn)
        endColumn = lazyWrap(endColumn)
        /**
         * @param {number|string|KString} column
         * @return {string}
         */
        const process = (column: any, no: any) => {
          if (column instanceof String)
            column = column.toString()
          const startColumnNum = typeof column === 'string'
            ? (isLastHeader
            ? headers?.[range[0]]?.lastIndexOf(column)
            : headers?.[range[0]]?.findIndexInOrder(column, headerOrder)) + 1
            : column || lastColumns[range[0]]
          if (!startColumnNum) {
            log('DEBUG: sheet:', range[0], 'column=', column, 'headers=', headers?.[range[0]], 'startColumnNum=', startColumnNum)
            log('Sheet', range[0], localize({ id: 'tidak memiliki kolom', en: 'has no column' }), column, localize({ id: '. Range dilewati', en: '. The range is skipped' }))
            return `${range[0]}!#SKIP#`
          }
          let startColumn = getColumnLetter(startColumnNum),
            result = `${range[0]}!${startColumn}${range[1] || lastRows[range[0]]}`
          let endColumnLocal = endColumn[no]
          if (endColumnLocal != null) {
            if (endColumnLocal instanceof String)
              endColumnLocal = endColumnLocal.toString()
            const endColumnNum = typeof endColumnLocal === 'string'
              ? (isLastHeader
              ? headers?.[range[0]]?.lastIndexOf(endColumnLocal)
              : headers?.[range[0]]?.findIndexInOrder(endColumnLocal, headerOrder)) + 1
              : endColumnLocal || lastColumns[range[0]]
            if (!endColumnNum) {
              log('Sheet', range[0], localize({ id: 'tidak memiliki kolom', en: 'has no column' }), endColumnLocal, localize({ id: '. Range dilewati', en: '. The range is skipped' }))
              return `${range[0]}!#SKIP#`
            }
            endColumnLocal = getColumnLetter(endColumnNum)
          } else if (columnCount)
            endColumnLocal = getColumnLetter(startColumnNum + columnCount - 1)
          if (untilLastRow || endColumnLocal || endRow || rowCount)
            result += `:${endColumnLocal || startColumn}${!untilLastRow ? rowCount ? (range[1] + rowCount - 1) : endRow ?? range[1] ?? lastRows[range[0]] : ''}`
          if (this.withLog)
            log(result)
          return result
        }
        return startColumn.map(process)
      })

    if (!includeInvalid)
      ranges = ranges.change((range: any) => !range.endsWith('#SKIP#'))

    return withoutSheet ? unique(ranges.map((range: any) => range.split('!')[1])) : ranges
  }

  /**
   * Validator helper yang mengecek apakah input ranges berformat array multi-range.
   * @internal
   */
  isRangesAnArray(ranges: RawRange): boolean {
    return isArray(ranges) && (isTypeOf('string', ...ranges) || isAllArray(...ranges) || isObject(...ranges) || isArray(ranges[1]))
  }

  /**
   * Mengonversi sheet name + range menjadi objek GridRange menggunakan editRange().toGrid().
   */
  toGridRange(sheet: string, range: RawRange): GridRange {
    let sheetName = sheet, sheetId = sheet
    if (isString(sheetName))
      sheetId = this.sheetId[sheet]
    else
      sheetName = this.sheetId.getKeyByValue(sheet)
    if (!isString(range))
      range = this.processRange(range, {sheet: sheetName})[0]
    return editRange(range).toGrid(sheetId as any)
  }

  // toDimensionRange(sheet, column, type,)

  /**
   * Menyimpan nomor header row untuk sheet pertama yang terseleksi ke cache.
   */
  setHeaderRow(headerRow: number): SpreadsheetManipulation {
    this.sheet.iterate((sheet: any) => this.headerRow[sheet] = headerRow)
    return this
  }

  batchUpdate(options: {requests?: GoogleAppsScript.Sheets.Schema.Request[], spreadsheetId?: string|null, attempts?: number, withoutRetry?: boolean} & GoogleAppsScript.Sheets.Schema.BatchUpdateSpreadsheetRequest = {}): GoogleAppsScript.Sheets.Schema.BatchUpdateSpreadsheetResponse {
    const {requests = [], attempts = 3, withoutRetry = this.withoutRetry, ...optionsForAPI} = options
    if (this.withLog)
      log(requests)
    if (requests.length)
      return retry(() => spreadsheet.batchUpdate({requests, ...optionsForAPI}, this.spreadsheetId), {
        attempts: withoutRetry ? 1 : attempts,
        withReturnValue: true
      })
    else
      throw Error(localize({ id: 'Tidak ada request yang dikirim. Objek \'requests\' kosong', en: 'No request was sent. The \'requests\' object is empty' }))
  }
}

/**
 * Membuat instans class SpreadsheetManipulation
 */
export function createRequest(spreadsheetIdOrTitle: string|null = null, sheet: SheetType | null = null, options: SpreadsheetManipulationOptions = {}): SpreadsheetManipulation {
  return new SpreadsheetManipulation(spreadsheetIdOrTitle, sheet, options)
}

/** Helper */

export function isSheetProtection(gridRange: GoogleAppsScript.Sheets.Schema.GridRange) {
  const keys = ['startRowIndex', 'startColumnIndex', 'endRowIndex', 'endColumnIndex']
  return keys.every(key => !(key in gridRange))
}

export const spreadsheet: GoogleAppsScript.Sheets.Collection.SpreadsheetsCollection | any = Sheets!.Spreadsheets!
