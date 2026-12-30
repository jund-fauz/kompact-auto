import type { SheetsV4 } from '@jund-fauz/google-apps-script-types'
import type { KArray, KObject, KString } from '@jund-fauz/j-kompact'
import type {
  AsFormatted, AsFormula, AsUnformatted, Center, Column, Get, Header, Horizontal, Left, PasteConditionalFormatting, PasteDataValidation, PasteFormat, PasteFormula, PasteNoBorders, PasteNormal, PasteValues, Range, RangeAndSheet, Right, Sheet, Vertical
} from './Z Type.ts'
import type { PayloadBuilder } from './DS-Payload.types.ts'
import type { ColumnNotation, GridRange } from './DS-Range.types.ts'
import type { DSFormula } from './DS-Formula.ts'
import type { SpreadsheetManipulation } from './DS-Request Builder.ts'

export type RawRange = [number, ColumnType, RangeOptions?]
export type RawRangeWithSheet = [string, number, ColumnType, RangeOptions?]
export type SingleRange = RawRange | string
export type RangeType = SingleRange | SingleRange[]
/** What `processRange()` gives: A1 notations, or `GridRange` objects when it gets them. */
export type ProcessedRange<Input> = Input extends RangeType ? KArray<string> : KArray<GridRange>
export type PasteType = typeof PasteNormal | typeof PasteValues | typeof PasteFormula | typeof PasteFormat | typeof PasteDataValidation | typeof PasteConditionalFormatting | typeof PasteNoBorders
export type ValueRenderOption = typeof AsFormatted | typeof AsUnformatted | typeof AsFormula
export type Stack = typeof Horizontal | typeof Vertical
export type HorizontalAlignment = typeof Left | typeof Center | typeof Right
export type SingleColumnType = string | number | KString
export type ColumnType = SingleColumnType | Array<SingleColumnType>
export type SingleSheetType = string | number | KString
export type SheetType = SingleSheetType | Array<SingleSheetType> | KArray<SingleSheetType>

/** A cell read by the Sheets API. */
export type CellValue = string | number | boolean
/** A cell to write: `null` leaves the cell as it is. */
export type CellInput = CellValue | null | KString | DSFormula
/** A range of `SpreadsheetApp` whose value is read. */
export type CellReader = { getValue: () => CellValue | Date }

/** A `ValueRange` read by the Sheets API. */
export type ValueRead = Omit<SheetsV4.ValueRange, 'values'> & { values?: CellValue[][] }
/** A `ValueRange` to write. */
export type ValueUpdate = Omit<SheetsV4.ValueRange, 'values'> & { values?: CellInput[][] }

/** The query of `Values.get()` and `Values.batchGet()`. */
export type ValuesQuery = {
  valueRenderOption?: ValueRenderOption,
  majorDimension?: 'ROWS' | 'COLUMNS',
  dateTimeRenderOption?: 'SERIAL_NUMBER' | 'FORMATTED_STRING'
}

/** The methods of the advanced service `Sheets.Spreadsheets` used here. */
export type SpreadsheetsService = {
  get: (spreadsheetId: string, options?: GetRequest) => SheetsV4.Spreadsheet,
  batchUpdate: (resource: SheetsV4.BatchUpdateSpreadsheetRequest, spreadsheetId: string) => SheetsV4.BatchUpdateSpreadsheetResponse,
  Sheets: {
    copyTo: (resource: { destinationSpreadsheetId: string }, spreadsheetId: string, sheetId: number) => { sheetId: number }
  },
  Values: {
    get: (spreadsheetId: string, range: string, options?: ValuesQuery) => ValueRead,
    batchGet: (spreadsheetId: string, options: ValuesQuery & { ranges: string[] }) => { valueRanges?: ValueRead[] },
    batchUpdate: (resource: { data: ValueUpdate[], valueInputOption: string }, spreadsheetId: string) => SheetsV4.BatchUpdateValuesResponse,
    batchClear: (resource: { ranges: string[] }, spreadsheetId: string) => SheetsV4.BatchClearValuesResponse,
    append: (resource: ValueUpdate, spreadsheetId: string, range: string, options: { valueInputOption: string, insertDataOption: string }) => SheetsV4.AppendValuesResponse
  }
}

/** Called once per resolved range. `column` is `undefined` when the range has no column (`'2:2'`). */
export type ValuesCallback = (sheet: string, column: string | undefined, row: number) => CellInput | CellInput[] | CellInput[][]
/** The `values` of `setValues()`: one value, a row, a 2D array, one item per range, or a function. */
export type ValuesInput = CellInput | CellInput[] | Array<CellInput | CellInput[] | CellInput[][]> | ValuesCallback

/** The type of an option: `undefined` when the options do not have it. */
export type OptionOf<Options, Key> = Key extends keyof Options ? Options[Key] : undefined

export type CustomRequest = {
  grant?: KArray<string> | null
}

export type RangeOptions = {
  endColumn?: SingleColumnType,
  endRow?: number,
  untilLastRow?: boolean,
  untilLastColumn?: boolean,
  isLastHeader?: boolean,
  rowCount?: number,
  columnCount?: number,
  headerRow?: number,
  headerOrder?: number
}

export type ValuesOption = {
  isAll?: boolean,
  notFiltered?: boolean,
  filterViewName?: string | null,
  withRows?: boolean,
  dateFormat?: string,
  stack?: Stack,
  vro?: ValueRenderOption,
  fillEmpty?: boolean,
  assignKeyWith?: typeof Sheet | typeof Header | typeof Range | typeof RangeAndSheet | null,
  sheet?: SheetType,
  majorDimension?: 'ROWS' | 'COLUMNS',
  dateTimeRenderOption?: 'SERIAL_NUMBER' | 'FORMATTED_STRING'
}

export type ValueOptions = {
  vro?: ValueRenderOption,
  sheet?: string,
  majorDimension?: 'ROWS' | 'COLUMNS',
  dateTimeRenderOption?: 'SERIAL_NUMBER' | 'FORMATTED_STRING'
}

/** The cells of one range: a flat list, or rows with `isAll`. */
export type ValuesList<T, IsAll> = IsAll extends true ? KArray<T[]> : KArray<T>
/** The cells read by `values()`: a list, or a `KObject` with `assignKeyWith`. */
export type ValuesData<T, IsAll, AssignKeyWith> = AssignKeyWith extends typeof Header
  ? KObject<T | T[]>
  : AssignKeyWith extends string ? KObject<ValuesList<T, IsAll>> : ValuesList<T, IsAll>
/** The result of `values()`: a `KObject` `{ values, rows }` with `notFiltered` and `withRows`. */
export type ValuesResult<T, Options> = Options extends { notFiltered: true, withRows: true }
  ? KObject<ValuesData<T, OptionOf<Options, 'isAll'>, OptionOf<Options, 'assignKeyWith'>> | KArray<[number, number]>>
  : ValuesData<T, OptionOf<Options, 'isAll'>, OptionOf<Options, 'assignKeyWith'>>

/** Called after every batch of requests, with the number of requests left, then the arguments of `run()`. */
export type AfterRun = (remaining: number, ...params: unknown[]) => void

export type SpreadsheetManipulationOptions = {
  requests?: KArray<SheetsV4.Request>,
  valueRequests?: KArray<ValueUpdate>,
  customRequests?: CustomRequest,
  except?: SheetType,
  batch?: number,
  withoutRetry?: boolean,
  afterRun?: AfterRun,
  withLog?: boolean,
  headerRow?: Record<string, number> | KObject<number>
}

export type ProcessRangeOptions = {
  except?: SheetType | null,
  includeInvalid?: boolean,
  sheet?: SheetType,
  withoutSheet?: boolean
}

export type FindOptions = {
  matchEntire?: boolean,
  matchCase?: boolean,
  regex?: boolean,
  includeFormula?: boolean
}

export type ColumnOptions = {
  headerRow?: number,
  isLastHeader?: boolean,
  lastHeaders?: string | string[],
  isLetter?: boolean,
  unshiftCounts?: number,
  assignKeyWith?: typeof Sheet | typeof Header | typeof Range | typeof RangeAndSheet,
  withHeader?: boolean,
  prefix?: string,
  lastHeaderPrefix?: string,
  sheet?: SingleSheetType,
  headerOrder?: number
}

export type HeaderOptions = {
  headerRow?: number,
  unshiftCounts?: number,
  sheet?: SingleSheetType
}

/** One name gives one column, many names give an array, and `withHeader` gives a `KObject` of header -> column. */
export type ColumnResult<Name, Options> = OptionOf<Options, 'withHeader'> extends true
  ? KObject<ColumnNotation<OptionOf<Options, 'isLetter'>>>
  : Name extends string
    ? 'lastHeaders' extends keyof Options
      ? ColumnNotation<OptionOf<Options, 'isLetter'>> | Array<ColumnNotation<OptionOf<Options, 'isLetter'>>>
      : ColumnNotation<OptionOf<Options, 'isLetter'>>
    : ColumnNotation<OptionOf<Options, 'isLetter'>> | Array<ColumnNotation<OptionOf<Options, 'isLetter'>>>

/** `max()` gives a letter only for a column with `isLetter`. */
export type MaxResult<Type, IsLetter> = Type extends typeof Column ? ColumnNotation<IsLetter> : number

export type GetOptions = {
  ranges?: RangeType | null,
  sheet?: SheetType | null,
  fields?: string | PayloadBuilder,
  includeGridData?: boolean
}

/** The options sent to `Sheets.Spreadsheets.get()`. */
export type GetRequest = {
  ranges?: string[],
  fields?: string | PayloadBuilder,
  includeGridData?: boolean
}

export type DeleteOptions = {
  include?: SheetType | null,
  except?: SheetType | null,
  number?: number | number[] | null,
  key?: string | null,
  range?: RangeType | null
}

export type CopyPasteOptions = {
  pasteType?: PasteType,
  sourceSheet?: string,
  targetSheet?: SheetType,
  targetRange?: RangeType | null
}

export type SelectedItems = {
  sheet: string,
  range: string,
  startColumn: string,
  endColumn: string,
  startRow: number,
  endRow: number,
  value: CellValue | Date
}

/** A column as a number (`ColumnInNumber` is `true`) or as a letter. */
export type SelectedColumn<ColumnInNumber> = ColumnInNumber extends true ? number : string

export type SelectedItem<ColumnInNumber> = {
  sheet: string,
  range: string,
  column: SelectedColumn<ColumnInNumber>,
  row: number,
  value: CellValue | Date
}

/** A protected range with the title of its sheet. */
export type SheetProtection = SheetsV4.ProtectedRange & { sheet?: string }
/** `rangeProtection()` gives the protections with `Get`, else the object itself. */
export type ProtectionResult<Action> = Action extends typeof Get ? KArray<SheetProtection> : SpreadsheetManipulation

/** What a `SpreadsheetManipulation` keeps, so it is read once. */
export type ManipulationCache = {
  activeSheet?: GoogleAppsScript.Spreadsheet.Sheet,
  timezone?: string,
  namedRanges?: SheetsV4.NamedRange[],
  /** Sheet name -> number of columns */
  max_COLUMNS?: KObject<number>,
  /** Sheet name -> number of rows */
  max_ROWS?: KObject<number>,
  /** From `processRange()`: sheet name -> header row */
  [headersKey: `headers_${string}`]: KObject<KArray<string>>,
  /** From `processRange()`: the sheets with their grid size */
  [sizesKey: `max_${string}_mix`]: SheetsV4.Sheet[]
}
