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
/** Hasil `processRange()`: notasi A1, atau object `GridRange` kalau inputnya memang itu. */
export type ProcessedRange<Input> = Input extends RangeType ? KArray<string> : KArray<GridRange>
export type PasteType = typeof PasteNormal | typeof PasteValues | typeof PasteFormula | typeof PasteFormat | typeof PasteDataValidation | typeof PasteConditionalFormatting | typeof PasteNoBorders
export type ValueRenderOption = typeof AsFormatted | typeof AsUnformatted | typeof AsFormula
export type Stack = typeof Horizontal | typeof Vertical
export type HorizontalAlignment = typeof Left | typeof Center | typeof Right
export type SingleColumnType = string | number | KString
export type ColumnType = SingleColumnType | Array<SingleColumnType>
export type SingleSheetType = string | number | KString
export type SheetType = SingleSheetType | Array<SingleSheetType> | KArray<SingleSheetType>

/** Cell yang dibaca Sheets API. */
export type CellValue = string | number | boolean
/** Cell yang ditulis: `null` membiarkan cell-nya apa adanya. */
export type CellInput = CellValue | null | KString | DSFormula
/** Range `SpreadsheetApp` yang nilainya dibaca. */
export type CellReader = { getValue: () => CellValue | Date }

/** `ValueRange` yang dibaca Sheets API. */
export type ValueRead = Omit<SheetsV4.ValueRange, 'values'> & { values?: CellValue[][] }
/** `ValueRange` yang ditulis. */
export type ValueUpdate = Omit<SheetsV4.ValueRange, 'values'> & { values?: CellInput[][] }

/** Parameter `Values.get()` dan `Values.batchGet()`. */
export type ValuesQuery = {
  valueRenderOption?: ValueRenderOption,
  majorDimension?: 'ROWS' | 'COLUMNS',
  dateTimeRenderOption?: 'SERIAL_NUMBER' | 'FORMATTED_STRING'
}

/** Method advanced service `Sheets.Spreadsheets` yang dipakai di sini. */
export type SpreadsheetsService = {
  get: (spreadsheetId: string, options?: GetRequest) => SheetsV4.Spreadsheet,
  batchUpdate: (resource: SheetsV4.BatchUpdateSpreadsheetRequest, spreadsheetId: string) => SheetsV4.BatchUpdateSpreadsheetResponse,
  Sheets: {
    copyTo: (resource: { destinationSpreadsheetId: string }, spreadsheetId: string, sheetId: number) => { sheetId: number, title: string }
  },
  Values: {
    get: (spreadsheetId: string, range: string, options?: ValuesQuery) => ValueRead,
    batchGet: (spreadsheetId: string, options: ValuesQuery & { ranges: string[] }) => { valueRanges?: ValueRead[] },
    batchUpdate: (resource: { data: ValueUpdate[], valueInputOption: string }, spreadsheetId: string) => SheetsV4.BatchUpdateValuesResponse,
    batchClear: (resource: { ranges: string[] }, spreadsheetId: string) => SheetsV4.BatchClearValuesResponse,
    append: (resource: ValueUpdate, spreadsheetId: string, range: string, options: { valueInputOption: string, insertDataOption: string }) => SheetsV4.AppendValuesResponse
  }
}

/** Dipanggil sekali untuk setiap range yang sudah diproses. `column` bernilai `undefined` kalau range-nya tidak punya kolom (`'2:2'`). */
export type ValuesCallback = (sheet: string, column: string | undefined, row: number) => CellInput | CellInput[] | CellInput[][]
/** `values` di `setValues()`: satu nilai, satu baris, array 2D, satu item per range, atau function. */
export type ValuesInput = CellInput | CellInput[] | Array<CellInput | CellInput[] | CellInput[][]> | ValuesCallback

/** Nama baru di `duplicateSheet()` dan `renameSheet()`: satu nama untuk satu sheet terpilih, atau function yang dipanggil untuk setiap sheet terpilih. */
export type NewSheetName = string | ((sheet: string) => string)

/** Type sebuah opsi: `undefined` kalau opsinya tidak ada. */
export type OptionOf<Options, Key> = Key extends keyof Options ? Options[Key] : undefined

export type CustomRequest = {
  grant?: KArray<string> | null
}

export type RangeOptions = {
  /** Kolom akhir: nomor (`0`: kolom terakhir) atau nama header (default: sama dengan kolom awal) */
  endColumn?: SingleColumnType,
  /** Baris akhir (default: sama dengan baris awal) */
  endRow?: number,
  /** `true`: sampai baris terakhir (`B2:E`); error bersama `untilLastColumn` (default `false`) */
  untilLastRow?: boolean,
  /** `true`: sampai kolom terakhir (`B2:4`); error bersama `untilLastRow` (default `false`) */
  untilLastColumn?: boolean,
  /** `true`: nama header berarti kolom terakhir dengan nama itu (default `false`) */
  isLastHeader?: boolean,
  /** Jumlah baris, menggantikan `endRow` (default: tidak dipakai) */
  rowCount?: number,
  /** Jumlah kolom, hanya tanpa `endColumn` (default: tidak dipakai) */
  columnCount?: number,
  /** Baris tempat nama header dicari, kalau sheet itu belum punya baris header sendiri (default `1`) */
  headerRow?: number,
  /** Nama header berarti kolom ke-n dengan nama itu (default `1`) */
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

/** Cell dari satu range: daftar rata, atau baris dengan `isAll`. */
export type ValuesList<T, IsAll> = IsAll extends true ? KArray<T[]> : KArray<T>
/** Cell yang dibaca `values()`: daftar, atau `KObject` dengan `assignKeyWith`. */
export type ValuesData<T, IsAll, AssignKeyWith> = AssignKeyWith extends typeof Header
  ? KObject<T | T[]>
  : AssignKeyWith extends string ? KObject<ValuesList<T, IsAll>> : ValuesList<T, IsAll>
/** Hasil `values()`: `KObject` `{ values, rows }` dengan `notFiltered` dan `withRows`. */
export type ValuesResult<T, Options> = Options extends { notFiltered: true, withRows: true }
  ? KObject<ValuesData<T, OptionOf<Options, 'isAll'>, OptionOf<Options, 'assignKeyWith'>> | KArray<[number, number]>>
  : ValuesData<T, OptionOf<Options, 'isAll'>, OptionOf<Options, 'assignKeyWith'>>

/** Dipanggil setiap selesai satu kelompok request, dengan jumlah request yang tersisa, lalu argumen `run()`. */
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

/** Kolom mana yang dimaksud sebuah nama header, di method yang menerima kolom. Tidak dipakai untuk nomor kolom. */
export type HeaderPosition = {
  /** Baris tempat nama header dicari (default: baris header sheet itu, kalau tidak ada `1`) */
  headerRow?: number,
  /** Kolom ke-n dengan nama itu (default `1`) */
  headerOrder?: number,
  /** `true`: kolom terakhir dengan nama itu, `headerOrder` tidak dipakai (default `false`) */
  isLastHeader?: boolean
}

export type HeaderOptions = {
  headerRow?: number,
  unshiftCounts?: number,
  sheet?: SingleSheetType
}

/** Satu nama menghasilkan satu kolom, beberapa nama menghasilkan array, dan `withHeader` menghasilkan `KObject` header -> kolom. */
export type ColumnResult<Name, Options> = OptionOf<Options, 'withHeader'> extends true
  ? KObject<ColumnNotation<OptionOf<Options, 'isLetter'>>>
  : Name extends string
    ? 'lastHeaders' extends keyof Options
      ? ColumnNotation<OptionOf<Options, 'isLetter'>> | Array<ColumnNotation<OptionOf<Options, 'isLetter'>>>
      : ColumnNotation<OptionOf<Options, 'isLetter'>>
    : ColumnNotation<OptionOf<Options, 'isLetter'>> | Array<ColumnNotation<OptionOf<Options, 'isLetter'>>>

/** `max()` hanya menghasilkan huruf untuk kolom dengan `isLetter`. */
export type MaxResult<Type, IsLetter> = Type extends typeof Column ? ColumnNotation<IsLetter> : number

export type GetOptions = {
  ranges?: RangeType | null,
  sheet?: SheetType | null,
  fields?: string | PayloadBuilder,
  includeGridData?: boolean
}

/** Opsi yang dikirim ke `Sheets.Spreadsheets.get()`. */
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

/** Kolom berupa angka (`ColumnInNumber` bernilai `true`) atau huruf. */
export type SelectedColumn<ColumnInNumber> = ColumnInNumber extends true ? number : string

export type SelectedItem<ColumnInNumber> = {
  sheet: string,
  range: string,
  column: SelectedColumn<ColumnInNumber>,
  row: number,
  value: CellValue | Date
}

/** Proteksi beserta nama sheet-nya. */
export type SheetProtection = SheetsV4.ProtectedRange & { sheet?: string }
/** `rangeProtection()` mengembalikan daftar proteksi dengan `Get`, selain itu object-nya sendiri. */
export type ProtectionResult<Action> = Action extends typeof Get ? KArray<SheetProtection> : SpreadsheetManipulation

/** Yang disimpan `SpreadsheetManipulation` supaya cukup dibaca sekali. */
export type ManipulationCache = {
  activeSheet?: GoogleAppsScript.Spreadsheet.Sheet,
  timezone?: string,
  namedRanges?: SheetsV4.NamedRange[],
  /** Nama sheet -> jumlah kolom */
  max_COLUMNS?: KObject<number>,
  /** Nama sheet -> jumlah baris */
  max_ROWS?: KObject<number>,
  /** Dari `processRange()`: nama sheet -> baris header */
  [headersKey: `headers_${string}`]: KObject<KArray<string>>,
  /** Dari `processRange()`: sheet beserta ukuran grid-nya */
  [sizesKey: `max_${string}_mix`]: SheetsV4.Sheet[]
}
