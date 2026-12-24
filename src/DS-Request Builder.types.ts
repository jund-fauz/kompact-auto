import type { SheetsV4 } from '@jund-fauz/google-apps-script-types'
import type { KArray, KObject, KString } from '@jund-fauz/j-kompact'
import type {
  AsFormatted, AsFormula, AsUnformatted, Center, Header, Horizontal, Left, PasteConditionalFormatting, PasteDataValidation, PasteFormat, PasteFormula, PasteNoBorders, PasteNormal, PasteValues, Range, RangeAndSheet, Right, Sheet, Vertical
} from './Z Type.ts'
import type { GridRange } from './DS-Range.types.ts'

export type RawRange = [number, ColumnType, RangeOptions?]
export type RawRangeWithSheet = [string, number, ColumnType, RangeOptions?]
export type SingleRange = RawRange | string | GridRange
export type RangeType = SingleRange | SingleRange[]
export type PasteType = typeof PasteNormal | typeof PasteValues | typeof PasteFormula | typeof PasteFormat | typeof PasteDataValidation | typeof PasteConditionalFormatting | typeof PasteNoBorders
export type ValueRenderOption = typeof AsFormatted | typeof AsUnformatted | typeof AsFormula
export type Stack = typeof Horizontal | typeof Vertical
export type HorizontalAlignment = typeof Left | typeof Center | typeof Right
export type SingleColumnType = string | number | KString
export type ColumnType = SingleColumnType | Array<SingleColumnType>
export type SingleSheetType = string | number | KString
export type SheetType = SingleSheetType | Array<SingleSheetType> | KArray<SingleSheetType>

export type CustomRequest = {
  grant?: KArray<string> | null
}

export type RangeOptions = {
  endColumn?: SingleColumnType,
  endRow?: number,
  untilLastRow?: boolean,
  isLastHeader?: boolean,
  rowCount?: number,
  columnCount?: number,
  headerRow?: number,
  headerOrder?: number
}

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
  requests?: KArray<SheetsV4.Request>,
  valueRequests?: KArray<SheetsV4.ValueRange>,
  customRequests?: any,
  except?: SheetType,
  batch?: number,
  withoutRetry?: boolean,
  afterRun?: Function,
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
