import type { KArray, KObject } from '@jund-fauz/j-kompact'
import type {
  AsFormatted, AsFormula, AsUnformatted, Center, Header, Horizontal, Left, PasteConditionalFormatting, PasteDataValidation, PasteFormat, PasteFormula, PasteNoBorders, PasteNormal, PasteValues, Range, RangeAndSheet, Right, Sheet, Vertical
} from './Z Type.ts'

export type ColumnType = string | number | string[] | number[]
export type SingleRawRange = [number, ColumnType, RangeOptions?] | string
export type RawRange = SingleRawRange | SingleRawRange[]
export type PasteType = typeof PasteNormal | typeof PasteValues | typeof PasteFormula | typeof PasteFormat | typeof PasteDataValidation | typeof PasteConditionalFormatting | typeof PasteNoBorders
export type ValueRenderOption = typeof AsFormatted | typeof AsUnformatted | typeof AsFormula
export type Stack = typeof Horizontal | typeof Vertical
export type HorizontalAlignment = typeof Left | typeof Center | typeof Right
export type SheetType = string | number | string[] | number[] | KArray<string | number>

export type CustomRequest = {
  grant?: KArray<string> | null
}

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
