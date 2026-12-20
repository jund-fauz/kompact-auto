// Internal Use
// noinspection JSValidateJSDoc,ES6ConvertVarToLetConst
// array, object, kArray, kObject, Monthly, Ascending, Descending, And and Or come from j-kompact (Type.ts)

export const CacheType = Object.freeze({
  Header: 'headers',
  SheetIds: 'sheetIds',
  FolderIds: 'folderIds',
  FileIds: 'fileIds'
})

// External Use
export const ui = (): GoogleAppsScript.Base.Ui => SpreadsheetApp.getUi()

export const Button = () => ui().Button

export const ButtonSet = () => ui().ButtonSet

export const {RANGE: RangeProt, SHEET: SheetProt} = SpreadsheetApp.ProtectionType
export const {GOOGLE_SHEETS: Spreadsheet, FOLDER: Folder} = MimeType

/** Sheet Type for Request Builder */
export const Daily = 'DAILY'
export const DailyHelper = 'DAILY_HELPER'
export const Active = 'ACTIVE'
export const All = 'ALL'

export const Horizontal = 'horizontal'
export const Vertical = 'vertical'

export const Left = 'LEFT'
export const Center = 'CENTER'
export const Right = 'RIGHT'

export const Sheet = 'SHEET'
export const Row = 'ROWS'
export const Column = 'COLUMNS'
export const Protection = 'PROTECTION'
export const Filter = 'FILTER'
export const Header = 'HEADER'
export const Range = 'RANGE'
export const RangeAndSheet = `${Range}&${Sheet}`

export const NotEmpty = '#NOT_EMPTY#'

/** Color Type */
export const Text = 'TEXT'
export const Background = 'BACKGROUND'

/** Conditional Formatting */
export const BooleanRule = 'booleanRule'
export const GradientRule = 'gradientRule'

/**
 * @enum {RegExp}
 */
export const Regex = Object.freeze({
  Daily: /^([1-9]|[12][0-9]|3[01])$/,
  ColumnLetter: {
    WithNumber: /^[A-Z]+\d+/,
    WithoutNumber: /^[A-Z]+/
  },
  RowNumber: /[0-9]+$/,
  Importrange: {
    SpreadsheetId: /(IMPORTRANGE\s*\(\s*["'])([^"']*)(["']\s*,)/gi,
    Range: /(IMPORTRANGE\s*\(\s*["'][^"']*["']\s*,\s*["'])([^"']*)(["']\s*\))/gi
  },
  Invoice: /^[a-zA-Z]+[-_]\d+/,
  AllCharacterWithoutFormula: '(?s)^[^=].*'
})

/** #Sheets API */

/** ValueRenderOption */
export const AsFormatted = 'FORMATTED_VALUE'
export const AsUnformatted = 'UNFORMATTED_VALUE'
export const AsFormula = 'FORMULA'

/** ValueInputOption */
export const Raw = 'RAW'
export const UserEntered = 'USER_ENTERED'

/** InsertDataOption */
export const InsertRows = 'INSERT_ROWS'
export const Overwrite = 'OVERWRITE'

/** PasteType */
export const PasteValues = 'PASTE_VALUES'
export const PasteNormal = 'PASTE_NORMAL'
export const PasteFormat = 'PASTE_FORMAT'
export const PasteFormula = 'PASTE_FORMULA'
export const PasteDataValidation = 'PASTE_DATA_VALIDATION'
export const PasteConditionalFormatting = 'PASTE_CONDITIONAL_FORMATTING'
export const PasteNoBorders = 'PASTE_NO_BORDERS'

/** MergeType */
export const MergeAll = 'MERGE_ALL'
export const MergeVertically = 'MERGE_COLUMNS'
export const MergeHorizontally = 'MERGE_ROWS'

export const White = {
  red: 1,
  green: 1,
  blue: 1
}

/** Filter Condition */
export const DateBefore = 'DATE_BEFORE'
export const DateAfter = 'DATE_AFTER'
export const DateOnOrBefore = 'DATE_ON_OR_BEFORE'
export const DateOnOrAfter = 'DATE_ON_OR_AFTER'
export const DateEq = 'DATE_EQ'
export const DateNotEq = 'DATE_NOT_EQ'
export const DateBetween = 'DATE_BETWEEN'
export const DateNotBetween = 'DATE_NOT_BETWEEN'
export const NumberGreater = 'NUMBER_GREATER'
export const NumberGreaterThanOrEqual = 'NUMBER_GREATER_THAN_OR_EQUAL'
export const NumberLess = 'NUMBER_LESS'
export const NumberLessThanOrEqual = 'NUMBER_LESS_THAN_OR_EQUAL'
export const NumberEq = 'NUMBER_EQ'
export const NumberNotEq = 'NUMBER_NOT_EQ'
export const NumberBetween = 'NUMBER_BETWEEN'
export const NumberNotBetween = 'NUMBER_NOT_BETWEEN'
export const TextContains = 'TEXT_CONTAINS'
export const TextNotContains = 'TEXT_NOT_CONTAINS'
export const TextStartsWith = 'TEXT_STARTS_WITH'
export const TextEndsWith = 'TEXT_ENDS_WITH'
export const TextEq = 'TEXT_EQ'
export const TextIsValidEmail = 'TEXT_IS_VALID_EMAIL'
export const TextIsValidUrl = 'TEXT_IS_VALID_URL'
export const Blank = 'BLANK'
export const NotBlank = 'NOT_BLANK'
export const DateIsValid = 'DATE_IS_VALID'
export const BooleanExpression = 'BOOLEAN_EXPRESSION'
export const OneOfList = 'ONE_OF_LIST'
export const OneOfRange = 'ONE_OF_RANGE'
export const NotOneOfList = 'NOT_ONE_OF_LIST'
export const NotOneOfRange = 'NOT_ONE_OF_RANGE'
export const CustomFormula = 'CUSTOM_FORMULA'

/** Relative Date Condition */
export const Tomorrow = 'TOMORROW'
export const Today = 'TODAY'
export const Yesterday = 'YESTERDAY'
export const PastWeek = 'PAST_WEEK'
export const PastMonth = 'PAST_MONTH'
export const PastYear = 'PAST_YEAR'

/** Spreadsheet Value */
export const InvalidValues = ['#REF', '#ERROR!', 'Loading...', '#VALUE!']

/** Action */
export const Get = 'Get'
export const Add = 'Add'
export const Update = 'Update'
export const Delete = 'Delete'
