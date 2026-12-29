/**
 * The cache of the running script (also kept in the script cache).
 */
export type GlobalCache = {
  /** `<spreadsheetId>_<sheet>_<headerRow>` -> the header row */
  headers: Record<string, string[]>,
  /** Folder path -> folder id */
  folderIds: Record<string, string>,
  /** Folder path + file name -> file id */
  fileIds: Record<string, string>,
  /** Spreadsheet id -> sheet name -> sheet id */
  sheetIds: Record<string, Record<string, number>>
}
