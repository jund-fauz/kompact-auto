/**
 * Cache script yang sedang berjalan (juga disimpan di script cache).
 */
export type GlobalCache = {
  /** `<spreadsheetId>_<sheet>_<headerRow>` -> baris header */
  headers: Record<string, string[]>,
  /** Path folder -> ID folder */
  folderIds: Record<string, string>,
  /** Path folder + nama file -> ID file */
  fileIds: Record<string, string>,
  /** ID spreadsheet -> nama sheet -> ID sheet */
  sheetIds: Record<string, Record<string, number>>
}
