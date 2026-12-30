export function me(): string { return Session.getActiveUser().getEmail() }

/**
 * ID spreadsheet tempat script terpasang atau dibuka (`SpreadsheetApp.getActiveSpreadsheet().getId()`).
 * @internal
 */
export function activeSpreadsheetId(): string { return SpreadsheetApp.getActiveSpreadsheet().getId() }
