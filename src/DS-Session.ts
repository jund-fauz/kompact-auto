export function me(): string { return Session.getActiveUser().getEmail() }

/**
 * The ID of the spreadsheet the script is bound to or opened from (`SpreadsheetApp.getActiveSpreadsheet().getId()`).
 * @internal
 */
export function activeSpreadsheetId(): string { return SpreadsheetApp.getActiveSpreadsheet().getId() }
