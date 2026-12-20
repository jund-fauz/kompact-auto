import { vi } from 'vitest'

// Google Apps Script globals read when the files load (Z Type.ts) or by the functions under test
vi.stubGlobal('SpreadsheetApp', { ProtectionType: { RANGE: 'RANGE', SHEET: 'SHEET' }, getUi: () => ({}) })
vi.stubGlobal('MimeType', { GOOGLE_SHEETS: 'application/vnd.google-apps.spreadsheet', FOLDER: 'application/vnd.google-apps.folder' })
vi.stubGlobal('Logger', { log: vi.fn() })
