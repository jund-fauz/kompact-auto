import { vi } from 'vitest'

// Global Google Apps Script yang dibaca saat file dimuat (Z Type.ts) atau oleh function yang dites
vi.stubGlobal('SpreadsheetApp', { ProtectionType: { RANGE: 'RANGE', SHEET: 'SHEET' }, getUi: () => ({}) })
vi.stubGlobal('MimeType', { GOOGLE_SHEETS: 'application/vnd.google-apps.spreadsheet', FOLDER: 'application/vnd.google-apps.folder' })
vi.stubGlobal('Logger', { log: vi.fn() })
