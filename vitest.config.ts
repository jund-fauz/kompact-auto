import { defineConfig } from 'vitest/config'

export default defineConfig({
  test: {
    include: ['tests/**/*.test.ts'],
    // Google Apps Script globals (SpreadsheetApp, MimeType, ...) needed when the files load
    setupFiles: ['tests/setup.ts']
  }
})
