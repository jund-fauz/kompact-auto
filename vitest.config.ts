import { defineConfig } from 'vitest/config'

export default defineConfig({
  test: {
    include: ['tests/**/*.test.ts'],
    // Global Google Apps Script (SpreadsheetApp, MimeType, ...) yang dibutuhkan saat file dimuat
    setupFiles: ['tests/setup.ts']
  }
})
