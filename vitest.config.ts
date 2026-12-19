import { fileURLToPath } from 'node:url'
import { defineConfig } from 'vitest/config'

export default defineConfig({
  resolve: {
    // j-kompact is read from its source, next to this repository (../j-kompact)
    alias: { '@jund-fauz/j-kompact': fileURLToPath(new URL('../j-kompact/src/index.ts', import.meta.url)) }
  },
  test: {
    include: ['tests/**/*.test.ts'],
    // Google Apps Script globals (SpreadsheetApp, MimeType, ...) needed when the files load
    setupFiles: ['tests/setup.ts']
  }
})
