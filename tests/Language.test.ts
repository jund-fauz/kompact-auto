import { afterEach, describe, expect, it } from 'vitest'
import { setLanguage } from '@jund-fauz/j-kompact'
import { getColumnLetter } from '../src/Spreadsheet/Range/Column.ts'
import { editRange } from '../src/Spreadsheet/Range/Range.ts'
import { initStorage } from '../src/AppScript/Storage.ts'

const storage = () => initStorage({ setProperty: () => {} } as unknown as GoogleAppsScript.Properties.Properties)

describe('messages follow the language', () => {
  afterEach(() => {
    setLanguage('id')
  })

  it('uses Indonesian by default, like master-library', () => {
    expect(() => getColumnLetter(0)).toThrow('Parameter tidak valid: Input harus berupa bilangan bulat lebih besar dari 0.')
    expect(() => editRange('A1').toGrid(null)).toThrow('Anda lupa mencantumkan sheet id')
    expect(() => storage().set(['a'], [1, 2])).toThrow('Panjang keys dan values tidak sama.')
  })

  it('uses English after setLanguage(\'en\')', () => {
    setLanguage('en')
    expect(() => getColumnLetter(0)).toThrow('Invalid parameter: the input must be an integer greater than 0.')
    expect(() => editRange('A1').toGrid(null)).toThrow('You forgot to give the sheet id')
    expect(() => storage().set(['a'], [1, 2])).toThrow('keys and values do not have the same length.')
  })
})
