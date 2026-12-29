import { describe, expect, it, vi } from 'vitest'
import { KArray, KObject, KString as JKompactKString, object } from '@jund-fauz/j-kompact'
import { initStorage } from '../src/GAS-Storage.ts'
import { initString, KString } from '../src/JS-String.ts'
import type { JsonValue } from '../src/GAS-API.types.ts'

function properties(values: Record<string, string> = {}) {
  return {
    values,
    getProperty: (key: string) => values[key] ?? null,
    setProperty: (key: string, value: string) => { values[key] = value },
    deleteProperty: (key: string) => { delete values[key] },
    deleteAllProperties: () => Object.keys(values).forEach(key => delete values[key])
  } as unknown as GoogleAppsScript.Properties.Properties & { values: Record<string, string> }
}

describe('Storage', () => {
  it('gets one value or many values', () => {
    const storage = initStorage(properties({ a: '{"x":1}', b: '[1,2]', c: '2' }))
    expect(storage.get('a')).toBeInstanceOf(KObject)
    expect(storage.get('b')).toBeInstanceOf(KArray)
    expect(storage.get('c')).toBe(2)
    expect((storage.get('a', 'c') as KObject<JsonValue>).object).toEqual({ a: { x: 1 }, c: 2 })
  })

  it('sets, adds and deletes values', () => {
    const props = properties()
    const storage = initStorage(props)
    storage.set('a', [1]).add('a', 2).add('o', { x: 1 }, { defaultWrapAs: object })
    expect(props.values).toEqual({ a: '[1,2]', o: '{"o":{"x":1}}' })
    storage.set(['b', 'c'], [1, 2])
    expect(() => storage.set(['b'], [1, 2])).toThrow('Panjang keys dan values tidak sama.')
    storage.delete('a', ['b'])
    expect(Object.keys(props.values)).toEqual(['o', 'c'])
    storage.deleteAll()
    expect(props.values).toEqual({})
  })
})

describe('KString', () => {
  it('extends the KString of j-kompact with searchFile', () => {
    const list = vi.fn((_options: { q: string }) => ({ files: [{ id: 'file-id' }] }))
    vi.stubGlobal('Drive', { Files: { list } })
    vi.stubGlobal('CacheService', { getScriptCache: () => ({ get: () => null, put: () => {}, remove: () => {} }) })
    const string = initString('Report')
    expect(string).toBeInstanceOf(KString)
    expect(string).toBeInstanceOf(JKompactKString)
    expect(string.searchFile()).toBe('file-id')
    expect(list.mock.calls[0]![0].q).toBe(`name = 'Report' and trashed = false and mimeType = 'application/vnd.google-apps.spreadsheet'`)
  })
})
