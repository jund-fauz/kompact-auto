import { describe, expect, expectTypeOf, it, vi } from 'vitest'
import { initObject, KArray, KObject, KString as JKompactKString, object } from '@jund-fauz/j-kompact'
import { getEventDetail, getRemoteEventDetail } from '../src/DS-Event.ts'
import { getFileIdByName, getFileIdsIn } from '../src/F-Drive.ts'
import { initStorage } from '../src/GAS-Storage.ts'
import { initString, KString } from '../src/JS-String.ts'
import type { Event } from '../src/DS-Event.types.ts'
import type { JsonValue } from '../src/GAS-API.types.ts'
import type { StoredValue } from '../src/GAS-Storage.types.ts'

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
    expect(storage.get('a', 'c').object).toEqual({ a: { x: 1 }, c: 2 })
  })

  it('types the value after the number of keys and the given type', () => {
    const storage = initStorage(properties({ a: '1', b: '2' }))
    expectTypeOf(storage.get('a')).toEqualTypeOf<StoredValue>()
    expectTypeOf(storage.get<number>('a')).toEqualTypeOf<number | null>()
    expectTypeOf(storage.get<KArray<string>>('a')).toEqualTypeOf<KArray<string> | null>()
    expectTypeOf(storage.get('a', 'b')).toEqualTypeOf<KObject<JsonValue>>()
    expectTypeOf(storage.get<number>('a', 'b')).toEqualTypeOf<KObject<number | null>>()
    expectTypeOf(storage.get(['a', 'b'])).toEqualTypeOf<KObject<JsonValue>>()
    expectTypeOf(storage.get(['a'])).toEqualTypeOf<StoredValue>()
    expectTypeOf(storage.get<number>(['a'])).toEqualTypeOf<number | null>()
    const keys = initObject({ A: 'a', B: 'b' }),
      datas: KObject<number | null> = storage.get(keys.values())
    expect(datas).toBeInstanceOf(KObject)
    expect(storage.get(['a'])).toBe(1)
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

describe('Drive', () => {
  /** Drive API palsu yang selalu menghasilkan `files`. */
  function stubDrive(files: { id: string, name: string }[]) {
    vi.stubGlobal('Drive', { Files: { list: () => ({ files }) } })
    vi.stubGlobal('CacheService', { getScriptCache: () => ({ get: () => null, put: () => {}, remove: () => {} }) })
  }

  it('gives a KArray of ids, or a KObject with withName', () => {
    stubDrive([{ id: 'id-1', name: 'A' }, { id: 'id-2', name: 'B' }])
    const ids = getFileIdsIn('folder'),
      named = getFileIdsIn('folder', { withName: true })
    expectTypeOf(ids).toEqualTypeOf<KArray<string>>()
    expectTypeOf(named).toEqualTypeOf<KObject<string>>()
    expect([...ids]).toEqual(['id-1', 'id-2'])
    expect(named.object).toEqual({ A: 'id-1', B: 'id-2' })
  })

  it('gives null for a missing file only with notRequiredToFound', () => {
    stubDrive([])
    const missing = () => getFileIdByName('Tidak ada'),
      optional = getFileIdByName('Tidak ada', undefined, { notRequiredToFound: true })
    expectTypeOf(missing).returns.toEqualTypeOf<string>()
    expectTypeOf(optional).toEqualTypeOf<string | null>()
    expect(missing).toThrow('Drive.Files.list return undefined')
    expect(optional).toBeNull()
  })
})

describe('getEventDetail', () => {
  const event = {
    range: { getSheet: () => ({ getName: () => 'Data' }), getColumn: () => 2, getRow: () => 3, getA1Notation: () => 'B3' },
    source: { getId: () => 'spreadsheet-id' },
    user: { getEmail: () => 'a@b.c' },
    value: 'x'
  } as unknown as Event

  it('types and gives the column as a number, or as letters with columnInLetter', () => {
    const number = getEventDetail(event).column,
      letter = getRemoteEventDetail(event, { columnInLetter: true }).column
    expectTypeOf(number).toEqualTypeOf<number>()
    expectTypeOf(letter).toEqualTypeOf<string>()
    expect(number).toBe(2)
    expect(letter).toBe('B')
  })
})
