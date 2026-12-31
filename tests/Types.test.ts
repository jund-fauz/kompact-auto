import { describe, expectTypeOf, it } from 'vitest'
import type { KArray, KObject } from '@jund-fauz/j-kompact'
import { getEventDetail, getRemoteEventDetail } from '../src/DS-Event.ts'
import { getFileIdByName, getFileIdsIn } from '../src/F-Drive.ts'
import type { Event } from '../src/DS-Event.types.ts'
import type { JsonValue } from '../src/GAS-API.types.ts'
import type { Storage } from '../src/GAS-Storage.ts'
import type { StoredValue } from '../src/GAS-Storage.types.ts'

// Dicek oleh `bun run typecheck`. Function-nya tidak dijalankan, karena butuh API Google: hasilnya dites di tests/live/
describe('types', () => {
  it('types the stored value after the number of keys and the given type', () => {
    expectTypeOf((storage: Storage) => storage.get('a')).returns.toEqualTypeOf<StoredValue>()
    expectTypeOf((storage: Storage) => storage.get<number>('a')).returns.toEqualTypeOf<number | null>()
    expectTypeOf((storage: Storage) => storage.get<KArray<string>>('a')).returns.toEqualTypeOf<KArray<string> | null>()
    expectTypeOf((storage: Storage) => storage.get('a', 'b')).returns.toEqualTypeOf<KObject<JsonValue>>()
    expectTypeOf((storage: Storage) => storage.get<number>('a', 'b')).returns.toEqualTypeOf<KObject<number | null>>()
    expectTypeOf((storage: Storage) => storage.get(['a', 'b'])).returns.toEqualTypeOf<KObject<JsonValue>>()
    expectTypeOf((storage: Storage) => storage.get(['a'])).returns.toEqualTypeOf<StoredValue>()
    expectTypeOf((storage: Storage) => storage.get<number>(['a'])).returns.toEqualTypeOf<number | null>()
    // Array key yang disusun saat script berjalan
    expectTypeOf((storage: Storage, keys: KArray<string>): KObject<number | null> => storage.get(keys)).returns.toEqualTypeOf<KObject<number | null>>()
  })

  it('types the file IDs after withName and notRequiredToFound', () => {
    expectTypeOf(() => getFileIdsIn('folder')).returns.toEqualTypeOf<KArray<string>>()
    expectTypeOf(() => getFileIdsIn('folder', { withName: true })).returns.toEqualTypeOf<KObject<string>>()
    expectTypeOf(() => getFileIdByName('A')).returns.toEqualTypeOf<string>()
    expectTypeOf(() => getFileIdByName('A', undefined, { notRequiredToFound: true })).returns.toEqualTypeOf<string | null>()
  })

  it('types the column of an event after columnInLetter', () => {
    expectTypeOf((event: Event) => getEventDetail(event).column).returns.toEqualTypeOf<number>()
    expectTypeOf((event: Event) => getRemoteEventDetail(event, { columnInLetter: true }).column).returns.toEqualTypeOf<string>()
  })
})
