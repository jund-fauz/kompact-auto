import { array, initArray, initObject, isObject, KArray, kArray, KObject, kObject, lazyWrap, object, parse, wrap, localize } from '@jund-fauz/j-kompact'
import { keysOf } from './GAS-Functionality.ts'
import type { JsonSerializable, JsonValue } from './GAS-API.types.ts'
import type { StoredValue } from './GAS-Storage.types.ts'

/** Manipulasi Storage App Script */
export class Storage {
  storage: GoogleAppsScript.Properties.Properties
  localData?: KObject<JsonSerializable>

  /**
   * @param storage - Store dari `PropertiesService`.
   */
  constructor(storage: GoogleAppsScript.Properties.Properties) {
    this.storage = storage
  }

  /**
   * Membaca properti. Satu key menghasilkan nilainya, beberapa key menghasilkan `KObject` yang juga disimpan di `localData`.
   * Type nilainya bisa disebut sendiri, tapi tidak dicek saat script berjalan: `get<number>('lastRow')`.
   * Array key dianggap berisi beberapa key: array yang disusun saat script berjalan dan ternyata berisi satu key tetap
   * menghasilkan nilainya langsung, dan array kosong menghasilkan `undefined`, walaupun type-nya `KObject`.
   * @param keys - Satu atau beberapa key, boleh dalam array. Key yang tidak ada menghasilkan `null`.
   */
  get<T extends StoredValue = StoredValue>(key: string): T | null

  get<T extends StoredValue = StoredValue>(keys: readonly [string]): T | null

  get<T extends JsonValue = JsonValue>(keys: readonly string[]): KObject<T | null>

  get<T extends JsonValue = JsonValue>(first: string, second: string, ...others: Array<string | string[]>): KObject<T | null>

  get(...keys: Array<string | readonly string[]>): StoredValue

  get(...keys: Array<string | readonly string[]>): StoredValue {
    const keysKArray = KArray.init(keys, { flatting: true }) as KArray<string>,
      results = keysKArray.mapToObject(key => ({
        [key]: parse(this.storage.getProperty(key) ?? 'null') as JsonValue
      })) as unknown as KObject<JsonValue>
    if (keysKArray.length > 1) {
      this.localData = results
      return results
    }
    const result = results.values()[0] as JsonValue
    if (isObject(result))
      return initObject(result as Record<string, JsonValue>)
    else if (Array.isArray(result))
      return initArray(result as JsonValue[]) as KArray<JsonValue>
    return result as string | number | boolean | null
  }

  /**
   * Menyimpan nilai sebagai JSON.
   * @param keys - Satu key, array key, atau `KObject`. `KObject` menyimpan setiap key dengan nilainya, tanpa `values`.
   * @param values - Nilai untuk satu key, atau array nilai yang urutan dan panjangnya sama dengan array key (default `null`).
   */
  set(keys: string | string[] | KObject<JsonSerializable>, values: JsonSerializable = null): Storage {
    if (this.localData)
      this.localData.set(keys, values)
    const process = (key: string, value: JsonSerializable) => {
      this.storage.setProperty(key, JSON.stringify(value))
      return { [key]: value }
    }
    if (typeof keys === 'string')
      process(keys, values)
    else if (values) {
      const keyList = keys as string[],
        valueList = values as JsonSerializable[]
      if (keyList.length !== valueList.length)
        throw Error(localize({ id: 'Panjang keys dan values tidak sama.', en: 'keys and values do not have the same length.' }))
      keyList.forEach((key, no) => process(key, valueList[no]))
    } else
      (keys as KObject<JsonSerializable>).forEach(process)
    return this
  }

  /**
   * Menambahkan nilai ke yang sudah tersimpan, lalu menyimpannya.
   * @param keys - Satu key, beberapa key yang dipisah `, `, atau array key.
   * @param values - Satu nilai per key, dengan urutan yang sama.
   * @param options.defaultWrapAs - Pembungkus nilai kalau yang tersimpan bukan array atau object. `object`: jadi `{ [key]: nilai }`; `array`: dibungkus array, tapi yang tersimpan tetap nilainya saja; `null`: apa adanya (default `null`).
   */
  add(keys: string | string[], values: JsonSerializable, options: { defaultWrapAs?: typeof object | typeof array | null } = {}): Storage {
    const { defaultWrapAs = null } = options,
      keyList = initArray(keys) as KArray<string>,
      valueList = lazyWrap(values) as JsonSerializable[],
      stored = this.get(keyList),
      currentDatas = (stored instanceof KObject ? stored : initObject({ [keyList[0]!]: stored })) as KObject<JsonSerializable>
    keyList.iterate((key, no) => {
      const value = valueList[no],
        current = keysOf(currentDatas)[key]
      switch (current?.constructor?.name) {
        case kArray:
          (current as JsonSerializable[]).push(value)
          break
        case kObject:
          currentDatas.set(key, { ...current as Record<string, JsonSerializable>, ...value as Record<string, JsonSerializable> })
          break
        default:
          let data: JsonSerializable
          switch (defaultWrapAs) {
            case object:
              data = { [key]: value }
              break
            case array:
              data = wrap(value)
              break
            default:
              data = value
              break
          }
          currentDatas.set(key, data)
      }
    })
    return this.set(currentDatas)
  }

  /**
   * Menghapus properti.
   * @param keys - Satu atau beberapa key, boleh dalam array.
   */
  delete(...keys: Array<string | string[]>) {
    initArray(keys, { flatting: true }).iterate(key => this.storage.deleteProperty(key as string))
    return this
  }

  deleteAll() {
    this.storage.deleteAllProperties()
    return this
  }
}

/**
 * Membuat `Storage` dari store `PropertiesService`.
 * @param storage - Store dari `getScriptProperties()`, `getUserProperties()`, atau `getDocumentProperties()`.
 */
export function initStorage(storage: GoogleAppsScript.Properties.Properties): Storage {
  return new Storage(storage)
}
