import { array, initKArray, initKObject, isArray, isObject, KArray, kArray, KObject, kObject, lazyWrap, object, parse, wrap, localize } from '@jund-fauz/j-kompact'

/** Manipulasi Storage App Script */
export class Storage {
  storage: GoogleAppsScript.Properties.Properties
  localData?: KObject<any>

  constructor(storage: GoogleAppsScript.Properties.Properties) {
    this.storage = storage
  }

  get(...keys: Array<string | string[]>): any {
    const keysKArray = KArray.init(keys, { flatting: true }) as KArray<string>
    let result: any = keysKArray.mapToObject(key => ({
      [key]: parse(this.storage.getProperty(key) ?? 'null')
    }))
    if (keysKArray.length > 1) {
      this.localData = result
      return result
    }
    result = result.values()[0]
    if (isObject(result))
      result = initKObject(result)
    else if (isArray(result))
      result = initKArray(result)
    return result
  }

  set(keys: any, values: any = null): Storage {
    if (this.localData)
      this.localData.set(keys, values)
    const process = (key: string, value: any) => {
      this.storage.setProperty(key, JSON.stringify(value))
      return { [key]: value }
    }
    if (typeof keys === 'string')
      process(keys, values)
    else if (values) {
      if (keys.length !== values.length)
        throw Error(localize({ id: 'Panjang keys dan values tidak sama.', en: 'keys and values do not have the same length.' }))
      keys.forEach((key: string, no: number) => process(key, values[no]))
    } else
      keys.forEach(process)
    return this
  }

  add(keys: any, values: any, options: { defaultWrapAs?: typeof object | typeof array | null } = {}): Storage {
    const { defaultWrapAs = null } = options
    keys = initKArray(keys)
    values = lazyWrap(values)
    let currentDatas = this.get(keys)
    if (!(currentDatas instanceof KObject))
      currentDatas = initKObject({ [keys[0]]: currentDatas })
    keys.iterate((key: string, no: number) => {
      switch (currentDatas[key]?.constructor?.name) {
        case kArray:
          currentDatas[key].push(values[no])
          break
        case kObject:
          currentDatas.set(key, { ...currentDatas[key], ...values[no] })
          break
        default:
          let data
          switch (defaultWrapAs) {
            case object:
              data = { [key]: values[no] }
              break
            case array:
              data = wrap(values[no])
              break
            default:
              data = values[no]
              break
          }
          currentDatas.set(key, data)
      }
    })
    return this.set(currentDatas)
  }

  delete(...keys: Array<string | string[]>) {
    initKArray(keys, { flatting: true }).iterate(key => this.storage.deleteProperty(key as string))
    return this
  }

  deleteAll() {
    this.storage.deleteAllProperties()
    return this
  }
}

export function initStorage(storage: GoogleAppsScript.Properties.Properties): Storage {
  return new Storage(storage)
}
