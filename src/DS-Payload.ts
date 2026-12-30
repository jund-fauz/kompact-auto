import { initObject, KObject } from '@jund-fauz/j-kompact'
import { keysOf } from './GAS-Functionality.ts'
import type { PayloadBuilder, PayloadContent } from './DS-Payload.types.ts'

/**
 * Menyusun string `fields` Sheets API.
 * @param payload - Rangkaian dari `fields()`, `KObject` (`key(isi)`), atau array yang item-itemnya digabung dengan koma.
 */
export function buildPayload(payload: PayloadContent | PayloadBuilder): string {
  switch (true) {
    case payload instanceof BaseTypedPayload:
      if (payload._payload) {
        payload._payload._content.set(initObject({[payload._key]: payload._content}))
        return buildPayload(payload._payload)
      } else
        return buildPayload(initObject({[payload._key]: payload._content}))
    case payload instanceof KObject:
      return payload
        .keys()
        .map(key => `${key}(${buildPayload(keysOf(payload)[key]!)})`)
        .join(',')
    default:
      return (payload as Array<string | KObject<PayloadContent>>)
        .map(payload => payload instanceof KObject ? buildPayload(payload) : payload)
        .join(',')
  }
}

/**
 * @experimental
 */
export class BaseTypedPayload<T extends SheetPayload | null, Content extends PayloadContent = string[]> {
  _payload: T
  _key: string
  _content: Content

  /**
   * @param payload - Bagian induknya, tempat `then()` kembali; `null` untuk bagian paling atas.
   * @param key - Nama bagian ini di `fields` (default string kosong).
   * @param content - Isi awal bagian ini (default `null`: array kosong).
   */
  constructor(payload: T, key: string = '', content: Content | null = null) {
    this._payload = payload
    this._key = key
    this._content = content ?? [] as string[] as Content
  }

  then(): T {
    this._payload!._content.set(initObject({[this._key]: this._content}))
    return this._payload
  }
}

export class Payload {
  sheets() {
    return new SheetPayload()
  }
}

export class SheetPayload extends BaseTypedPayload<null, KObject<PayloadContent>> {
  constructor() {
    super(null, 'sheets', initObject());
  }

  properties(): SheetPropertiesPayload {
    return new SheetPropertiesPayload(this)
  }

  protectedRange(): ProtectedRangePayload {
    return new ProtectedRangePayload(this)
  }
}

export class SheetPropertiesPayload extends BaseTypedPayload<SheetPayload> {
  /**
   * @param payload - Bagian `sheets` yang memuatnya.
   */
  constructor(payload: SheetPayload) {
    super(payload, 'properties')
  }

  title() {
    this._content.push('title')
    return this
  }

  index() {
    this._content.push('index')
    return this
  }
}

export class ProtectedRangePayload extends BaseTypedPayload<SheetPayload> {
  /**
   * @param payload - Bagian `sheets` yang memuatnya.
   */
  constructor(payload: SheetPayload) {
    super(payload, 'protectedRanges');
  }

  id() {
    this._content.push('protectedRangeId')
    return this
  }

  description() {
    this._content.push('description')
    return this
  }

  range() {
    this._content.push('range')
    return this
  }

  editors() {
    this._content.push('editors(users)')
    return this
  }
}

export function fields(): Payload {
  return new Payload()
}
