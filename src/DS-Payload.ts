import { initKObject, KObject } from '@jund-fauz/j-kompact'

export function buildPayload(payload: any[] | KObject<any> | BaseTypedPayload<any>): string {
  switch (true) {
    case payload instanceof BaseTypedPayload:
      if (payload._payload) {
        payload._payload._content.set(initKObject({[payload._key]: payload._content}))
        return buildPayload(payload._payload)
      } else
        return buildPayload(initKObject({[payload._key]: payload._content}))
    case payload instanceof KObject:
      return payload
        .keys()
        .map(key => `${key}(${buildPayload(payload[key])})`)
        .join(',')
    default:
      return (payload as any[])
        .map(payload => payload instanceof KObject ? buildPayload(payload) : payload)
        .join(',')
  }
}

/**
 * @experimental
 */
export class BaseTypedPayload<T> {
  _payload: T
  _key: string
  _content: any

  constructor(payload: T, key: string = '', content: KObject<any> | null = null) {
    this._payload = payload
    this._key = key
    this._content = content ?? []
  }

  then(): T {
    (this._payload as any)._content.set(initKObject({[this._key]: this._content}))
    return this._payload
  }
}

export class Payload {
  sheets() {
    return new SheetPayload()
  }
}

export class SheetPayload extends BaseTypedPayload<null> {
  constructor() {
    super(null, 'sheets', initKObject());
  }

  properties(): SheetPropertiesPayload {
    return new SheetPropertiesPayload(this)
  }

  protectedRange(): ProtectedRangePayload {
    return new ProtectedRangePayload(this)
  }
}

export class SheetPropertiesPayload extends BaseTypedPayload<SheetPayload> {
  constructor(payload: SheetPayload) {
    super(payload, 'properties')
  }

  title() {
    this._content.push('title')
    return this
  }
}

export class ProtectedRangePayload extends BaseTypedPayload<SheetPayload> {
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
