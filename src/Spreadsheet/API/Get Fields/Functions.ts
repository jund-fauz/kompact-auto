import { initObject, KObject } from '@jund-fauz/j-kompact'
import { keysOf } from '../../../AppScript/Internal.ts'
import { BaseTypedPayload } from './BasePayload.ts'
import { Payload } from './Payload.ts'
import type { PayloadBuilder, PayloadContent } from './types/Payload.ts'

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

export function fields(): Payload {
  return new Payload()
}
