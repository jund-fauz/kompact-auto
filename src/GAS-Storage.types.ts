import type { KArray, KObject } from '@jund-fauz/j-kompact'
import type { JsonValue } from './GAS-API.types.ts'

/** Nilai satu key: array jadi `KArray`, object jadi `KObject`, dan key yang tidak ada jadi `null`. */
export type StoredValue = string | number | boolean | null | KArray<JsonValue> | KObject<JsonValue>
