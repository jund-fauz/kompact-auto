import type { KArray, KObject } from '@jund-fauz/j-kompact'
import type { JsonValue } from './GAS-API.types.ts'

/** The value of one key: an array is a `KArray`, an object is a `KObject`, a missing key is `null`. */
export type StoredValue = string | number | boolean | null | KArray<JsonValue> | KObject<JsonValue>
