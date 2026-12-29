import { retry, type KObject } from '@jund-fauz/j-kompact'
import type { RetryOptions } from './GAS-Functionality.types.ts'
import type { JsonValue } from './GAS-API.types.ts'

/**
 * `retry()` with the value of `func`, or `null` when every attempt fails.
 * @internal
 */
export function retryValue<T>(func: () => T, options: RetryOptions = {}): T | null {
  return (retry as (func: () => T, options: RetryOptions & { withReturnValue: true }) => T | null)(func, { ...options, withReturnValue: true })
}

/**
 * The plain object of a `KObject`, to read and write its keys directly (`keysOf(object)[key]`):
 * since j-kompact 0.12.0 they are not properties of the `KObject`.
 * @internal
 */
export function keysOf<T>(object: KObject<T>): Record<string, T | undefined> {
  return object.object
}

/**
 * `JSON.parse()` typed as what JSON can hold.
 * @internal
 */
export function parseJson(text: string): JsonValue {
  return (JSON.parse as (text: string) => JsonValue)(text)
}
