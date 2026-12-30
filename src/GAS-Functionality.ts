import { retry, type KObject } from '@jund-fauz/j-kompact'
import type { RetryOptions } from './GAS-Functionality.types.ts'
import type { JsonValue } from './GAS-API.types.ts'

/**
 * `retry()` yang mengembalikan hasil `func`, atau `null` kalau semua percobaan gagal.
 * @param func - Function yang dicoba.
 * @param options.attempts - Jumlah percobaan maksimum (default `3`).
 * @param options.waitingInSec - Jeda sebelum mencoba lagi dalam detik, dikali nomor percobaannya (default `2`).
 * @internal
 */
export function retryValue<T>(func: () => T, options: RetryOptions = {}): T | null {
  return (retry as (func: () => T, options: RetryOptions & { withReturnValue: true }) => T | null)(func, { ...options, withReturnValue: true })
}

/**
 * Object biasa di dalam `KObject`, untuk membaca dan menulis key-nya langsung (`keysOf(object)[key]`):
 * sejak j-kompact 0.12.0 key-nya bukan properti `KObject`.
 * @param object - `KObject` yang isinya dibaca atau ditulis.
 * @internal
 */
export function keysOf<T>(object: KObject<T>): Record<string, T | undefined> {
  return object.object
}

/**
 * `JSON.parse()` typed as what JSON can hold.
 * @param text - Teks JSON. Error kalau tidak valid.
 * @internal
 */
export function parseJson(text: string): JsonValue {
  return (JSON.parse as (text: string) => JsonValue)(text)
}
