/**
 * Array di dalam `JsonValue`. Ditulis sebagai type sendiri karena TypeScript 5.9 tidak bisa membaca array dari type itu
 * sendiri di JSDoc hasil build (jadi `any`).
 */
export type JsonArray = JsonValue[]

/** Nilai yang dibaca dari JSON (`JSON.parse()`). */
export type JsonValue = string | number | boolean | null | JsonArray | { [key: string]: JsonValue }

/** Array di dalam `JsonSerializable`, type sendiri dengan alasan yang sama dengan `JsonArray`. */
export type JsonSerializableArray = JsonSerializable[]

/** Nilai yang bisa ditulis `JSON.stringify()`: `Date`, `KString`, dan `KObject` ditulis lewat `toJSON()` masing-masing. */
export type JsonSerializable = string | number | boolean | null | undefined | { toJSON(): JsonSerializable } | JsonSerializableArray | { [key: string]: JsonSerializable }
