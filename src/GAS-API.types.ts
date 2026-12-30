/** Nilai yang dibaca dari JSON (`JSON.parse()`). */
export type JsonValue = string | number | boolean | null | JsonValue[] | { [key: string]: JsonValue }

/** Nilai yang bisa ditulis `JSON.stringify()`: `Date`, `KString`, dan `KObject` ditulis lewat `toJSON()` masing-masing. */
export type JsonSerializable = string | number | boolean | null | undefined | { toJSON(): JsonSerializable } | JsonSerializable[] | { [key: string]: JsonSerializable }
