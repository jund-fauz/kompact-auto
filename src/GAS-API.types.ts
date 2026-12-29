/** A value read from JSON (`JSON.parse()`). */
export type JsonValue = string | number | boolean | null | JsonValue[] | { [key: string]: JsonValue }

/** A value `JSON.stringify()` can write: `Date`, `KString` and `KObject` are written with their `toJSON()`. */
export type JsonSerializable = string | number | boolean | null | undefined | { toJSON(): JsonSerializable } | JsonSerializable[] | { [key: string]: JsonSerializable }
