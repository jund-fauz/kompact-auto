import type { KObject } from '@jund-fauz/j-kompact'
import type { ProtectedRangePayload, SheetPayload, SheetPropertiesPayload } from './DS-Payload.ts'

/** `KObject` di dalam `PayloadContent`, type sendiri supaya TypeScript 5.9 bisa membacanya di JSDoc hasil build. */
export type PayloadObject = KObject<PayloadContent>

/** Array di dalam `PayloadContent`, type sendiri dengan alasan yang sama dengan `PayloadObject`. */
export type PayloadArray = Array<string | PayloadObject>

/** Isi sebuah bagian `fields`: nama (atau bagian lain) yang digabung dengan `,`, atau `key(isi)` untuk setiap key. */
export type PayloadContent = PayloadArray | PayloadObject

/** Rangkaian method yang dimulai dari `fields()`. */
export type PayloadBuilder = SheetPayload | SheetPropertiesPayload | ProtectedRangePayload
