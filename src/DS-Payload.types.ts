import type { KObject } from '@jund-fauz/j-kompact'
import type { ProtectedRangePayload, SheetPayload, SheetPropertiesPayload } from './DS-Payload.ts'

/** Isi sebuah bagian `fields`: nama (atau bagian lain) yang digabung dengan `,`, atau `key(isi)` untuk setiap key. */
export type PayloadContent = Array<string | KObject<PayloadContent>> | KObject<PayloadContent>

/** Rangkaian method yang dimulai dari `fields()`. */
export type PayloadBuilder = SheetPayload | SheetPropertiesPayload | ProtectedRangePayload
