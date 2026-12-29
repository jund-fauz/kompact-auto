import type { KObject } from '@jund-fauz/j-kompact'
import type { ProtectedRangePayload, SheetPayload, SheetPropertiesPayload } from './DS-Payload.ts'

/** The content of a `fields` part: names (or parts) joined by `,`, or `key(content)` for each key. */
export type PayloadContent = Array<string | KObject<PayloadContent>> | KObject<PayloadContent>

/** A chain made from `fields()`. */
export type PayloadBuilder = SheetPayload | SheetPropertiesPayload | ProtectedRangePayload
