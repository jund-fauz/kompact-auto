import { initObject } from '@jund-fauz/j-kompact'
import type { PayloadContent } from './types/Payload.ts'
import type { SheetPayload } from './Payload'


export class BaseTypedPayload<T extends SheetPayload | null, Content extends PayloadContent = string[]> {
  _payload: T
  _key: string
  _content: Content

  /**
   * @param payload - Bagian induknya, tempat `then()` kembali; `null` untuk bagian paling atas.
   * @param key - Nama bagian ini di `fields` (default string kosong).
   * @param content - Isi awal bagian ini (default `null`: array kosong).
   */
  constructor(payload: T, key: string = '', content: Content | null = null) {
    this._payload = payload
    this._key = key
    this._content = content ?? [] as string[] as Content
  }

  then(): T {
    this._payload!._content.set(initObject({[this._key]: this._content}))
    return this._payload
  }
}
