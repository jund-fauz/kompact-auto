import { initObject, KObject } from '@jund-fauz/j-kompact'
import { BaseTypedPayload } from './BasePayload'

import type { PayloadContent } from './types/Payload.ts'

export class Payload {
  sheets() {
    return new SheetPayload()
  }
}

export class SheetPayload extends BaseTypedPayload<null, KObject<PayloadContent>> {
  constructor() {
    super(null, 'sheets', initObject());
  }

  properties(): SheetPropertiesPayload {
    return new SheetPropertiesPayload(this)
  }

  protectedRange(): ProtectedRangePayload {
    return new ProtectedRangePayload(this)
  }
}

export class SheetPropertiesPayload extends BaseTypedPayload<SheetPayload> {
  /**
   * @param payload - Bagian `sheets` yang memuatnya.
   */
  constructor(payload: SheetPayload) {
    super(payload, 'properties')
  }

  title() {
    this._content.push('title')
    return this
  }

  index() {
    this._content.push('index')
    return this
  }
}

export class ProtectedRangePayload extends BaseTypedPayload<SheetPayload> {
  /**
   * @param payload - Bagian `sheets` yang memuatnya.
   */
  constructor(payload: SheetPayload) {
    super(payload, 'protectedRanges');
  }

  id() {
    this._content.push('protectedRangeId')
    return this
  }

  description() {
    this._content.push('description')
    return this
  }

  range() {
    this._content.push('range')
    return this
  }

  editors() {
    this._content.push('editors(users)')
    return this
  }
}
