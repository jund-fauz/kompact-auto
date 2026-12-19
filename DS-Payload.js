/**
 * @param {array|MLObject|BaseTypedPayload} payload
 * @param {string} key
 * @return {string}
 */
function buildPayload(payload) {
  switch (true) {
    case payload instanceof BaseTypedPayload:
      if (payload._payload) {
        payload._payload._content.set(initObject({[payload._key]: payload._content}))
        return buildPayload(payload._payload)
      } else
        return buildPayload(initObject({[payload._key]: payload._content}))
    case payload instanceof MLObject:
      return payload
        .keys()
        .map(key => `${key}(${buildPayload(payload[key])})`)
        .join(',')
    default:
      return payload
        .map(payload => payload instanceof MLObject ? buildPayload(payload) : payload)
        .join(',')
  }
}

/**
 * @template T
 * @experimental
 */
class BaseTypedPayload {
  /**
   * @param {T} payload
   * @param {string} key
   * @param {?MLObject} content
   */
  constructor(payload, key = '', content = null) {
    /** @type {T} */
    this._payload = payload
    this._key = key
    this._content = content ?? []
  }

  /**
   * @return {T}
   */
  then() {
    this._payload._content.set(initObject({[this._key]: this._content}))
    return this._payload
  }
}

class Payload {
  sheets() {
    return new SheetPayload()
  }
}

/** @extends {BaseTypedPayload<null>} */
class SheetPayload extends BaseTypedPayload {
  constructor() {
    super(null, 'sheets', initObject());
  }

  /**
   * @return {SheetPropertiesPayload}
   */
  properties() {
    return new SheetPropertiesPayload(this)
  }

  /**
   * @return {ProtectedRangePayload}
   */
  protectedRange() {
    return new ProtectedRangePayload(this)
  }
}

/** @extends {BaseTypedPayload<SheetPayload>} */
class SheetPropertiesPayload extends BaseTypedPayload {
  /** @param {SheetPayload} payload */
  constructor(payload) {
    super(payload, 'properties')
  }

  title() {
    this._content.push('title')
    return this
  }
}

/** @extends {BaseTypedPayload<SheetPayload>} */
class ProtectedRangePayload extends BaseTypedPayload {
  /** @param {SheetPayload} payload */
  constructor(payload) {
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

function fields() {
  return new Payload()
}
