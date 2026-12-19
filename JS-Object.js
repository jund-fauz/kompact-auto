/**
 *  ML: MASTER LIBRARY
 *  @template T
 */
class MLObject {
  static fromEntries(entries) {
    return new this(Object.fromEntries(entries))
  }

  /**
   * @param {MLArray<T>} values
   * @return {MLObject<T>}
   */
  static assign(values) {
    const result = {}
    values.iterate(data => Object.assign(result, data))
    return new this(result)
  }

  /**
   * @param {Object<string, T>} object
   */
  constructor(object) {
    this._init(object)
  }

  /**
   * Membalikkan { key: value } di Object menjadi { value: key }
   * @return {MLObject<T, string>}
   */
  reverse() {
    return this.reEntries((key, value) => [value, key])
  }

  /**
   * Membentuk ulang MLObject berdasarkan return di parameter 'callbackFunc'
   * @param {(key: string, value: T) => [string, T]|boolean} callbackFunc - Parameter logika untuk kembalian MLObject yang baru. Bisa dibentuk objek baru dengan format: [key, value] atau mengembalikan boolean untuk logika filter.
   * @return {MLObject<string,T>}
   */
  reEntries(callbackFunc) {
    return MLObject.fromEntries(this.map(callbackFunc))
  }

  /**
   * Mengambil setiap key & value dan di-pass ke parameter 'callbackFunc' untuk diolah sesuai kebutuhan.
   * @param {(key: string, value: T) => [string, T][]|*} callbackFunc - Logika pengolahan utama. Keywork 'return' tidak akan mempengaruhi apapun di fungsi ini.
   */
  forEach(callbackFunc) {
    this.entries().forEach(([key, value]) => callbackFunc(key, value))
  }

  /**
   * @param {(key: string, value: T) => [string, T][]|*} func
   * @return {[string, T][]|*}
   */
  map(func) {
    return this.entries().map(([key, value]) => func(key, value))
  }

  /**
   * Melakukan filtering kepada pasangan key-value berdasarkan logika boolean di 'callbackFunc'.
   * @param {(key: string, value: T) => boolean} callbackFunc
   * @return {MLObject}
   */
  filter(callbackFunc) {
    return MLObject.fromEntries(this.entries().immutableFilter(([key, value]) => callbackFunc(key, value)))
  }

  /**
   * Mendapatkan value berdasarkan key (bisa banyak) dari MLObject
   * @param {string|{isDeleteNull: boolean}} keys - Key" yang ingin diambil value nya. Parameter terakhir dapat diisi dengan options: isDeleteNull untuk menghapus value" yang tidak exist / null.
   * @return {T|MLArray<T>} - Tipe data akan menjadi singular / plural (array) sesuai jumlah key yang dimasukkan di parameter.
   */
  get(...keys) {
    const { isDeleteNull = false } = getOptions(keys),
      mLArrayKeys = initArray(keys, { flatting: true })
    /**
     * @param {string} key
     * @return {*}
     */
    const process = key => this[key]
    if (mLArrayKeys.length > 1) {
      const result = mLArrayKeys.map(process)
      return isDeleteNull
        ? result.deleteNull()
        : result
    }
    return process(mLArrayKeys[0])
  }

  /**
   * Mengambil bentuk entries dari MLObject dan menghasilkan MLArray.
   * Equalivent dengan Object.entries(object) tapi dengan return type MLArray.
   * @return {MLArray<[string, T]>}
   */
  entries() {
    if (!this.entriesVersion)
      this.entriesVersion = initArray(Object.entries(this.object))
    return this.entriesVersion
  }

  /**
   * Mengambil keys dari MLObject dan menghasilkan MLArray yang berisi key"-nya.
   * @return {MLArray<string>}
   */
  keys() {
    if (!this.keysVersion.length)
      this.keysVersion = MLArray.init(Object.keys(this.object))
    return this.keysVersion
  }

  /**
   * Mengambil values dari MLObject dan menghasilkan MLArray yang berisi value"-nya.
   * @return {MLArray<T>}
   */
  values() {
    if (!this.valuesVersion.length)
      this.valuesVersion = MLArray.init(Object.values(this.object))
    return this.valuesVersion
  }

  /**
   * Mengambil key berdasarkan value (kebalikan dari perilaku object biasa pada umumnya).
   * @param {T} values
   * @return {MLString|MLString[]}
   */
  getKeyByValue(...values) {
    values = values.lazyFlat()
    const result = this.filter((key, value) => values.includes(value)).map(key => initString(key))
    return result.length > 1 ? result : result[0]
  }

  /**
   * @param {string|string[]} keys
   */
  delete(...keys) {
    initArray(keys, { flatting: true })
      .iterate(key => {
        delete this.object[key]
        delete this[key]
      })
    return this.reset()
  }

  reset() {
    this.entriesVersion = null
    this.keysVersion = []
    this.valuesVersion = []
    return this
  }

  /**
   * @param {string|string[]|MLArray<string>|MLObject<string, T>} keys
   * @param {T|T[]|MLArray<T>|null} values
   */
  set(keys, values = null) {
    if (keys instanceof MLObject)
      keys.forEach((key, value) => this.object[key] = this[key] = value)
    else {
      [keys, values] = [initArray(keys), initArray(values)]
      keys.iterate((data, no) => this.object[data] = this[data] = values[no])
    }
    return this.reset()
  }

  /**
   * @param {mlArray} type
   * @return {MLObject<string, MLArray>}
   */
  convertValueAs(type) {
    switch (type) {
      case mlArray:
        return this.reEntries((key, value) => [key, initArray(value)])
    }
  }

  /**
   * Inisialisasi objek awal ke class MLObject
   * @param {Object|MLObject} otherObject
   */
  _init(otherObject) {
    if (otherObject instanceof MLObject)
      otherObject = otherObject.object
    this.object = { ...this.object, ...otherObject }
    this.reset()
    this.forEach((key, value) => {
      if (!(key in this))
        this[key] = value
    })
  }
}

Object.prototype.asMLObject = function () {
  return initObject(this)
}

/**
 * @param {Object} object
 * @return {MLObject}
 */
function initObject(object = {}) {
  return new MLObject(object)
}

/**
 * Cek apakah sebuah nilai merupakan objek plain, bukan array dan bukan null
 * @param {*} values
 * @return {boolean}
 */
function isObject(...values) {
  return values.every(value => value && (typeof value === 'object' || value instanceof MLObject) && !isArray(value))
}

/**
 * @param {Object} object
 * @return {boolean}
 */
function isEmpty(object) {
  return !(!!Object.keys(object).length)
}

/**
 * @template T
 * @param {Object<string, T>[]|[string, T]|string} param
 * @return {Object<string, T>}
 */
function parse(param) {
  if (typeof param === 'string')
    return JSON.parse(param)
  if (isAllArray(...param))
    return Object.fromEntries(param)
  return Object.assign({}, ...param)
}

function toJSObject(value) {
  if (isArray(value)) return value.map(toJSObject)
  if (value instanceof MLObject) return value.object
  return value

}