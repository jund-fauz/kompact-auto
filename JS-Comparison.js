/**
 * @typedef {And|Or} Logic
 */

/**
 * @param {string} value
 * @param {string} contains
 * @return {boolean}
 */
function containOneOf(value, ...contains) {
  const { caseSensitive = false } = getOptions(contains)
  contains = contains.lazyFlat()
  if (isTypeOf('string', value, contains)) {
    value = value.trim()
    return contains.some(val =>
      caseSensitive
        ? value.includes(val)
        : value.toLowerCase().includes(val.toLowerCase())
    )
  } else
    return contains.includes(value)
}

/**
 * @param {*} arr
 * @return {boolean}
 */
function isSame(...arr) {
  return new Set(flat(arr)).size === 1
}

/**
 * @param {*} value
 * @param {*|{withLog?: boolean, logic: Logic}} arr
 * @return {boolean}
 */
function sameWith(value, ...arr) {
  const { withLog = false, logic = And } = (
    isObject(arr.at(-1)) &&
    ('withLog' in arr.at(-1)
      || 'logic' in arr.at(-1))
  ) ? getOptions(arr) : {}
  if (!isAllArray(...arr))
    arr = arr.lazyFlat()
  if (withLog) {
    Logger.log(`Value: ${toString(value)}`)
    Logger.log(`Compare With: ${toString(arr)}`)
  }
  const compare = val => {
    switch (true) {
      case isObject(value) && isObject(val):
        return Object.keys(val).every(key => val[key] === value[key])
      case isAllArray(value, val):
        return toString(val.sort()) === toString(value.sort())
      default:
        return val === value
    }
  }
  return logic === And
    ? arr.every(compare)
    : arr.some(compare)
}

/**
 * @param {*} value
 * @param {*} arr
 * @return {boolean}
 */
function notSameWith(value, ...arr) {
  return !flat(arr).includes(value)
}

/**
 * Membandingkan 3 value dengan prinsip "Between And"
 * @param {number} start
 * @param {number|number[]} value
 * @param {number} until
 * @param {string|string[]} compare
 * @return {boolean}
 */
function between(start, value, until, compare = '<') {
  [start, value, until] = [start ?? 0, lazyWrap(value).map(value => value ?? 0), until ?? 0]
  compare = lazyWrap(compare)
  if (value.length !== compare.length && value.length === 1)
    value = repeat(value[0], compare.length)
  return compare.every((compare, no) => {
    switch (compare) {
      case '<':
        return (start < value[no]) && (value[no] < until)
      case '<=':
        return (start <= value[no]) && (value[no] <= until)
      case '<=<':
        return (start <= value[no]) && (value[no] < until)
      case '<<=':
        return (start < value[no]) && (value[no] <= until)
    }
  })
}

/**
 * @param {number} value
 * @param {number} comparations
 */
function lowerThan(value, ...comparations) {
  const { logic = And } = getOptions(comparations),
    isLowerThan = comparation => value < comparation
  return logic === And
    ? flat(comparations).every(isLowerThan)
    : flat(comparations).some(isLowerThan)
}

/**
 * @param {*|{logic: Logic}} array
 * @return {boolean}
 */
function isTruthy(...array) {
  const { logic = And } = getOptions(array)
  array = array.lazyFlat()
  return logic === And
    ? array.filter(data => data).length === array.length
    : array.some(data => data)
}

/**
 * @param {*|{logic: Logic}} array
 * @return {boolean}
 */
function isFalsy(...array) {
  const { logic = And } = getOptions(array)
  array = array.lazyFlat()
  return logic === And
    ? array.filter(data => !data).length === array.length
    : array.some(data => !data)
}

/**
 * Mengecek tipe data menggunakan "typeof" bawaan JavaScript untuk banyak variabel sekaligus
 * @param {string} type
 * @param {*} array
 * @return {boolean}
 */
function isTypeOf(type, ...array) {
  const { logic = And } = getOptions(array)
  array = array.lazyFlat()
  return logic === And
    ? array.every(val => type === 'string' ? isString(val) : typeof val === type)
    : array.some(val => type === 'string' ? isString(val) : typeof val === type)
}