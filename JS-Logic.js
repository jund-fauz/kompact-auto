/**
 * @template T
 * @param {string} what
 * @param {Object<string, T>} keyAndValue
 * @return {T}
 */
function match(what, keyAndValue) {
  return keyAndValue[what]
}