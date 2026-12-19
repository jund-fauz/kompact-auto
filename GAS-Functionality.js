/**
 * Mengimplementasi logging menggunakan Logger.log() tapi dengan fungsionalitas parameter console.log() yang bisa input banyak parameter sekaligus dalam 1x log.
 * @param {*} args
 */
function log(...args) {
  Logger.log(
    args.map(arg => {
      if (arg instanceof MLObject)
        arg = arg.object
      if (isObject(arg) || isArray(arg))
        return toString(arg)
      return String(arg)
    }).join(' ')
  )
}

/**
 * Menghentikan eksekusi kode sesuai dengan angka delay yang diberikan.
 * @param {number} delay - Dalam detik
 */
function wait(delay) {
  delay *= 1000
  Utilities.sleep(delay)
}