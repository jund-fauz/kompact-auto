var Break = 'BREAK'

/**
 * @template T
 * @param {(number) => void|number|*} func
 * @param {{from?: number, until?: number, untilBefore?: boolean, addition?: number, withReturnValue?: boolean}} options
 * @return {void|T[]}
 */
function iterate(func, options = {}) {
  let { from = 1, until = 1 } = options
  if (from > until && until === 1)
    until = from
  const { untilBefore = false, addition = 1, withReturnValue = func((from += addition) - addition) } = options,
    result = [withReturnValue]
  if (withReturnValue === Break) return
  for (let i = from; i <= (until - untilBefore); i += addition) {
    const returned = func(i)
    if (returned === Break) {
      if (withReturnValue)
        return result
      else
        return
    }
    if (withReturnValue)
      result.push(returned)
  }
  if (withReturnValue)
    return result
}

/**
 * @template T
 * @param {() => void|T} func
 * @param {Object} options
 * @return {void|T[]|*}
 */
function retry(func, options = {}) {
  const { attempts = 3, waitingInSec = 2, withReturnValue = false, fallback = null } = options
  for (let attempt = 1; attempt <= attempts; attempt++) {
    try {
      if (withReturnValue)
        return func()
      else
        func()
    } catch (e) {
      log('Retry', `${attempt}/${attempts}:`, e.message, '\n', e.stack)
      if (attempt === attempts) {
        if (typeof fallback === 'function')
          if (withReturnValue)
            return fallback()
          else
            fallback()
        else if (withReturnValue)
          return fallback
        throw e
      }
      wait(attempt * waitingInSec)
    }
  }
}