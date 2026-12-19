class DSFormula {
  constructor() {
    this.payload = ''
  }

  /**
   * @param {number|string|Date|MLDate|{year?: number, month?: number|string, date?: number}} data
   */
  date(...data) {
    const date = initDate(...data)
    return this.set(`DATE(${date.year}, ${date.month}, ${date.date})`)
  }

  set(newPayload) {
    const result = formula()
    result.payload = newPayload
    return result
  }

  build() {
    return toString()
  }

  toString() {
    return `=${this.payload}`
  }
}

function formula() {
  return new DSFormula()
}