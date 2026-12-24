import { initKDate, toString, type KDate } from '@jund-fauz/j-kompact'

export class DSFormula {
  payload: string

  constructor() {
    this.payload = ''
  }

  date(...data: Array<number | string | Date | KDate | { year?: number, month?: number | string, date?: number }>) {
    const date = initKDate(...(data as [any]))
    return this.set(`DATE(${date.year}, ${date.month}, ${date.date})`)
  }

  set(newPayload: string): DSFormula {
    const result = formula()
    result.payload = newPayload
    return result
  }

  build() {
    // The global toString() without a value
    return toString(undefined)
  }

  toString() {
    return `=${this.payload}`
  }
}

export function formula(): DSFormula {
  return new DSFormula()
}
