import { initDate, type DateObject, type KDate } from '@jund-fauz/j-kompact'

export class DSFormula {
  payload: string

  constructor() {
    this.payload = ''
  }

  date(...data: number[] | [number, number | string, ...number[]] | [string | Date | KDate | DateObject]): DSFormula {
    const date = initDate(...data)
    return this.set(`DATE(${date.year}, ${date.month}, ${date.date})`)
  }

  set(newPayload: string): DSFormula {
    const result = formula()
    result.payload = newPayload
    return result
  }

  build(): string {
    return this.toString()
  }

  toString(): string {
    return `=${this.payload}`
  }
}

export function formula(): DSFormula {
  return new DSFormula()
}
