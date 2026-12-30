import { initDate, type DateObject, type KDate } from '@jund-fauz/j-kompact'

export class DSFormula {
  payload: string

  constructor() {
    this.payload = ''
  }

  /**
   * Membuat formula `DATE(tahun, bulan, tanggal)` di object baru.
   * @param data - Tanggal untuk `initDate()`: tahun, bulan (mulai dari 1 atau nama bulan), dan tanggal; satu string, `Date`, atau `KDate`; atau object `{ year, month, date }`. Tanpa argumen: hari ini.
   */
  date(...data: number[] | [number, number | string, ...number[]] | [string | Date | KDate | DateObject]): DSFormula {
    const date = initDate(...data)
    return this.set(`DATE(${date.year}, ${date.month}, ${date.date})`)
  }

  /**
   * Membuat formula baru dengan isi tertentu, tanpa mengubah object ini.
   * @param newPayload - Isi formula tanpa `=` di depannya.
   */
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
