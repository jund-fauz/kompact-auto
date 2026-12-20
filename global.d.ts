// The methods j-kompact adds to Array.prototype (its own global.d.ts is not part of the package types)
import type { KArray } from '@jund-fauz/j-kompact'

declare global {
  interface Array<T> {
    asKArray<T>(): KArray<T>
    lazyFlat(): Array<T>
    delete(...values: any[]): Array<T>
  }
}

export {}
