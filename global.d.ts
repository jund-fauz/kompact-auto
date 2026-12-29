// The methods j-kompact adds to Array.prototype (its own global.d.ts is not part of the package types)
import type { KArray } from '@jund-fauz/j-kompact'
import type { GlobalCache } from './src/Cache.types.ts'

declare global {
  /** The cache of the running script, set by `getGlobalCache()` */
  var _appCache: GlobalCache | undefined

  interface Array<T> {
    asKArray(): KArray<T>
    lazyFlat(): Array<T>
    delete(...values: Array<T | T[]>): Array<T>
  }
}

export {}
