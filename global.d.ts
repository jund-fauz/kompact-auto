// Method yang ditambahkan j-kompact ke Array.prototype (global.d.ts miliknya tidak ikut tipe paketnya)
import type { KArray } from '@jund-fauz/j-kompact'
import type { GlobalCache } from './src/Etc/types/Cache.ts'

declare global {
  /** Cache script yang sedang berjalan, diisi oleh `getGlobalCache()` */
  var _appCache: GlobalCache | undefined

  interface Array<T> {
    asKArray(): KArray<T>
    lazyFlat(): Array<T>
    delete(...values: Array<T | T[]>): Array<T>
  }
}

export {}
