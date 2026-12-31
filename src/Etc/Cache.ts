import { parse, toString } from '@jund-fauz/j-kompact'
import type { GlobalCache } from './types/Cache.ts'

export function getGlobalCache(): GlobalCache {
  if (globalThis._appCache) return globalThis._appCache
  const scriptCache = CacheService.getScriptCache(),
    cache = scriptCache.get('MASTER_APP_CACHE');
  globalThis._appCache = cache ? parse(cache) as GlobalCache : {
    headers: {},
    folderIds: {},
    fileIds: {},
    sheetIds: {}
  }
  return globalThis._appCache
}

/**
 * Menyimpan satu nilai ke cache global, di memori dan di script cache.
 * @param type - Kelompok cache: `headers`, `folderIds`, `fileIds`, atau `sheetIds`.
 * @param cacheKey - Key di dalam kelompok itu.
 * @param value - Nilai yang disimpan.
 * @param duration - Masa berlaku seluruh cache di script cache, dalam jam; Apps Script membatasinya sampai 6 (default `6`).
 */
export function addToGlobalCache<Type extends keyof GlobalCache>(type: Type, cacheKey: string, value: GlobalCache[Type][string], duration: number = 6) {
  const cache = getGlobalCache(),
    scriptCache = CacheService.getScriptCache()
  ;(cache[type] as Record<string, GlobalCache[Type][string]>)[cacheKey] = value
  scriptCache.put('MASTER_APP_CACHE', toString(cache), duration * 3600)
}

export function resetCache() {
  CacheService.getScriptCache().remove('MASTER_APP_CACHE');
  globalThis._appCache = {
    headers: {},
    folderIds: {},
    fileIds: {},
    sheetIds: {}
  }
}
