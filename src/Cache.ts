import { parse, toString } from '@jund-fauz/j-kompact'

/**
 * The cache of the running script (also kept in the script cache): headers, folder ids, file ids and sheet ids.
 */
export type GlobalCache = Record<string, Record<string, any>>

export function getGlobalCache(): GlobalCache {
  if ((globalThis as any)._appCache) return (globalThis as any)._appCache
  const scriptCache = CacheService.getScriptCache(),
    cache = scriptCache.get('MASTER_APP_CACHE');
  (globalThis as any)._appCache = cache ? parse(cache) : {
    headers: {},
    folderIds: {},
    fileIds: {},
    sheetIds: {}
  }
  return (globalThis as any)._appCache
}

/**
 * @param duration - In Hours
 */
export function addToGlobalCache(type: string, cacheKey: string, value: any, duration: number = 6) {
  const cache = getGlobalCache(),
    scriptCache = CacheService.getScriptCache()
  cache[type]![cacheKey] = value
  scriptCache.put('MASTER_APP_CACHE', toString(cache), duration * 3600)
}

export function resetCache() {
  CacheService.getScriptCache().remove('MASTER_APP_CACHE');
  (globalThis as any)._appCache = {
    headers: {},
    folderIds: {},
    fileIds: {},
    sheetIds: {}
  }
}
