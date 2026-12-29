import type { DriveV3 } from '@jund-fauz/google-apps-script-types'
import { initArray, initObject, log, templateLogError, type KArray, type KObject } from '@jund-fauz/j-kompact'
import { addToGlobalCache, getGlobalCache } from './Cache.ts'
import { retryValue } from './GAS-Functionality.ts'
import { CacheType, Folder, Spreadsheet } from './Z Type.ts'

const config = {
  includeItemsFromAllDrives: true,
  supportsAllDrives: true,
  fields: "files(id)",
}, customConfig = {
  pageSize: 1,
}

/**
 * Mendapatkan Folder id dari path
 * @param path Path folder (dimulai dengan /). Contoh: "/Folder1/SubFolder2/SubFolder3"
 * @return ID Folder atau null jika tidak ditemukan
 */
export function getFolderIdFromPath(path: string, options: { isSharedAccount?: boolean, withLog?: boolean } = {}): string | null {
  const cache = getGlobalCache(), { isSharedAccount = false, withLog = true } = options
  if (!cache.folderIds[path]) {
    if (withLog)
      log('Function: getFolderIdFromPath\nisSharedAccount:', isSharedAccount)
    const parts = path.split('/').filter(part => part.length),
      execute = (folder: string) => {
        const q = `name = '${folder.replace(/'/g, "\\'")}' and mimeType = '${Folder}' and trashed = false${!isSharedAccount || parentId !== 'root' ? ` and '${parentId}' in parents` : ''}`
        if (withLog)
          log('Query:', q)
        parentId = retryValue(() => (Drive!.Files!.list({ q, ...customConfig, ...config }) as DriveV3.FileList).files![0]!.id, { waitingInSec: 3 })
      }
    let parentId: string | null | undefined = 'root'
    for (const folder of parts)
      execute(folder)
    if (parentId === 'root')
      return null
    else
      addToGlobalCache(CacheType.FolderIds, path, parentId as string)
    if (withLog)
      log('Result:', cache.folderIds[path])
  }
  return cache.folderIds[path]
}

/**
 * @param name Nama harus lengkap dan sama agar file sesuai yang diharapkan
 * @param type Menggunakan MimeType
 */
export function getFileIdByName(name: string, type: string = Spreadsheet, options: { folderPath?: string, folderId?: string, isSharedAccount?: boolean, withLog?: boolean, notRequiredToFound?: boolean } = {}): string | null {
  const cache = getGlobalCache(), { folderPath = '', folderId = '', isSharedAccount = false, withLog = true, notRequiredToFound = false } = options, cacheKey = folderPath + name
  if (!cache.fileIds[cacheKey]) {
    let parentId: string | null = null
    if (folderId)
      parentId = folderId
    else if (folderPath)
      parentId = getFolderIdFromPath(folderPath, { isSharedAccount })
    try {
      let q = `name = '${name.replace(/'/g, "\\'")}' and trashed = false and mimeType = '${type}'`
      if (parentId)
        q += ` and '${parentId}' in parents`
      if (withLog)
        log('Function: getFileIdByName\nQuery:', q)
      const result = retryValue(() => (Drive!.Files!.list({ q, ...customConfig, ...config }) as DriveV3.FileList)?.files?.[0]?.id)
      if (withLog)
        log('Result:', result)
      if (result != null)
        addToGlobalCache(CacheType.FileIds, cacheKey, result)
      else
        if (notRequiredToFound)
          return null
        else
          { // noinspection ExceptionCaughtLocallyJS
            throw Error(`Drive.Files.list return ${result}`)
          }
    } catch (e) {
      templateLogError(e as Error, 'getFileIdByName')
    }
  }
  return cache.fileIds[cacheKey]
}

export function getFileIdsIn(path: string, options: { ownedBy?: string | null, withLog?: boolean, isSharedAccount?: boolean, withName?: boolean } = {}): KArray<string> | KObject<string> {
  const { ownedBy = null, withLog = true, isSharedAccount = false, withName = false } = options,
    parentFolderId: string | null = path.includes('/') ? retryValue(() => getFolderIdFromPath(path, { isSharedAccount, withLog })) : path
  let results: KArray<string> | KObject<string> = initObject<string>()
  try {
    let q = `'${parentFolderId}' in parents and trashed = false`
    if (ownedBy)
      q += ` and '${ownedBy}' in owners`
    const files = retryValue(() => initArray((Drive!.Files!.list({ q, ...config, fields: `files(id${withName ? ',name' : ''})` }) as DriveV3.FileList).files as DriveV3.File[]))
    if (!withName)
      results = files!.map(file => file.id!)
    else
      results.set(files!.mapToObject(file => ({ [file.name!]: file.id! })) as unknown as KObject<string>)
  } catch (e) {
    templateLogError(e as Error, 'getFilesIn')
  }
  return results
}
