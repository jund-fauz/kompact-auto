import type { DriveV3 } from '@jund-fauz/google-apps-script-types'
import { initArray, initObject, log, templateLogError, type KArray, type KObject } from '@jund-fauz/j-kompact'
import { addToGlobalCache, getGlobalCache } from '../Etc/Cache.ts'
import { retryValue } from '../AppScript/Internal.ts'
import { CacheType, Folder, Spreadsheet } from '../Etc/Z Type.ts'

const config = {
  includeItemsFromAllDrives: true,
  supportsAllDrives: true,
  fields: "files(id)",
}, customConfig = {
  pageSize: 1,
}

/**
 * Mendapatkan Folder id dari path
 * @param path - Nama-nama folder yang dipisah `/`, misalnya `/Folder1/SubFolder2/SubFolder3`.
 * @param options.isSharedAccount - `true`: folder pertama di path dicari di semua yang bisa diakses, termasuk yang dibagikan; `false`: harus ada di root My Drive (default `false`).
 * @param options.withLog - `true`: mencetak query dan hasilnya ke log; `false`: tidak mencetaknya (default `true`).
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
 * Mencari ID file di Drive dari namanya. ID yang ketemu disimpan di cache.
 * @param name - Nama lengkap file, harus sama persis.
 * @param type - MIME type file (default `Spreadsheet`: Google Sheets).
 * @param options.folderPath - Path folder tempat file berada; tidak dipakai kalau `folderId` diisi (default string kosong: seluruh Drive).
 * @param options.folderId - ID folder tempat file berada (default string kosong: memakai `folderPath`).
 * @param options.isSharedAccount - Untuk mencari `folderPath`. `true`: folder pertama di path dicari di semua yang bisa diakses, termasuk yang dibagikan; `false`: harus ada di root My Drive (default `false`).
 * @param options.withLog - `true`: mencetak query dan hasilnya ke log; `false`: tidak mencetaknya (default `true`).
 * @param options.notRequiredToFound - `true`: mengembalikan `null` kalau file tidak ada; `false`: error (default `false`).
 */
export function getFileIdByName(name: string, type?: string, options?: { folderPath?: string, folderId?: string, isSharedAccount?: boolean, withLog?: boolean, notRequiredToFound?: false }): string

export function getFileIdByName(name: string, type?: string, options?: { folderPath?: string, folderId?: string, isSharedAccount?: boolean, withLog?: boolean, notRequiredToFound?: boolean }): string | null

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

/**
 * ID semua file dan subfolder yang langsung ada di sebuah folder.
 * @param path - Path folder (mengandung `/`) atau ID folder (tanpa `/`).
 * @param options.ownedBy - Email pemilik: hanya item miliknya yang diambil (default `null`: semua pemilik).
 * @param options.withLog - Untuk pencarian folder dari path. `true`: mencetak log; `false`: tidak (default `true`).
 * @param options.isSharedAccount - `true`: folder pertama di path dicari di semua yang bisa diakses, termasuk yang dibagikan; `false`: harus ada di root My Drive (default `false`).
 * @param options.withName - `true`: `KObject` nama ke ID; `false`: `KArray` berisi ID (default `false`).
 */
export function getFileIdsIn(path: string, options: { ownedBy?: string | null, withLog?: boolean, isSharedAccount?: boolean, withName: true }): KObject<string>

export function getFileIdsIn(path: string, options?: { ownedBy?: string | null, withLog?: boolean, isSharedAccount?: boolean, withName?: false }): KArray<string>

export function getFileIdsIn(path: string, options?: { ownedBy?: string | null, withLog?: boolean, isSharedAccount?: boolean, withName?: boolean }): KArray<string> | KObject<string>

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
