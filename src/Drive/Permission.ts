import type { DriveV3 } from '@jund-fauz/google-apps-script-types'
import { localize } from '@jund-fauz/j-kompact'
import { retryValue } from '../AppScript/Internal.ts'

/**
 * Menyalin izin akses sebuah file Drive ke file lain, kecuali pemiliknya, tanpa email notifikasi.
 * @param spreadsheetSourceId - ID file yang izinnya disalin.
 * @param spreadsheetTargetId - ID file yang menerima izin.
 * @param asViewer - `true`: semua orang jadi `reader`; `false`: role sama dengan di file sumber (default `false`).
 */
export function syncRoles(spreadsheetSourceId: string, spreadsheetTargetId: string, asViewer: boolean = false) {
  if (!spreadsheetSourceId || !spreadsheetTargetId)
    throw Error(localize({ id: `⚠️ copyRoles dibatalkan: sourceId="${spreadsheetSourceId}", targetId="${spreadsheetTargetId}"`, en: `⚠️ copyRoles cancelled: sourceId="${spreadsheetSourceId}", targetId="${spreadsheetTargetId}"` }))

  const token = ScriptApp.getOAuthToken(), batchUrl = 'https://www.googleapis.com/batch/drive/v3',
    boundary = `batch_api_boundary_${new Date().getTime()}`
  let payload = ''

  // Ambil izin yang sudah ada di target supaya tidak dobel
  const existingPermissions: DriveV3.Permission[] = retryValue(() => Drive!.Permissions!.list(spreadsheetTargetId, {
    fields: 'permissions(emailAddress)',
    supportsAllDrives: true
  }).permissions, { waitingInSec: 2 }) || [], existingMap = new Map<string, string | undefined>()
  existingPermissions.forEach(perm => (perm.emailAddress || perm.type) && existingMap.set((perm.emailAddress || perm.type)!.toLowerCase(), perm.role))

  ;Drive!.Permissions!.list(spreadsheetSourceId, {
    fields: 'permissions(emailAddress, role, type, domain)',
    supportsAllDrives: true
  }).permissions!.forEach((permission: DriveV3.Permission, no: number) => {
    if (permission.role === 'owner') return
    const key = (permission.emailAddress || permission.type)!.toLowerCase()
    const existingRole = existingMap.get(key)
    // Lewati kalau izinnya sudah ada di target
    if (existingRole) {
      Logger.log(localize({ id: `⏭️ Skip (Akses sudah memadai): ${key} [${existingRole}]`, en: `⏭️ Skip (access is already enough): ${key} [${existingRole}]` }))
      return
    }
    payload += `--${boundary}\r\nContent-Type: application/http\r\nContent-ID: item_${no}\r\n\r\nPOST https://www.googleapis.com/drive/v3/files/${spreadsheetTargetId}/permissions?supportsAllDrives=true&sendNotificationEmail=false HTTP/1.1\r\nContent-Type: application/json\r\n\r\n${JSON.stringify({
      role: asViewer ? 'reader' : (permission.role || 'reader'),
      type: 'user',
      emailAddress: permission.emailAddress
    })}\r\n\r\n`
  })

  if (payload) {
    payload += `--${boundary}--\r\n\r\n`

    const response = UrlFetchApp.fetch(batchUrl, {
      method: 'post',
      contentType: `multipart/mixed boundary=${boundary}`,
      payload,
      headers: {
        Authorization: `Bearer ${token}`
      },
      muteHttpExceptions: true
    })

    if (response.getResponseCode() === 200)
      Logger.log(localize({ id: `Berhasil mensinkronkan email antar spreadsheet`, en: `Synced the emails between the spreadsheets` }))
    else
      throw Error(`Response code: ${response.getResponseCode()}\nDetail: ${response.getContentText()}`)
  }
}
