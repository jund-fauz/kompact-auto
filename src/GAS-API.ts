import { parseJson } from './GAS-Functionality.ts'
import type { JsonSerializable, JsonValue } from './GAS-API.types.ts'

/**
 * Membuat respons JSON untuk `doGet()` / `doPost()`.
 * @param jsonResponse - Nilai yang ditulis sebagai JSON.
 */
export function response(jsonResponse: JsonSerializable): GoogleAppsScript.Content.TextOutput {
  return ContentService
    .createTextOutput(JSON.stringify(jsonResponse))
    .setMimeType(ContentService.MimeType.JSON)
}

/**
 * Respons JSON `{ code: 200, data }`.
 * @param data - Isi field `data`.
 */
export function successResponse(data: JsonSerializable): GoogleAppsScript.Content.TextOutput {
  return response({code: 200, data})
}

/**
 * Respons JSON `{ code, error }`. Status HTTP-nya tetap 200.
 * @param errorMessage - Isi field `error`.
 * @param code - Isi field `code` (default `500`).
 */
export function failResponse(errorMessage: string, code: number = 500): GoogleAppsScript.Content.TextOutput {
  return response({code, error: errorMessage})
}

/**
 * Membaca body request POST sebagai JSON. Error kalau body-nya bukan JSON yang valid.
 * @param e - Object event dari `doPost(e)`.
 */
export function getPayload<T = JsonValue>(e: GoogleAppsScript.Events.DoPost): T {
  return parseJson(e.postData.contents) as T
}
