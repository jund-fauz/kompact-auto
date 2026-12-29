import { parseJson } from './GAS-Functionality.ts'
import type { JsonSerializable, JsonValue } from './GAS-API.types.ts'

export function response(jsonResponse: JsonSerializable): GoogleAppsScript.Content.TextOutput {
  return ContentService
    .createTextOutput(JSON.stringify(jsonResponse))
    .setMimeType(ContentService.MimeType.JSON)
}

export function successResponse(data: JsonSerializable): GoogleAppsScript.Content.TextOutput {
  return response({code: 200, data})
}

export function failResponse(errorMessage: string, code: number = 500): GoogleAppsScript.Content.TextOutput {
  return response({code, error: errorMessage})
}

export function getPayload<T = JsonValue>(e: GoogleAppsScript.Events.DoPost): T {
  return parseJson(e.postData.contents) as T
}
