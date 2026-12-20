export function response(jsonResponse: object): GoogleAppsScript.Content.TextOutput {
  return ContentService
    .createTextOutput(JSON.stringify(jsonResponse))
    .setMimeType(ContentService.MimeType.JSON)
}

export function successResponse(data: any): GoogleAppsScript.Content.TextOutput {
  return response({code: 200, data})
}

export function failResponse(errorMessage: string, code: number = 500): GoogleAppsScript.Content.TextOutput {
  return response({code, error: errorMessage})
}

export function getPayload(e: GoogleAppsScript.Events.DoPost): any {
  return JSON.parse(e.postData.contents)
}
