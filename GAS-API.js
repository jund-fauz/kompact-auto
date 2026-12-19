/**
 * @param {Object} jsonResponse
 * @return {GoogleAppsScript.Content.TextOutput}
 */
function response(jsonResponse) {
  return ContentService
    .createTextOutput(JSON.stringify(jsonResponse))
    .setMimeType(ContentService.MimeType.JSON)
}

/**
 * @param {Object} data
 * @return {GoogleAppsScript.Content.TextOutput}
 */
function successResponse(data) {
  return response({code: 200, data})
}

/**
 * @param {string} errorMessage
 * @param {number} code
 * @return {GoogleAppsScript.Content.TextOutput}
 */
function failResponse(errorMessage, code = 500) {
  return response({code, error: errorMessage})
}

/**
 * @param {GoogleAppsScript.Events.DoPost} e
 * @return {Object}
 */
function getPayload(e) {
  return JSON.parse(e.postData.contents)
}