import { isObject, KObject, localize } from '@jund-fauz/j-kompact'
import { initString } from './JS-String.ts'
import { ButtonSet, ui } from './Z Type.ts'
import type { JsonSerializable } from './GAS-API.types.ts'

export function toast(...params: [string, string?, (number | null)?]) {
  SpreadsheetApp.getActiveSpreadsheet().toast(...(params as [string, string, number | null]))
}

/**
 * The variables of a template, read by its scriptlets.
 * @internal
 */
export function fieldsOf(template: GoogleAppsScript.HTML.HtmlTemplate): Record<string, JsonSerializable> {
  return template as unknown as Record<string, JsonSerializable>
}

/**
 * The keys and values of a plain object or a `KObject`.
 * @internal
 */
export function plainOf(data: JsonSerializable): Record<string, JsonSerializable> {
  return data instanceof KObject ? data.object : data as Record<string, JsonSerializable>
}

// Menampilkan halaman print
export function show(template: GoogleAppsScript.HTML.HtmlTemplate, data: JsonSerializable, options: { isPrint?: boolean, title?: string, width?: number, height?: number } = {}) {
  const { isPrint = false, title = '', width = 100, height = 100 } = options
  if (isObject(data)) {
    Object.assign(fieldsOf(template), plainOf(data))
  } else
    fieldsOf(template).data = data
  // noinspection JSUndefinedPropertyAssignment
  fieldsOf(template).isPrintMode = isPrint
  const htmlOutput = template.evaluate().setWidth(width).setHeight(height)
  ui().showModalDialog(htmlOutput, isPrint ? localize({ id: "Proses Cetak Berjalan...", en: "Printing..." }) : title)
}

export function templating(template: GoogleAppsScript.HTML.HtmlTemplate, data: JsonSerializable = null): GoogleAppsScript.HTML.HtmlOutput {
  if (data)
    if (isObject(data)) {
      Object.assign(fieldsOf(template), plainOf(data))
    } else
      fieldsOf(template).data = data
  return template.evaluate()
}

export function alert(content: JsonSerializable, options: { buttonSet?: GoogleAppsScript.Base.ButtonSet, title?: string } = {}): GoogleAppsScript.Base.Button {
  const { buttonSet = ButtonSet().OK, title = '' } = options
  if (typeof content !== 'string')
    content = JSON.stringify(content)
  if (initString(content).includes('[', ']'))
    content = content.replaceAll('[[', '[\n\t[').replaceAll('],[', '],\n[').replaceAll(']]', ']\n\t]')
  return ui().alert(title, content, buttonSet)
}
