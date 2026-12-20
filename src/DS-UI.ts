import { initString, isObject, localize } from '@jund-fauz/j-kompact'
import { ButtonSet, ui } from './Z Type.ts'

export function toast(...params: Array<string | number>) {
  SpreadsheetApp.getActiveSpreadsheet().toast(...(params as [string]))
}

// Menampilkan halaman print
export function show(template: GoogleAppsScript.HTML.HtmlTemplate, data: any, options: { isPrint?: boolean, title?: string, width?: number, height?: number } = {}) {
  const { isPrint = false, title = '', width = 100, height = 100 } = options
  if (isObject(data)) {
    const keys = Object.keys(data)
    keys.forEach(key => (template as any)[key] = data[key])
  } else
    template.data = data
  // noinspection JSUndefinedPropertyAssignment
  template.isPrintMode = isPrint
  const htmlOutput = template.evaluate().setWidth(width).setHeight(height)
  ui().showModalDialog(htmlOutput, isPrint ? localize({ id: "Proses Cetak Berjalan...", en: "Printing..." }) : title)
}

export function templating(template: GoogleAppsScript.HTML.HtmlTemplate, data: any = null): GoogleAppsScript.HTML.HtmlOutput {
  if (data)
    if (isObject(data)) {
      const keys = Object.keys(data)
      keys.forEach(key => (template as any)[key] = data[key])
    } else
      template.data = data
  return template.evaluate()
}

export function alert(content: any, options: { buttonSet?: GoogleAppsScript.Base.ButtonSet, title?: string } = {}): GoogleAppsScript.Base.Button {
  const { buttonSet = ButtonSet().OK, title = '' } = options
  if (typeof content !== 'string')
    content = JSON.stringify(content)
  if (initString(content).includes('[', ']'))
    content = content.replaceAll('[[', '[\n\t[').replaceAll('],[', '],\n[').replaceAll(']]', ']\n\t]')
  return ui().alert(title, content, buttonSet)
}
