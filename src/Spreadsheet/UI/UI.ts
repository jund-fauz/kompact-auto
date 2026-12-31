import { isObject, KObject, localize } from '@jund-fauz/j-kompact'
import { initString } from '../../Etc/JS-String.ts'
import { ButtonSet, ui } from '../../Etc/Z Type.ts'
import type { JsonSerializable } from '../../AppScript/types/API.ts'

/**
 * Menampilkan toast di spreadsheet yang aktif.
 * @param params - Berurutan: pesan, judul (opsional), dan lama tampil dalam detik (opsional).
 */
export function toast(...params: [string, string?, (number | null)?]) {
  SpreadsheetApp.getActiveSpreadsheet().toast(...(params as [string, string, number | null]))
}

/**
 * Variabel sebuah template, yang dibaca scriptlet-nya.
 * @param template - Template HTML yang variabelnya dibaca atau diisi.
 * @internal
 */
export function fieldsOf(template: GoogleAppsScript.HTML.HtmlTemplate): Record<string, JsonSerializable> {
  return template as unknown as Record<string, JsonSerializable>
}

/**
 * Key dan value sebuah object biasa atau `KObject`.
 * @param data - Object biasa atau `KObject`.
 * @internal
 */
export function plainOf(data: JsonSerializable): Record<string, JsonSerializable> {
  return data instanceof KObject ? data.object : data as Record<string, JsonSerializable>
}

// Menampilkan halaman print
/**
 * Mengisi template HTML lalu menampilkannya di dialog modal. `isPrintMode` di template berisi nilai `isPrint`.
 * @param template - Template dari `HtmlService`.
 * @param data - Object biasa atau `KObject`: setiap key jadi variabel template. Nilai lain masuk ke variabel `data`.
 * @param options.isPrint - `true`: judul dialog jadi `Proses Cetak Berjalan...` dan `title` tidak dipakai (default `false`).
 * @param options.title - Judul dialog (default string kosong).
 * @param options.width - Lebar dialog dalam piksel (default `100`).
 * @param options.height - Tinggi dialog dalam piksel (default `100`).
 */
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

/**
 * Mengisi template HTML dan mengembalikan hasilnya tanpa menampilkannya.
 * @param template - Template dari `HtmlService`.
 * @param data - Object biasa atau `KObject`: setiap key jadi variabel template. Nilai lain masuk ke variabel `data`; nilai falsy (`0`, `''`, `false`) tidak diisi (default `null`).
 */
export function templating(template: GoogleAppsScript.HTML.HtmlTemplate, data: JsonSerializable = null): GoogleAppsScript.HTML.HtmlOutput {
  if (data)
    if (isObject(data)) {
      Object.assign(fieldsOf(template), plainOf(data))
    } else
      fieldsOf(template).data = data
  return template.evaluate()
}

/**
 * Menampilkan dialog alert dan mengembalikan tombol yang diklik.
 * @param content - Isi dialog. Yang bukan string ditulis sebagai JSON.
 * @param options.buttonSet - Tombol dialog, salah satu nilai `ButtonSet()` (default `ButtonSet().OK`).
 * @param options.title - Judul dialog (default string kosong).
 */
export function alert(content: JsonSerializable, options: { buttonSet?: GoogleAppsScript.Base.ButtonSet, title?: string } = {}): GoogleAppsScript.Base.Button {
  const { buttonSet = ButtonSet().OK, title = '' } = options
  if (typeof content !== 'string')
    content = JSON.stringify(content)
  if (initString(content).includes('[', ']'))
    content = content.replaceAll('[[', '[\n\t[').replaceAll('],[', '],\n[').replaceAll(']]', ']\n\t]')
  return ui().alert(title, content, buttonSet)
}
