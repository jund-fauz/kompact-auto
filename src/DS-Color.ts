/**
 * Mengubah warna hex menjadi warna yang didukung oleh payload Sheets API
 */
export function toSheetsAPIColor(color: string): GoogleAppsScript.Sheets.Schema.Color {
  if (color.includes('#'))
    color = color.replaceAll('#', '')
  if (color.length === 3)
    color = color.split('').map(c => c + c).join('')
  const int = parseInt(color, 16)
  return {
    red: ((int >> 16) & 255) / 255,
    green: ((int >> 8) & 255) / 255,
    blue: (int & 255) / 255
  }
}
