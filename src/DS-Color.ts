import type { SheetsV4 } from '@jund-fauz/google-apps-script-types'

/**
 * Mengubah warna hex menjadi warna yang didukung oleh payload Sheets API
 * @param color - Warna hex 3 atau 6 digit, dengan atau tanpa `#`. Tidak dicek: teks yang bukan hex jadi hitam.
 */
export function toSheetsAPIColor(color: string): SheetsV4.Color {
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
