import { KString as BaseKString } from '@jund-fauz/j-kompact'
import { getFileIdByName } from '../Drive/Drive.ts'

/**
 * `KString` dari j-kompact, ditambah method Google Drive.
 * Di hasil build Apps Script, class ini memakai nama `KString` dan punya j-kompact diganti nama.
 */
export class KString<T extends string = string> extends BaseKString<T> {
  /** Mencari ID file Google Sheets yang namanya persis sama dengan teks ini, di seluruh Drive. Error kalau tidak ada. */
  searchFile(): string {
    return getFileIdByName(this.toString())
  }
}

/**
 * Membuat `KString`.
 * @param value - Nilai yang diubah jadi teks.
 */
export function initString(value: string | number | boolean | Date | String): KString {
  return new KString(value)
}
