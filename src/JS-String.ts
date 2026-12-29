import { KString as BaseKString } from '@jund-fauz/j-kompact'
import { getFileIdByName } from './F-Drive.ts'

/**
 * `KString` of j-kompact with a Google Drive method.
 * In the Apps Script build, this class takes the name `KString` and j-kompact's one is renamed.
 */
export class KString<T extends string = string> extends BaseKString<T> {
  searchFile(): string | null {
    return getFileIdByName(this.toString())
  }
}

export function initString(value: string | number | boolean | Date | String): KString {
  return new KString(value)
}
