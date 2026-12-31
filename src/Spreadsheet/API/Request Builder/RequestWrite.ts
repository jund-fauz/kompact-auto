import type { SheetsV4 } from '@jund-fauz/google-apps-script-types'
import {
  between, initArray, initObject, isEmpty, isObject, isString, isTypeOf, KArray, type KDate, KObject,
  lazyWrap, localize, log, match, max, notSameWith, Or, parse, repeat, sameWith, subtract, wrap
} from '@jund-fauz/j-kompact'
import { resetCache } from '../../../Etc/Cache.ts'
import { toSheetsAPIColor } from '../Color.ts'
import { KFormula } from '../Formula.ts'
import { fields } from '../Get Fields/Functions.ts'
import { editRange } from '../../Range/Range.ts'
import type { GridRange } from '../../Range/types/Range.ts'
import type {
  CellInput, ColumnType, CopyPasteOptions, DeleteOptions, FindOptions, HeaderPosition, HorizontalAlignment,
  NewSheetName, ProcessRangeOptions, ProtectionResult, RangeOptions, RangeType, RawRange, SheetProtection,
  SheetType, SingleColumnType, SingleRange, SingleSheetType, ValuesCallback, ValuesInput
} from './types/RequestBuilder.ts'
import { me } from '../../Session/Session.ts'
import { getFileIdByName } from '../../../Drive/Drive.ts'
import { syncRoles } from '../../../Drive/Permission.ts'
import { keysOf } from '../../../AppScript/Internal.ts'
import {
  Add, All, Background, BooleanRule, Column, Delete, Filter, Get, GradientRule, InsertRows, MergeAll,
  MergeHorizontally, MergeVertically, Overwrite, PasteNormal, Protection, Raw, Regex, Row, Sheet, Text,
  Update, UserEntered
} from '../../../Etc/Z Type.ts'
import type { ProtectedRangePayload, SheetPropertiesPayload } from '../Get Fields/Payload.ts'
import { spreadsheet, activeSpreadsheetId } from './RequestBase.ts'
import { RequestRead } from './RequestRead.ts'

/**
 * Class yang dibuat `createRequest()`: semua method yang mengubah spreadsheet, dan `run()` yang menjalankannya.
 */
export class SpreadsheetManipulation extends RequestRead {
  /**
   * Nama baru untuk setiap sheet terpilih, sesuai urutan pilihan. Dicek dulu semuanya, sebelum ada request yang terkirim.
   * Daftar sheet dibaca ulang, karena nama yang sudah dipakai bisa belum ada di cache.
   * @param newName - Satu nama (hanya kalau sheet terpilih tepat satu), atau function yang menerima nama sheet dan mengembalikan nama barunya.
   * @param isCopy - `true`: namanya untuk salinan, jadi nama sheet terpilih juga tidak boleh dipakai; `false`: nama sheet terpilih boleh dipakai lagi, misalnya untuk bertukar nama.
   * @internal
   */
  newSheetNames(newName: NewSheetName, isCopy: boolean): string[] {
    if (typeof newName !== 'function' && this.sheet.length > 1)
      throw Error(localize({
        id: `Ada ${this.sheet.length} sheet yang terpilih, jadi nama barunya harus berupa function, misalnya sheet => sheet + ' baru'.`,
        en: `${this.sheet.length} sheets are selected, so the new name must be a function, for example sheet => sheet + ' new'.`
      }))
    const names = Array.from(this.sheet, sheet => (typeof newName === 'function' ? newName(sheet) : newName).toString()),
      // Seperti di Sheets, huruf besar dan kecil dianggap sama
      keys = names.map(name => name.toLowerCase()),
      repeated = names.find((_, index) => keys.indexOf(keys[index]) !== index)
    if (repeated !== undefined)
      throw Error(localize({ id: `Nama baru ${repeated} dipakai untuk lebih dari satu sheet.`, en: `The new name ${repeated} is used for more than one sheet.` }))
    this.readSheetIds()
    const usedKeys = Object.keys(keysOf(this.sheetId)).filter(name => isCopy || !this.sheet.includes(name)).map(name => name.toLowerCase()),
      used = names.find((_, index) => usedKeys.includes(keys[index]))
    if (used !== undefined)
      throw Error(localize({ id: `Nama baru ${used} sudah dipakai sheet lain.`, en: `The new name ${used} is already used by another sheet.` }))
    return names
  }

  /**
   * Langsung menduplikasi setiap sheet terpilih di spreadsheet yang sama, lalu memilih semua salinannya.
   * @param newName - Nama salinannya: string kalau sheet terpilih tepat satu, atau function `(namaSheet) => namaBaru` untuk satu atau beberapa sheet. Error kalau berupa string padahal sheet terpilih lebih dari satu, atau kalau nama barunya kembar atau sudah dipakai sheet lain.
   */
  duplicateSheet(newName: NewSheetName): SpreadsheetManipulation {
    if (!this.sheet.length)
      return this
    const names = this.newSheetNames(newName, true),
      copies = Array.from(this.sheet, sheet => spreadsheet.Sheets.copyTo({ destinationSpreadsheetId: this.spreadsheetId }, this.spreadsheetId, keysOf(this.sheetId)[sheet]!))
    // Nama dari API ("Copy of ...") dulu, supaya pilihannya tetap menunjuk ke salinannya kalau ganti namanya gagal
    copies.forEach(({ title, sheetId }) => this.sheetId.set(title, sheetId))
    this.sheet = initArray(copies.map(({ title }) => title)).castToString()
    return this.applySheetNames(names)
  }

  /**
   * Langsung mengganti nama setiap sheet terpilih via updateSheetProperties request, lalu memilih sheet itu dengan nama barunya.
   * Kalau request-nya gagal, pilihan sheet tetap memakai nama lama.
   * @param newName - Nama barunya: string kalau sheet terpilih tepat satu, atau function `(namaSheet) => namaBaru` untuk satu atau beberapa sheet. Error kalau berupa string padahal sheet terpilih lebih dari satu, atau kalau nama barunya kembar atau sudah dipakai sheet lain.
   */
  renameSheet(newName: NewSheetName): SpreadsheetManipulation {
    if (!this.sheet.length)
      return this
    return this.applySheetNames(this.newSheetNames(newName, false))
  }

  /**
   * Mengirim nama baru sheet terpilih, lalu memilih sheet itu dengan nama barunya. Kalau request-nya gagal, pilihannya tidak berubah.
   * @param names - Nama baru setiap sheet terpilih, sesuai urutan pilihan.
   * @internal
   */
  applySheetNames(names: string[]): SpreadsheetManipulation {
    const oldNames = Array.from(this.sheet),
      rename = (title: string, index: number) => ({
        updateSheetProperties: {
          properties: {
            sheetId: keysOf(this.sheetId)[oldNames[index]],
            title
          },
          fields: 'title'
        }
      }),
      // Sheets API mengganti nama satu per satu dan menolak nama yang masih dipakai sheet lain, misalnya saat dua nama bertukar
      isTaken = names.some((name, index) => oldNames.some((oldName, no) => no !== index && oldName.toLowerCase() === name.toLowerCase())),
      response = this.batchUpdate({
        requests: [
          ...(isTaken ? names.map((_, index) => rename(`#TEMP#${index}_${Date.now()}`, index)) : []),
          ...names.map(rename)
        ]
      })
    this.resetLayoutCache()
    if (!response)
      return this
    /** Memindahkan isi key nama lama ke nama baru; dibuat ulang supaya nama yang saling bertukar tetap benar */
    const renameKeys = (object: KObject<number>): KObject<number> => initObject<number>(Object.fromEntries(
        Object.entries(keysOf(object)).map(([name, value]) => [names[oldNames.indexOf(name)] ?? name, value!])
      ))
    this.sheetId = renameKeys(this.sheetId)
    this.headerRow = renameKeys(this.headerRow)
    this.sheet = initArray(names).castToString()
    // Dibaca ulang oleh protect(): isinya masih memakai nama lama
    delete this.deleteProtections
    return this
  }

  /**
   * Memindahkan fokus cursor aktif ke range A1N target pada sheet aktif.
   * @param to - Range: notasi A1 (`'A1:C5'`), `[baris, kolom, opsi]` (kolom berupa string adalah nama header, opsinya lihat `RangeOptions`), atau array berisi beberapa range. Hanya range pertama yang dipakai.
   */
  moveFocus(to: RangeType): SpreadsheetManipulation {
    this.selectedSheet().setActiveRange(
      this.selectedSheet().getRange(this.processRange(to, { sheet: this.selectedSheet().getName() })[0])
    )
    return this
  }

  /**
   * Mengantrekan tahun di baris 1 dan bulan di baris 2, di kolom terakhir setiap sheet terpilih.
   * @param date - Tanggal dari `initDate()`.
   */
  updateDate(date: KDate): SpreadsheetManipulation {
    this.sheet.forEach(sheet => {
      const column = this.max(Column, { sheet })
      this
        .setValues([1, column], date.year, { sheet })
        .setValues([2, column], date.month, { sheet })
    })
    return this
  }

  /**
   * Langsung memindahkan sheet terpilih ke posisi tertentu, sesuai urutan pilihan.
   * @param position - Posisi sheet pertama, mulai dari 1.
   */
  changeSheetPosition(position: number): SpreadsheetManipulation {
    if (this.sheet.length) {
      const order = this
        .get({ fields: fields().sheets().properties().title().index(), sheet: null })
        .sheets!
        .map(sheet => sheet.properties!)
        .sort((a, b) => subtract(a.index, b.index, { positive: false }))
        .map(properties => properties.title!),
        next = order.filter(name => !this.sheet.includes(name))[position - 1]
      this.batchUpdate({
        requests: this.sheet.map(sheet => {
          const index = next ? order.indexOf(next) : order.length,
            current = order.indexOf(sheet)
          order.splice(current, 1)
          order.splice(index > current ? index - 1 : index, 0, sheet)
          return {
            updateSheetProperties: {
              properties: {
                sheetId: keysOf(this.sheetId)[sheet],
                index
              },
              fields: 'index'
            }
          }
        })
      })
    }
    return this
  }

  /**
   * Langsung memindahkan sheet terpilih ke sebelum sheet tertentu, sesuai urutan pilihan.
   * @param sheet - Nama sheet tujuan. Kalau tidak ada, tidak ada yang dipindahkan.
   */
  placeSheetBefore(sheet: string | number): SpreadsheetManipulation {
    const [target] = this.processSheet([sheet.toString()], null),
      moved = this.sheet.filter(name => name !== target)
    if (!target || !moved.length)
      return this
    const indexes = parse<number>(
      this.get({ sheet: null, fields: 'sheets.properties(title,index)' }).sheets!
        .map(({ properties }) => ({ [properties!.title!]: properties!.index ?? 0 }))
    )
    let index = indexes[target]
    this.batchUpdate({
      requests: moved.map(name => ({
        updateSheetProperties: {
          properties: {
            sheetId: keysOf(this.sheetId)[name],
            // Sheets API menghitung index sebelum pemindahan. Sheet dari kanan menggeser target satu posisi, dari kiri tidak.
            index: indexes[name] > indexes[target] ? index++ : index
          },
          fields: 'index'
        }
      }))
    })
    return this
  }

  /**
   * Mengatur perataan horizontal (horizontalAlignment) pada range via repeatCell request ke seluruh sheet target.
   * @param range - Range: notasi A1 (`'A1:C5'`), `[baris, kolom, opsi]` (kolom berupa string adalah nama header, opsinya lihat `RangeOptions`), atau array berisi beberapa range.
   * @param alignment - `Left`, `Center`, atau `Right`.
   * @param options.sheet - Sheet yang dipakai: satu nama atau array nama (default sheet terpilih).
   * @return SpreadsheetManipulation
   */
  alignHorizontal(range: RangeType, alignment: HorizontalAlignment, options: { sheet?: SheetType } = {}): SpreadsheetManipulation {
    const { sheet = this.sheet } = options,
      processedSheet = this.processSheet(sheet, null)
    return this.addRequests(
      processedSheet.map(sheet => ({
        repeatCell: {
          range: this.toGridRange(sheet, range),
          cell: {
            userEnteredFormat: {
              horizontalAlignment: alignment
            }
          },
          fields: 'userEnteredFormat.horizontalAlignment'
        }
      }))
    )
  }

  /**
   * Menambahkan request mergeCells pada range yang diproses ke seluruh sheet target.
   * @param range - Range: notasi A1 (`'A1:C5'`), `[baris, kolom, opsi]` (kolom berupa string adalah nama header, opsinya lihat `RangeOptions`), atau array berisi beberapa range.
   * @param type - `MergeAll`: jadi satu cell; `MergeVertically`: digabung per kolom; `MergeHorizontally`: digabung per baris (default `MergeAll`).
   */
  merge(range: RangeType, type: typeof MergeAll | typeof MergeVertically | typeof MergeHorizontally = MergeAll): SpreadsheetManipulation {
    return this.addRequests(
      this.processRange(range).map(range => ({
        mergeCells: {
          range: this.toGridRange(range.split('!')[0], range),
          mergeType: type
        }
      }))
    )
  }

  /**
   * Menambahkan request unmergeCells pada range yang diproses ke seluruh sheet target.
   * @param range - Range: notasi A1 (`'A1:C5'`), `[baris, kolom, opsi]` (kolom berupa string adalah nama header, opsinya lihat `RangeOptions`), atau array berisi beberapa range.
   */
  unmerge(range: RangeType): SpreadsheetManipulation {
    return this.addRequests(
      this.processRange(range).map(range => ({
        unmergeCells: {
          range: this.toGridRange(range.split('!')[0], range)
        }
      }))
    )
  }

  /**
   * Mengatur warna teks foreground pada range, mendukung input hex string atau objek RGB.
   * @param range - Range: notasi A1 (`'A1:C5'`), `[baris, kolom, opsi]` (kolom berupa string adalah nama header, opsinya lihat `RangeOptions`), atau array berisi beberapa range.
   * @param color - Warna hex, atau object `{ red, green, blue, alpha }` dengan nilai 0 sampai 1. Object kosong menghapus warnanya.
   * @param type - `Text` untuk warna teks atau `Background` untuk warna latar.
   * @param options.sheet - Sheet yang dipakai: satu nama atau array nama (default sheet terpilih).
   */
  setColor(range: RangeType, color: string | SheetsV4.Color, type: typeof Text | typeof Background, options: { sheet?: SheetType } = {}): SpreadsheetManipulation {
    if (notSameWith(type, Text, Background)) {
      log(localize({ id: 'Tipe:', en: 'Type:' }), type, localize({ id: 'tidak valid. SKIP.', en: 'is not valid. SKIP.' }))
      return this
    }
    const { sheet = this.sheet } = options,
      processedSheet = this.processSheet(sheet, null)
    const sheetsColor = typeof color === 'string' ? toSheetsAPIColor(color) : color,
      isColorEmpty = isEmpty(sheetsColor as Record<string, number>)
    if (!('alpha' in sheetsColor) && !isColorEmpty)
      sheetsColor.alpha = 1
    const buildColor = () => {
      switch (type) {
        case Text:
          return {
            cell: {
              userEnteredFormat: isColorEmpty
                ? {}
                : {
                  textFormat: {
                    foregroundColor: sheetsColor
                  }
                }
            },
            fields: 'userEnteredFormat.textFormat.foregroundColor'
          }
        case Background:
          return {
            cell: {
              userEnteredFormat: isColorEmpty
                ? {}
                : {
                  backgroundColor: sheetsColor
                }
            },
            fields: 'userEnteredFormat.backgroundColor'
          }
      }
    }
    return this.addRequests(
      processedSheet.map(sheet => ({
        repeatCell: {
          range: this.toGridRange(sheet, range),
          ...buildColor()
        }
      }))
    )
  }

  /**
   * Mengantrekan aturan conditional formatting untuk setiap range.
   * @param range - Range: notasi A1 (`'A1:C5'`), `[baris, kolom, opsi]` (kolom berupa string adalah nama header, opsinya lihat `RangeOptions`), atau array berisi beberapa range.
   * @param type - `BooleanRule` (format kalau kondisi terpenuhi) atau `GradientRule` (gradasi warna).
   * @param rule - Object aturan Sheets API yang sesuai dengan `type`.
   */
  addConditionalFormatting(range: RangeType, type: typeof BooleanRule | typeof GradientRule, rule: SheetsV4.BooleanRule | SheetsV4.GradientRule): SpreadsheetManipulation {
    return this.addRequests(
      this.processRange(range).map(range => ({
        addConditionalFormatRule: {
          rule: {
            // API menerima satu GridRange, bukan daftar
            ranges: this.toGridRange(range.split('!')[0], range) as GridRange[],
            [type]: rule
          }
        }
      }))
    )
  }

  /**
   * Mengubah lebar pixel kolom tertentu via updateDimensionProperties request. Kolom berupa string adalah nama header.
   * @param columns - Nomor kolom mulai dari 1 atau nama header, satu atau array.
   * @param sizeInPixel - Lebar kolom dalam piksel.
   * @param options.headerRow - Nomor baris header untuk nama header (default baris header sheet itu dari opsi `headerRow` atau `setHeaderRow()`, kalau tidak ada `1`).
   * @param options.headerOrder - Nama header berarti kolom ke-n dengan nama itu; error kalau tidak ada (default `1`).
   * @param options.isLastHeader - `true`: nama header berarti kolom terakhir dengan nama itu, `headerOrder` tidak dipakai (default `false`).
   */
  resize(columns: ColumnType, sizeInPixel: number, options: HeaderPosition = {}): SpreadsheetManipulation {
    const toProcessedColumns = (initArray(columns) as KArray<SingleColumnType>).unique()

    return this.addRequests(
      this.sheet.flatMap((sheet: string) => toProcessedColumns.map(nameOrNumber => {
        const column = this.columnNumber(nameOrNumber, sheet, options)
        return {
          updateDimensionProperties: {
            range: {
              sheetId: keysOf(this.sheetId)[sheet],
              dimension: 'COLUMNS' as const,
              startIndex: column - 1,
              endIndex: column
            },
            properties: {
              pixelSize: sizeInPixel
            },
            fields: 'pixelSize'
          }
        }
      }))
    )
  }

  /**
   * Menambahkan request autoFill pada range untuk mengisi pola data secara otomatis.
   * @param range - Range: notasi A1 (`'A1:C5'`), `[baris, kolom, opsi]` (kolom berupa string adalah nama header, opsinya lihat `RangeOptions`), atau array berisi beberapa range. Data yang sudah ada di dalamnya jadi pola.
   */
  autoFill(range: RangeType): SpreadsheetManipulation {
    return this.addRequests(this.sheet.map(sheet => ({
      autoFill: {
        range: this.toGridRange(sheet, range),
        useAlternateSeries: false
      }
    })))
  }

  /**
   * Replikasi Find & Replace (Ctrl+H) via findReplace request, mendukung regex, matchCase, matchEntire.
   * @param options.find - Teks yang dicari. Kalau kosong, tidak ada yang diantrekan (default string kosong).
   * @param options.replace - Teks penggantinya (default string kosong).
   * @param options.range - Range tempat mencari (default `null`: seluruh `sheet`).
   * @param options.matchEntire - `true`: seluruh isi cell harus sama dengan teks yang dicari; `false`: cukup mengandung (default `false`).
   * @param options.matchCase - `true`: huruf besar dan kecil dibedakan (default `false`).
   * @param options.regex - `true`: teks yang dicari dibaca sebagai regular expression (default `false`).
   * @param options.includeFormula - `true`: teks formula ikut dicari (default `false`).
   * @param options.sheet - Sheet tempat mencari; `All` tanpa `range` berarti semua sheet (default sheet terpilih).
   * @param options.except - Nama sheet yang dilewati (default `null`: tidak ada).
   */
  replace(options: { find?: string, replace?: string, range?: RangeType, sheet?: SheetType, except?: SheetType } & FindOptions = {}): SpreadsheetManipulation {
    const {
      find = '',
      replace = '',
      range = null,
      matchEntire = false,
      matchCase = false,
      regex = false,
      includeFormula = false,
      sheet = this.sheet,
      except = null
    } = options
    if (!find) return this
    if (regex && matchEntire)
      log(localize({ id: 'Pemberitahuan: Variabel matchEntire Anda tidak akan digunakan karena Anda sudah memakai regex', en: 'Notice: your matchEntire option will not be used because you already use a regex' }))
    const request: SheetsV4.FindReplaceRequest = {
      find: find.toString(),
      replacement: replace.toString()
    }
    if (matchCase)
      request.matchCase = true
    if (matchEntire)
      request.matchEntireCell = true
    if (regex)
      request.searchByRegex = true
    if (includeFormula)
      request.includeFormulas = true
    if (!range) {
      if (sameWith<SheetType>(All, sheet, (sheet as SingleSheetType[])[0], { logic: Or, withLog: this.withLog } as {} as SheetType)) {
        request.allSheets = true
        return this.addRequests({ findReplace: request })
      }
      return this.addRequests(this.processSheet(sheet, except).map(sheet => ({
        findReplace: {
          ...request,
          sheetId: keysOf(this.sheetId)[sheet]
        }
      })))
    }
    return this.addRequests(
      this.processRange(range, { sheet, except }).map(range => ({
        findReplace: { ...request, range: this.toGridRange(...(range.split('!') as [string, string])) }
      }))
    )
  }

  /**
   * Menghapus sheet, proteksi, filter, baris, atau kolom berdasarkan tipe dengan opsi include/except.
   * Sheet, baris, dan kolom langsung dihapus tanpa menunggu `run()`.
   * @param type - `Sheet`, `Row`, `Column`, `Protection`, atau `Filter`.
   * @param options.include - Hanya sheet ini yang diproses; pilihan sheet di object ini ikut berubah (default `null`: semua sheet terpilih).
   * @param options.except - Sheet yang dilewati; pilihan sheet di object ini ikut berubah (default `null`: tidak ada).
   * @param options.number - Untuk `Row` dan `Column`, wajib: satu nomor mulai dari 1, atau `[pertama, terakhir]` (default `null`).
   * @param options.key - Untuk `Protection`: hanya proteksi dengan deskripsi ini (default `null`: semua proteksi).
   * @param options.range - Untuk `Protection`: range yang dikirim saat membaca proteksi (default `null`: seluruh sheet).
   */
  delete(type: typeof Row | typeof Column | typeof Sheet | typeof Protection | typeof Filter, options: DeleteOptions = {}): SpreadsheetManipulation {
    const { include = null, except = null, number = null, key = null, range = null } = options,
      sheet = this.sheet

    if (include && except)
      log(localize({ id: 'WARNING! Sintaks redundan. Pilih antara \'include\' ataupun \'except\'', en: 'WARNING! Redundant syntax. Choose either \'include\' or \'except\'' }))
    if (include) {
      const included = lazyWrap(include) as SingleSheetType[]
      sheet.change(sheet => included.includes(sheet))
    }
    if (except) {
      const excluded = lazyWrap(except) as SingleSheetType[]
      sheet.change(sheet => !excluded.includes(sheet))
    }

    if (!sheet.length)
      return this

    switch (type) {
      case Sheet:
        this.batchUpdate({
          requests: sheet.map(sheet => ({
            deleteSheet: {
              sheetId: keysOf(this.sheetId)[sheet]
            }
          })),
          withoutRetry: true
        })
        resetCache()
        break
      case Protection:
        this.addRequests(
          (this.get({
            fields: `sheets(protectedRanges(protectedRangeId${key ? ',description' : ''}))`,
            ranges: range,
            sheet
          }).sheets || [])
            .flatMap((sheet: SheetsV4.Sheet) => sheet.protectedRanges || [])
            .filter((prot: SheetsV4.ProtectedRange) => prot?.protectedRangeId && (key ? prot.description === key : true))
            .map((protection: SheetsV4.ProtectedRange) => {
              log(localize({ id: 'Menghapus proteksi', en: 'Deleting the protection' }), protection.protectedRangeId)
              if (protection.description)
                delete protection.description
              return {
                deleteProtectedRange: protection
              }
            })
        )
        break
      // @ts-expect-error: sengaja lanjut ke default
      case Filter:
        this.addRequests(
          sheet.map(sheet => ({
            clearBasicFilter: {
              sheetId: keysOf(this.sheetId)[sheet]
            }
          }))
        )
      default:
        if (notSameWith(type, Row, Column) || !number) {
          log(localize({ id: 'Nomor baris belum didefinisikan atau tipe tidak valid. Skip', en: 'The row number is not defined or the type is not valid. Skip' }))
          return this
        }
        const [first, last] = typeof number === 'number' ? repeat(number, 2) : number
        this.batchUpdate({
          requests: sheet.map(sheet => ({
            deleteDimension: {
              range: {
                sheetId: keysOf(this.sheetId)[sheet],
                dimension: type as typeof Row | typeof Column,
                startIndex: first - 1,
                endIndex: last
              }
            }
          })),
          withoutRetry: true
        })
        this.resetLayoutCache()
        break
    }
    return this
  }

  /**
   * Menyalin range dari sourceSheet ke targetSheet dengan pasteType tertentu (format/formula/normal).
   *
   * Catatan: kalau `range` memakai nama header, pastikan semua sheet terpilih punya header itu. Sheet yang tidak punya
   * dilewati sebagai sumber, dan kalau sumbernya tersisa 1, `targetRange` di sheet itu terisi data dari sheet lain.
   * @param range - Range sumber. Range: notasi A1 (`'A1:C5'`), `[baris, kolom, opsi]` (kolom berupa string adalah nama header, opsinya lihat `RangeOptions`), atau array berisi beberapa range.
   * @param options.pasteType - Yang ditempel: `PasteNormal` (semuanya), `PasteValues`, `PasteFormula`, `PasteFormat`, `PasteDataValidation`, `PasteConditionalFormatting`, atau `PasteNoBorders` (default `PasteNormal`).
   * @param options.targetRange - Range tujuan (default `null`: sama dengan `range`).
   * @param options.sourceSheet - Sheet asal (default sheet terpilih pertama, atau semua sheet terpilih kalau `targetRange` diisi).
   * @param options.targetSheet - Sheet tujuan (default sheet terpilih selain `sourceSheet`, atau semua sheet terpilih kalau `targetRange` diisi tanpa `sourceSheet`).
   */
  copyPaste(range: RangeType, options: CopyPasteOptions = {}): SpreadsheetManipulation {
    const {
      pasteType = PasteNormal,
      targetRange = null,
      sourceSheet = targetRange ? this.sheet : this.sheet.get(1) as string,
      targetSheet = targetRange && !options.sourceSheet ? this.sheet : this.sheet.filter(name => name !== sourceSheet),
    } = options
    const
      sourceRanges = this.processRange(range, { sheet: sourceSheet }),
      targetRanges = this.processRange(targetRange ?? sourceRanges, { sheet: targetSheet })
    log({ sourceSheet, targetSheet })
    if (!sourceRanges.length)
      return this
    const sameLength = sourceRanges.length === targetRanges.length
    if (sourceRanges.length > 1 && !sameLength && sameWith(sourceSheet, targetSheet)) {
      log(localize({ id: 'Jumlah target range & sumber range tidak sama. SKIP.', en: 'Count of target range(s) and source range(s) is different. SKIP.' }))
      return this
    }
    let sourceIndex = 0
    return this.addRequests(targetRanges.map((rangeWithSheet, no) => {
      const [sourceSheet, sourceRange] = (sameLength ? sourceRanges[no] : (sourceRanges[sourceIndex] ?? sourceRanges[(sourceIndex = 0)])).split('!'),
        [targetSheet, targetRange] = rangeWithSheet.split('!')
      sourceIndex++
      return {
        copyPaste: {
          source: this.toGridRange(sourceSheet, sourceRange),
          destination: this.toGridRange(targetSheet, targetRange ?? sourceRange),
          pasteType
        }
      }
    }))
  }

  /**
   * Mengatur format tanggal pada range via repeatCell numberFormat request ke seluruh sheetId target.
   * @param range - Range: notasi A1 (`'A1:C5'`), `[baris, kolom, opsi]` (kolom berupa string adalah nama header, opsinya lihat `RangeOptions`), atau array berisi beberapa range.
   * @param format - Pola tanggal Sheets, misalnya `dd/mm/yyyy`.
   */
  formatDate(range: RangeType, format: string): SpreadsheetManipulation {
    const add = (sheet: string) => ({
      repeatCell: {
        range: this.toGridRange(sheet, range),
        cell: {
          userEnteredFormat: {
            numberFormat: {
              type: 'DATE' as const,
              pattern: format
            }
          }
        },
        fields: 'userEnteredFormat.numberFormat'
      }
    })
    return this.addRequests(this.sheet.map(add))
  }

  /**
   * Menyembunyikan atau menampilkan sheet/baris/kolom via updateSheetProperties atau updateDimensionProperties.
   * Kolom berupa string adalah nama header, dicari di setiap sheet.
   * @param type - `Sheet`, `Row`, atau `Column`.
   * @param view - `true` menampilkan, `false` menyembunyikan.
   * @param options.columnOrRow - Baris atau kolom pertama, mulai dari 1, atau nama header untuk kolom; wajib untuk `Row` dan `Column` (default `null`).
   * @param options.count - Jumlah baris atau kolom (default `1`).
   * @param options.except - Untuk `Sheet`: nama sheet yang tidak diubah (default `null`: tidak ada).
   * @param options.headerRow - Nomor baris header untuk nama header (default baris header sheet itu dari opsi `headerRow` atau `setHeaderRow()`, kalau tidak ada `1`).
   * @param options.headerOrder - Nama header berarti kolom ke-n dengan nama itu; error kalau tidak ada (default `1`).
   * @param options.isLastHeader - `true`: nama header berarti kolom terakhir dengan nama itu, `headerOrder` tidak dipakai (default `false`).
   */
  toggleView(type: typeof Sheet | typeof Row | typeof Column, view: boolean, options: { columnOrRow?: number | string, count?: number, except?: SheetType } & HeaderPosition = {}): SpreadsheetManipulation {
    const { columnOrRow = null, count = 1, except = null } = options
    if (!this.sheet)
      return this
    if (notSameWith(type, Sheet, Row, Column)) {
      log(localize({ id: 'Tipe', en: 'Type' }), type, localize({ id: 'tidak valid. Proses hide diskip.', en: 'is not valid. Hiding is skipped.' }))
      return this
    }
    if (type === Sheet) {
      const excluded = lazyWrap(except) as Array<SingleSheetType | null>,
        add = (sheet: string) => ({
          updateSheetProperties: {
            properties: {
              sheetId: keysOf(this.sheetId)[sheet],
              hidden: !view
            },
            fields: 'hidden'
          }
        })
      return this.addRequests(this.sheet.filter(sheet => !excluded.includes(sheet)).map(add))
    } else {
      const add = (sheet: string) => {
        const startIndex = (type === Column ? this.columnNumber(columnOrRow as SingleColumnType, sheet, options) : columnOrRow as number) - 1
        return {
          updateDimensionProperties: {
            range: {
              sheetId: keysOf(this.sheetId)[sheet],
              dimension: type,
              startIndex,
              endIndex: startIndex + count
            },
            properties: {
              hiddenByUser: !view
            },
            fields: 'hiddenByUser'
          }
        }
      }
      return this.addRequests(this.sheet.map(add))
    }
  }

  /**
   * Langsung menyisipkan baris atau kolom baru setelah posisi tertentu dengan opsi inherit format.
   * Angka mulai dari 1, string adalah nama header (hanya untuk kolom).
   * @param columnOrRow - Nomor baris atau kolom mulai dari 1, atau nama header untuk kolom. Yang baru disisipkan setelahnya.
   * @param type - `Column` untuk kolom atau `Row` untuk baris.
   * @param options.count - Jumlah baris atau kolom baru (default `1`).
   * @param options.inherit - `true`: format mengikuti baris atau kolom sebelumnya; `false`: mengikuti yang sesudahnya (default `true`).
   * @param options.headerRow - Nomor baris header untuk nama header (default baris header sheet itu dari opsi `headerRow` atau `setHeaderRow()`, kalau tidak ada `1`).
   * @param options.headerOrder - Nama header berarti kolom ke-n dengan nama itu; error kalau tidak ada (default `1`).
   * @param options.isLastHeader - `true`: nama header berarti kolom terakhir dengan nama itu, `headerOrder` tidak dipakai (default `false`).
   */
  insertAfter(columnOrRow: number | string, type: typeof Column | typeof Row, options: { count?: number, inherit?: boolean } & HeaderPosition = {}): SpreadsheetManipulation {
    if (notSameWith(type, Column, Row))
      throw Error(localize({ id: `Tipe ${type} tidak valid`, en: `The type ${type} is not valid` }))
    if (isString(columnOrRow) && type === Row)
      throw Error(localize({ id: `Baris ${columnOrRow} tidak valid`, en: `The row ${columnOrRow} is not valid` }))

    const { count = 1, inherit = true } = options,
      add = (sheet: string) => {
        const startIndex = this.columnNumber(columnOrRow, sheet, options)
        return {
          insertDimension: {
            range: {
              sheetId: keysOf(this.sheetId)[sheet],
              dimension: type,
              startIndex,
              endIndex: startIndex + count
            },
            inheritFromBefore: inherit
          }
        }
      },
      requests = this.sheet.map(add)
    if (!requests.length)
      return this
    this.batchUpdate({ requests, withoutRetry: true })
    this.resetLayoutCache()
    return this
  }

  /**
   * Langsung memindahkan baris atau kolom ke posisi `to`. Angka adalah indeks mulai dari 0, string adalah nama header (hanya untuk kolom).
   * @param columnOrRow - Baris atau kolom pertama yang dipindahkan: indeks mulai dari 0, atau nama header untuk kolom.
   * @param type - `Column` untuk kolom atau `Row` untuk baris.
   * @param to - Posisi tujuan, dihitung sebelum pemindahan: indeks mulai dari 0, atau nama header (ditaruh sebelum kolom itu).
   * @param options.sheet - Sheet yang dipakai: satu nama atau array nama (default sheet terpilih).
   * @param options.count - Jumlah baris atau kolom yang dipindahkan (default `1`).
   * @param options.headerRow - Nomor baris header untuk nama header di `columnOrRow` dan `to` (default baris header sheet itu dari opsi `headerRow` atau `setHeaderRow()`, kalau tidak ada `1`).
   * @param options.headerOrder - Nama header di `columnOrRow` berarti kolom ke-n dengan nama itu; error kalau tidak ada (default `1`).
   * @param options.isLastHeader - `true`: nama header di `columnOrRow` berarti kolom terakhir dengan nama itu, `headerOrder` tidak dipakai (default `false`).
   * @param options.toHeaderOrder - Sama dengan `headerOrder`, untuk nama header di `to` (default `1`).
   * @param options.isToLastHeader - Sama dengan `isLastHeader`, untuk nama header di `to` (default `false`).
   */
  move(columnOrRow: number | string, type: typeof Column | typeof Row, to: number | string, options: { sheet?: SheetType, count?: number, toHeaderOrder?: number, isToLastHeader?: boolean } & HeaderPosition = {}) {
    if (notSameWith(type, Column, Row))
      throw Error(localize({ id: `Tipe ${type} tidak valid`, en: `The type ${type} is not valid` }))
    if (type === Row)
      for (const row of [columnOrRow, to])
        if (isString(row))
          throw Error(localize({ id: `Baris ${row} tidak valid`, en: `The row ${row} is not valid` }))

    const { sheet = this.sheet, count = 1, headerRow, headerOrder, isLastHeader, toHeaderOrder, isToLastHeader } = options,
      /** Nama header jadi indeksnya di sheet itu, mulai dari 0; angka memang sudah berupa indeks */
      indexOf = (position: number | string, sheet: string, header: HeaderPosition) => isString(position) ? this.columnNumber(position, sheet, header) - 1 : position,
      requests = this.processSheet(sheet, null).map(sheet => {
        const startIndex = indexOf(columnOrRow, sheet, { headerRow, headerOrder, isLastHeader })
        return {
          moveDimension: {
            source: {
              sheetId: keysOf(this.sheetId)[sheet],
              dimension: type,
              startIndex,
              endIndex: startIndex + count
            },
            destinationIndex: indexOf(to, sheet, { headerRow, headerOrder: toHeaderOrder, isLastHeader: isToLastHeader })
          }
        }
      })

    if (requests.length) {
      this.batchUpdate({ requests, withoutRetry: true })
      this.resetLayoutCache()
    }

    return this
  }

  /**
   * Langsung menyisipkan cell baru pada range dengan shiftDimension Column atau Row.
   * @param range - Range: notasi A1 (`'A1:C5'`), `[baris, kolom, opsi]` (kolom berupa string adalah nama header, opsinya lihat `RangeOptions`), atau array berisi beberapa range.
   * @param type - `Column`: cell lama bergeser ke kanan; `Row`: bergeser ke bawah.
   */
  insertCell(range: RangeType, type: typeof Column | typeof Row): SpreadsheetManipulation {
    if (!type)
      throw Error(localize({ id: 'Tipe belum didefinisikan', en: 'The type is not defined' }))
    else if (notSameWith(type, Column, Row))
      throw Error(localize({ id: `Tipe ${type} tidak valid.`, en: `The type ${type} is not valid.` }))
    const requests = this.processRange(range).map(range => ({
      insertRange: {
        range: this.toGridRange(...(range.split('!') as [string, string])),
        shiftDimension: type
      }
    }))
    log(requests)
    if (!requests.length)
      return this
    this.batchUpdate({ requests, withoutRetry: true })
    this.resetLayoutCache()
    return this
  }

  /**
   * Menerapkan basic filter pada range berdasarkan kolom dan kriteria tertentu.
   * @param ranges - Range: notasi A1 (`'A1:C5'`), `[baris, kolom, opsi]` (kolom berupa string adalah nama header, opsinya lihat `RangeOptions`), atau array berisi beberapa range.
   * @param column - Kolom yang difilter: nomor mulai dari 1 atau nama header, satu atau array.
   * @param criteria - Object `FilterCriteria` Sheets API, dipakai untuk semua kolom itu.
   * @param options.resetFilter - `true`: filter lama di sheet itu dihapus dulu; `false`: tidak (default `true`).
   * @param options.headerRow - Nomor baris header untuk `column` (default `headerRow` di opsi `ranges`, kalau tidak ada baris header sheet itu, kalau tidak ada `1`).
   * @param options.headerOrder - Nama header di `column` berarti kolom ke-n dengan nama itu; `headerOrder` di opsi `ranges` hanya untuk range-nya (default `1`).
   * @param options.isLastHeader - `true`: nama header di `column` berarti kolom terakhir dengan nama itu, `headerOrder` tidak dipakai (default `isLastHeader` di opsi `ranges`, kalau tidak ada `false`).
   */
  filter(ranges: RangeType, column: ColumnType, criteria: SheetsV4.FilterCriteria, options: { resetFilter?: boolean } & HeaderPosition = {}): SpreadsheetManipulation {
    const rangeOptions: { headerRow?: number, isLastHeader?: boolean } = {}
    if (typeof ranges !== 'string') {
      const lastItem = (ranges as SingleRange[]).at(-1),
        lastOfFirst = (ranges as RawRange[]).every(Array.isArray) ? (ranges as RawRange[])[0].at(-1) : null,
        { headerRow = keysOf(this.headerRow)[this.sheet.join(', ')] ?? 1, isLastHeader = false } = (
          isObject(lastItem) ? lastItem : isObject(lastOfFirst) ? lastOfFirst : {}
        ) as RangeOptions
      rangeOptions.headerRow = headerRow
      rangeOptions.isLastHeader = isLastHeader
    }
    const processedRanges = this.processRange(ranges),
      columnObject = this.sheet.mapToObject(sheet => ({
        [keysOf(this.sheetId)[sheet]!]: isTypeOf('string', column) ? this.column(column as string | string[], {
          headerRow: options.headerRow ?? rangeOptions.headerRow,
          headerOrder: options.headerOrder,
          isLastHeader: options.isLastHeader ?? rangeOptions.isLastHeader,
          sheet
        }) : column as number | number[]
      })) as unknown as KObject<number | number[]>
    log('Filter\nRange:', processedRanges)
    const { resetFilter = true } = options,
      gridRanges = processedRanges.map(range => this.toGridRange(...(range.split('!') as [string, string])))

    if (resetFilter)
      this.addRequests(
        gridRanges.map(gridRange => ({
          clearBasicFilter: {
            sheetId: gridRange.sheetId
          }
        }))
      )

    this.addRequests(
      gridRanges.map(gridRange => ({
        setBasicFilter: {
          filter: {
            range: gridRange,
            criteria: (initArray(keysOf(columnObject)[gridRange.sheetId!]) as KArray<number>).mapToObject(column => ({
              [column - 1]: criteria
            })) as unknown as Record<string, SheetsV4.FilterCriteria>
          }
        }
      }))
    )
    return this
  }

  /**
   * Mengunci range/sheet dengan proteksi, mendukung editors, description, unprotectedRange, dan auto-delete proteksi lama.
   * @param options.description - Deskripsi proteksi (default string kosong: tanpa deskripsi).
   * @param options.editors - Email yang boleh mengedit, satu atau array (default email user yang aktif). Yang tidak mengandung `@` dianggap alamat Gmail: `budi` jadi `budi@gmail.com`.
   * @param options.deleteOldProtection - `true`: proteksi lama di dalam range itu, atau proteksi seluruh sheet, dihapus dulu; `false`: dibiarkan (default `true`).
   * @param options.range - Range yang dikunci (default `null`: seluruh sheet terpilih).
   * @param options.unprotectedRange - Range yang tetap bisa diedit; hanya dipakai tanpa `range` (default `null`: tidak ada).
   */
  protect(options: { description?: string, editors?: string | string[], deleteOldProtection?: boolean, range?: RangeType, unprotectedRange?: RangeType } = {}): SpreadsheetManipulation {
    const {
      description = '',
      editors = me(),
      deleteOldProtection = true
    } = options
    const addConfig: SheetsV4.ProtectedRange[] = [],
      deleteConfig: KArray<number> = KArray.init([])
    let sheets: SheetsV4.Sheet[] | undefined
    const { range = null, unprotectedRange = null } = options,
      ranges = range ? this.processRange(range) : null,
      unprotectedA1 = unprotectedRange ? this.processRange(unprotectedRange) : null
    if (!this.sheet && !ranges)
      return this
    const gridRanges = parse<GridRange>(
      ranges
        ? ranges.map(range => ({ [range]: this.toGridRange(...(range.split('!') as [string, string])) }))
        : this.sheet.map(sheet => ({ [sheet]: { sheetId: keysOf(this.sheetId)[sheet] } }))
    )
    if (deleteOldProtection) {
      if (!this.deleteProtections)
        this.deleteProtections = this.get({ fields: `sheets(properties(title),protectedRanges(protectedRangeId,range))` }).sheets
      sheets = this.deleteProtections
    }

    /** Nama sheet -> range yang tetap bisa diedit, hanya kalau seluruh sheet dikunci */
    const unprotectedRanges = !ranges && unprotectedA1
      ? parse<GridRange[]>(
        this.sheet.map(sheet => ({
          [sheet]: unprotectedA1.filter(range => range.startsWith(sheet + '!')).map(range => this.toGridRange(sheet, range))
        }))
      )
      : null

    /** @param range - Notasi A1 lengkap dengan sheet-nya, atau nama sheet */
    const protect = (range: string) => {
      const gridRange = gridRanges[range]
      if (deleteOldProtection) {
        const targetSheet = sheets!.length > 1 ? sheets!.find((sheet: SheetsV4.Sheet) => sheet.properties!.title === (range.includes('!') ? range.split('!')[0] : range)) : sheets![0]
        if (targetSheet?.protectedRanges) {
          const targetProt = targetSheet.protectedRanges.filter(prot =>
            range.includes('!')
              ? between(gridRange.startRowIndex!, [prot.range!.startRowIndex!, prot.range!.endRowIndex ?? 1e9], gridRange.endRowIndex ?? 1e9, ['<=<', '<<='])
              && between(gridRange.startColumnIndex!, [prot.range!.startColumnIndex!, prot.range!.endColumnIndex ?? 1e9], gridRange.endColumnIndex ?? 1e9, ['<=<', '<<='])
              : Object.keys(prot.range!).every(key => key === 'sheetId')
          )
          if (targetProt.length)
            deleteConfig.flatPush(...targetProt.map(prot => prot.protectedRangeId!))
        }
      }
      const toInput: SheetsV4.ProtectedRange = {
        range: gridRange
      }
      if (description)
        toInput.description = description
      if (editors)
        toInput.editors = {
          users: lazyWrap(editors).map(editor => {
            if (!editor.includes('@'))
              editor += '@gmail.com'
            return editor
          })
        }
      if (unprotectedRanges)
        toInput.unprotectedRanges = unprotectedRanges[range]
      addConfig.push(toInput)
      log(localize({ id: 'Mengunci range / sheet', en: 'Locking the range / sheet' }), range)
    }

    (ranges ?? this.sheet).forEach(range => protect(range))

    this.addRequests(
      deleteConfig.map(id => ({
        deleteProtectedRange: {
          protectedRangeId: id
        }
      })),
      addConfig.map((config: SheetsV4.ProtectedRange) => ({
        addProtectedRange: {
          protectedRange: config
        }
      }))
    )
    return this
  }

  /**
   * Membaca proteksi berdasarkan deskripsinya (`Get`), atau mengantrekan perubahannya: menambah (`Add`), mengganti (`Update`), atau menghapus (`Delete`) editor.
   * @param description - Deskripsi yang sama persis; string kosong mencari proteksi tanpa deskripsi.
   * @param action - `Get`, `Add`, `Update`, atau `Delete`. `Delete` tanpa `editors` menghapus proteksinya.
   * @param options.editors - Email editor yang ditambah, dipasang, atau dihapus (default `[]`).
   */
  rangeProtection<Action extends typeof Get | typeof Add | typeof Update | typeof Delete>(description: string, action: Action, options: { editors?: string[] } = {}): ProtectionResult<Action> {
    const { editors = [] } = options,
      baseField = fields().sheets().protectedRange().id().description(),
      getField = () => match<string, ProtectedRangePayload | SheetPropertiesPayload>(action, [
        [action => (action === Delete && !!editors.length) || action === Add, () => baseField.editors()],
        [Get, () => baseField.editors().then().properties().title()],
        [Update, baseField]
      ]),
      prots = this
        .get({ fields: getField() })
        .sheets!
        .flatMap((sheet: SheetsV4.Sheet) => {
          const result: SheetProtection[] = (sheet.protectedRanges ?? []).filter(prot => description ? prot.description === description : !prot.description)
          if (action === Get)
            result.forEach(prot => {
              prot.sheet = sheet.properties!.title
            })
          return result
        }),
      getEditors = (protEditors: string[] | undefined): string[] | undefined => {
        switch (action) {
          case Add:
            return protEditors!.concat(editors)
          case Update:
            return editors
          case Delete:
            return protEditors!.delete(editors)
        }
      },
      getPayload = (prot: SheetProtection): SheetsV4.Request => action === Delete && !editors.length
        ? ({
          deleteProtectedRange: {
            protectedRangeId: prot.protectedRangeId
          }
        })
        : ({
          updateProtectedRange: {
            protectedRange: {
              protectedRangeId: prot.protectedRangeId,
              editors: {
                users: getEditors(prot.editors?.users)
              }
            },
            fields: 'editors'
          }
        })
    return (action === Get
      ? initArray(prots)
      : this.addRequests(prots.map(getPayload))) as ProtectionResult<Action>
  }

  /**
   * Untuk sementara masih langsung run.
   * @param otherSpreadsheetName - Nama lengkap spreadsheet sumber di Drive.
   * @param options.asViewer - `true`: semua orang jadi `reader`; `false`: role sama dengan di spreadsheet sumber (default `false`).
   */
  copyEditorFrom(otherSpreadsheetName: string, options: { asViewer?: boolean } = {}) {
    const { asViewer = false } = options
    syncRoles(getFileIdByName(otherSpreadsheetName), this.spreadsheetId, asViewer)
  }

  /**
   * Mengosongkan nilai pada range menggunakan batchClear via addEmptyValueRequests.
   * @param ranges - Range: notasi A1 (`'A1:C5'`), `[baris, kolom, opsi]` (kolom berupa string adalah nama header, opsinya lihat `RangeOptions`), atau array berisi beberapa range.
   * @param options.sheet - Sheet yang dipakai: satu nama atau array nama (default sheet terpilih).
   * @param options.except - Nama sheet yang dilewati (default `null`: tidak ada).
   * @param options.includeInvalid - `true`: range yang headernya tidak ada tetap disertakan sebagai `<sheet>!#SKIP#`; `false`: range itu dibuang (default `false`).
   * @param options.withoutSheet - `true`: range tanpa nama sheet; `false`: diawali nama sheet (default `false`).
   */
  empty(ranges: RangeType, options: ProcessRangeOptions = {}): SpreadsheetManipulation {
    return this.addEmptyValueRequests(this.processRange(ranges, options))
  }

  /**
   * Menulis satu nilai ke satu atau banyak range, mendukung function callback untuk dynamic values, dan mendukung multi-range dengan distribusi values otomatis.
   * Range terbuka diisi sampai baris terakhir (`A2:C`) atau kolom terakhir (`A2:4`) yang ada isinya di sheet itu.
   * @param ranges - Range: notasi A1 (`'A1:C5'`), `[baris, kolom, opsi]` (kolom berupa string adalah nama header, opsinya lihat `RangeOptions`), atau array berisi beberapa range.
   * @param values - Satu value untuk semua cell, array untuk satu baris (atau satu item per range, sama untuk setiap sheet), array 2D, atau function `(sheet, hurufKolom, baris)` yang mengembalikan salah satunya.
   * @param options.sheet - Sheet yang dipakai: satu nama atau array nama (default sheet terpilih).
   * @param options.except - Nama sheet yang dilewati (default `null`: tidak ada).
   * @param options.includeInvalid - `true`: range yang headernya tidak ada tetap disertakan sebagai `<sheet>!#SKIP#`; `false`: range itu dibuang (default `false`).
   * @param options.withoutSheet - `true`: range tanpa nama sheet; `false`: diawali nama sheet (default `false`).
   * @param options.isRaw - Diterima, tapi belum berefek: pakai `inputAsRaw()` (default `false`).
   */
  setValues(ranges: RangeType, values: ValuesInput, options: ProcessRangeOptions & { isRaw?: boolean } = {}): SpreadsheetManipulation {
    const isValuesArray: boolean = Array.isArray(values),
      isValues2d: boolean = isValuesArray && (values as CellInput[]).every(Array.isArray),
      isRangesAnArray = this.isRangesAnArray(ranges),
      { isRaw = false, ...rest } = options
    if (isRangesAnArray && isTypeOf('string', ...ranges as SingleRange[]) && isValues2d && (ranges as SingleRange[]).length !== (values as CellInput[]).length)
      throw Error(localize({ id: 'Jumlah value dan range yang dimasukkan sebagai parameter tidak sama.', en: 'The number of values and ranges given as parameters is not the same.' }))
    /** Satu cell, satu baris, array 2D, atau daftar array 2D, dengan setiap `KFormula` sudah di-build */
    const payloadParse = <Input extends ValuesInput>(value: Input): Input => {
      switch (true) {
        case value instanceof KFormula:
          return value.build() as Input
        case Array.isArray(value):
          return (value as CellInput[]).map(payloadParse) as Input
        default:
          return value
      }
    }
    const parsed = typeof values === 'function' ? null : payloadParse(values),
      { sheet = this.sheet, except = null, includeInvalid = false, withoutSheet = false } = rest,
      // Range yang headernya tidak ada baru dibuang setelah dipasangkan, supaya value range lain tidak bergeser
      processedRanges = this.processRange(ranges, { ...rest, includeInvalid: true }),
      /** Jumlah range di setiap sheet: urutan value-nya diulang dari awal untuk setiap sheet */
      rangesPerSheet = withoutSheet ? processedRanges.length : processedRanges.length / this.processSheet(sheet, except).length
    this.addValueRequests(
      processedRanges.map((range, no) => ({ range, no: no % rangesPerSheet })).filter(({ range }) => includeInvalid || !range.endsWith('#SKIP#')).map(({ range, no }) => {
        const kRange = editRange(range),
          sheet = () => SpreadsheetApp.openById(this.spreadsheetId).getSheetByName(kRange.sheet)!
        let rowCount = kRange.rowCount(),
          columnCount = kRange.columnCount()
        if (rowCount === Infinity)
          rowCount = max(sheet().getLastRow() - (kRange.row() || 1) + 1, 1)
        else if (columnCount === Infinity)
          columnCount = max(sheet().getLastColumn() - (kRange.column() || 1) + 1, 1)
        if (typeof values === 'function') {
          const calculatedValues = (values as ValuesCallback)(range.split('!')[0], kRange.column({ isLetter: true }), kRange.row()),
            isCalculated2d: boolean = Array.isArray(calculatedValues) && (calculatedValues as CellInput[]).every(Array.isArray)
          return {
            range,
            values: isCalculated2d
              ? calculatedValues as CellInput[][]
              : repeat(Array.isArray(calculatedValues) ? calculatedValues as CellInput[] : repeat(calculatedValues as CellInput, columnCount), rowCount)
          }
        }
        const items = parsed as Array<CellInput | CellInput[] | CellInput[][]>
        return {
          range,
          values: ((isValues2d && isRangesAnArray)
            ? (items[no] as CellInput[])?.every(Array.isArray)
              ? items[no]
              : repeat(items[no], rowCount)
            : isValues2d
              ? items
              : repeat(isValuesArray ? (isRangesAnArray ? wrap(items[no]) : items) : repeat(parsed as CellInput, columnCount), rowCount)) as CellInput[][]
        }
      })
    )
    return this
  }

  /**
   * Menulis baris baru tepat di bawah baris terakhir tabel yang ada di sebuah range. Langsung ditulis ke sheet saat dipanggil, jadi tidak perlu `run()` (beda dengan `setValues()`, yang baru ditulis saat `run()`).
   * @param range - Range tabelnya: notasi A1 atau `[baris, kolom, opsi]`. Kalau ada beberapa sheet, hanya yang pertama.
   * @param values - Array 2D berisi baris yang ditambahkan.
   * @param options.sheet - Sheet yang dipakai: satu nama atau array nama (default sheet terpilih).
   * @param options.except - Nama sheet yang dilewati (default `null`: tidak ada).
   * @param options.includeInvalid - `true`: range yang headernya tidak ada tetap disertakan sebagai `<sheet>!#SKIP#`; `false`: range itu dibuang (default `false`).
   * @param options.withoutSheet - `true`: range tanpa nama sheet; `false`: diawali nama sheet (default `false`).
   * @param options.isRaw - `true`: value disimpan apa adanya; `false`: diproses seperti diketik user (default `false`).
   * @param options.overwrite - `true`: menimpa cell setelah tabel; `false`: menyisipkan baris baru (default `false`).
   */
  append(range: SingleRange, values: CellInput[][], options: ProcessRangeOptions & { isRaw?: boolean, overwrite?: boolean } = {}): SpreadsheetManipulation | void {
    const { isRaw = false, overwrite = false, ...restOptions } = options,
      [target] = this.processRange(range, restOptions)
    if (!target)
      return
    spreadsheet.Values.append({ values }, this.spreadsheetId, target, {
      valueInputOption: isRaw ? Raw : UserEntered,
      insertDataOption: overwrite ? Overwrite : InsertRows
    })
  }

  /**
   * Menandai flag untuk auto-grant IMPORTRANGE permission pada saat run dieksekusi.
   * @param range - Range berisi ID spreadsheet sumber (default `null`: dicari dari semua formula `IMPORTRANGE`).
   */
  grant(range: RangeType | null = null): SpreadsheetManipulation {
    this.customRequests.grant = range ? this.processRange(range) : null
    return this
  }

  /**
   * Mengeksekusi seluruh queued requests (clear, values update, batchUpdate) secara berurutan dan mengembalikan responses.
   * @param params - Argumen tambahan yang diteruskan ke `afterRun`.
   */
  run(...params: unknown[]): SheetsV4.Response[] {
    this.deleteInvalidRequest()
    const total = this.requests.length + this.valueRequests.length + this.emptyValueRequests.length
    while (this.emptyValueRequests.length) {
      log(localize({ id: 'Mengeksekusi', en: 'Executing' }), Math.min(this.batch, this.emptyValueRequests.length), 'values clear')
      spreadsheet.Values.batchClear({ ranges: this.emptyValueRequests.splice(0, this.batch) }, this.spreadsheetId)
    }
    if (this.updateValueFirst) {
      this.processEdit()
      this.processRequest(...params)
    } else {
      this.processRequest(...params)
      this.processEdit()
    }
    // Dibaca ulang oleh protect(): proteksi di spreadsheet bisa sudah berubah
    delete this.deleteProtections
    if (total)
      log(localize({ id: 'Berhasil mengeksekusi', en: 'Executed' }), total, localize({ id: 'request pada spreadsheet', en: 'request(s) on the spreadsheet' }), this.spreadsheet)
    else
      log(localize({ id: 'Request kosong, tidak ada yang perlu dieksekusi', en: 'No request, nothing to execute' }))
    const customRequestKeys = Object.keys(this.customRequests)
    if (customRequestKeys.length) {
      customRequestKeys.forEach(key => {
        switch (key) {
          case 'grant':
            const token = ScriptApp.getOAuthToken(),
              sources = new Set<string>(),
              ranges = this.customRequests.grant

            if (ranges)
              this
                .values<string>(ranges, { sheet: ranges.map(range => range.split('!')[0]).unique() } as {})
                .forEach(value => sources.add(value))
            else
              SpreadsheetApp
                .openById(this.spreadsheetId)
                .createTextFinder('IMPORTRANGE')
                .matchFormulaText(true)
                .findAll()
                .forEach(range => {
                  const formula = range.getFormula()
                  if (formula) {
                    for (const match of formula.matchAll(Regex.Importrange.SpreadsheetId)) {
                      const raw = match[2]
                      let id = raw
                      if (raw?.includes('/')) {
                        const parts = raw.split('/d/')
                        if (parts.length > 1)
                          id = parts[1].split('/')[0]
                        else
                          continue
                      }
                      if (id?.length > 10)
                        sources.add(id)
                    }
                  }
                })

            if (sources.size === 0) {
              log(localize({ id: 'Tidak ditemukan IMPORTRANGE dalam file ini.', en: 'No IMPORTRANGE found in this file.' }))
              return
            }

            // Siapkan request secara paralel
            const sourceIds = Array.from(sources)
            const requests = sourceIds.map(id => ({
              url: `https://docs.google.com/spreadsheets/d/${this.spreadsheetId || activeSpreadsheetId()}/externaldata/addimportrangepermissions?donorDocId=${id}`,
              method: 'post' as const,
              headers: { Authorization: `Bearer ${token}` },
              muteHttpExceptions: true
            }))
            // Eksekusi HTTP request secara massal
            const responses = UrlFetchApp.fetchAll(requests)
            let success = 0, fail = 0

            responses.forEach((res, no) => {
              const code = res.getResponseCode()
              if (code === 200) {
                success++
                log('✅ donorDocId:', sourceIds[no])
              } else {
                fail++
                log('❌ donorDocId:', sourceIds[no], '\n  Response Code:', code, '\n  Detail: ', res.getContentText())
              }
            })
            log(localize({ id: `grantAllImportrange selesai — Berhasil: ${success}, Gagal: ${fail}, Total: ${responses.length}`, en: `grantAllImportrange done — Succeeded: ${success}, Failed: ${fail}, Total: ${responses.length}` }))
            delete this.customRequests.grant
            break
        }
      })
    }
    return this.responses
  }
}
