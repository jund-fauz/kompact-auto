/*
 * Kasus tes live yang menggantikan tes dengan API tiruan (tests/gas-mock.ts, sudah dihapus).
 * Kerangkanya ada di Uji Kerangka.js. Data sheet A dan B ada di ujiData().
 */

/* ================= Bagian 9: konstruktor dan membaca ================= */

function ujiBagian9(k) {
  ujiJalankan(k, 'bagian9', function (k) {
    ujiKasus(k, 'createRequest', 'instance, ID sheet, dan cache-nya', { baca: true, api: [5, 0] }, function (cek) {
      resetCache()
      var r = ujiR(k)
      cek(true, r instanceof SpreadsheetManipulation)
      ;[k.A, k.B].forEach(function (n) {
        cek(ujiApiSheetId(k, n), r.sheetId.object[n], 'sheetId')
        cek(r.sheetId.object[n], getGlobalCache().sheetIds[k.id][n], 'cache')
      })
    })

    ujiKasus(k, 'createRequest / selectSheet / selectedItem', 'null dan Active dengan setActiveSpreadsheet()', { baca: true, batasan: true, api: [3, 0] }, function (cek) {
      var ss = SpreadsheetApp.openById(k.id)
      SpreadsheetApp.setActiveSpreadsheet(ss)
      ss.setActiveSheet(ss.getSheetByName(k.B))
      ss.getSheetByName(k.B).setActiveRange(ss.getSheetByName(k.B).getRange('B2'))
      var r = createRequest(null, k.A, { withLog: false })
      cek(k.id, r.spreadsheetId)
      cek([k.B], ujiPilihan(r.selectSheet(Active)))
      cek({ sheet: k.B, range: 'B2', column: 'B', row: 2, value: 'Eka' }, r.selectedItem())
    })

    ujiKasus(k, 'values', 'satu baris: daftar rata, Vertical beberapa range, dan Header', { baca: true, api: [7, 0] }, function (cek) {
      var r = ujiR(k, k.A)
      cek(['Ani', '20', 'Bogor'], r.values([2, 1, { endColumn: 3 }]))
      cek([['Nama'], ['Ani'], ['Umur'], ['20']], r.values(['A1:A2', 'B1:B2'], { isAll: true, stack: Vertical }))
      cek({ nama: 'Ani', umur: '20', kota: 'Bogor' }, r.values([[2, 'Nama', { endColumn: 'Kota' }]], { isAll: true, assignKeyWith: Header }), 'satu baris: nilai langsung')
    })

    ujiKasus(k, 'values', 'range tanpa kolom akhir', { baca: true, api: [7, 0] }, function (cek) {
      var r = ujiR(k, k.A)
      // H4 kosong: baris yang lebih pendek diisi sampai selebar baris terpanjang
      cek(ujiTampil(k, k.A, 'A3:H4'), r.values('A3:4', { isAll: true }), 'baris pendek diisi')
      var kiri = ujiTampil(k, k.A, 'A2:H3'), kanan = ujiTampil(k, k.A, 'A2:B3')
      cek(kiri.map(function (baris, i) { return baris.concat(kanan[i]) }), r.values(['A2:3', 'A2:B3'], { isAll: true }), 'dua range')
      cek({ rumus: ['40', '60'], urut: ['1', '2'] }, r.values('G2:3', { isAll: true, assignKeyWith: Header }), 'Header')
      cek({}, r.values('J2:3', { isAll: true, assignKeyWith: Header }), 'mulai setelah header terakhir')
    })

    ujiKasus(k, 'values', 'filterViewName dengan visibleBackgroundColor', { api: [6, 1] }, function (cek) {
      ujiS(k, k.A).getRange('C3').setBackground('#ff0000')
      SpreadsheetApp.flush()
      Sheets.Spreadsheets.batchUpdate({
        requests: [{
          addFilterView: {
            filter: {
              title: k.awalan + '_warna',
              range: { sheetId: ujiSheetId(k, k.A), startRowIndex: 0, endRowIndex: 5, startColumnIndex: 0, endColumnIndex: 8 },
              filterSpecs: [{ columnIndex: 2, filterCriteria: { visibleBackgroundColor: { red: 1 } } }]
            }
          }
        }]
      }, k.id)
      cek(ujiTampil(k, k.A, 'A3:F3'), ujiR(k, k.A).values('A2:F5', { isAll: true, notFiltered: true, filterViewName: k.awalan + '_warna' }))
    })

    ujiKasus(k, 'processRange / isSheetProtection', 'beberapa range, beberapa kolom, withoutSheet', { baca: true, api: [3, 0] }, function (cek) {
      var r = ujiR(k)
      cek([k.A + '!B1', k.A + '!A3', k.A + '!C3'], r.processRange([[1, 'Umur'], [3, ['Nama', 'Kota']]], { sheet: k.A }))
      cek(['A1'], r.processRange([1, 1], { withoutSheet: true }), 'dua sheet, range sama')
      cek([true, false], [isSheetProtection({ sheetId: 0 }), isSheetProtection({ sheetId: 0, startRowIndex: 1 })])
    })

    ujiKasus(k, 'run', 'antrean kosong', { baca: true, api: [1, 0] }, function (cek) {
      cek([], ujiR(k).run())
    })
  })
}

/* ================= Bagian 10: menulis, dan kolom berdasarkan nama header ================= */

function ujiBagian10(k) {
  ujiJalankan(k, 'bagian10', function (k) {
    ujiKasus(k, 'setValues', 'range terbuka: untilLastColumn, dan mulai setelah baris terakhir', { api: [2, 1] }, function (cek) {
      ujiRun(ujiR(k).setValues([2, 2, { untilLastColumn: true }], 'x').setValues('A9:B', 'y'))
      ;[k.A, k.B].forEach(function (n) {
        cek(['x', 'x', 'x', 'x', 'x', 'x', 'x', ''], ujiDatar(k, n, 'B2:I2'), 'untilLastColumn')
        cek([['y', 'y'], ['', '']], ujiNilai(k, n, 'A9:B10'), 'setelah baris terakhir: satu baris')
      })
    })

    ujiKasus(k, 'setValues', 'setiap range punya nilainya sendiri di setiap sheet', { api: [6, 3] }, function (cek) {
      ujiS(k, k.B).getRange('I1').setValue('Khusus')
      SpreadsheetApp.flush()
      resetCache()
      ujiRun(ujiR(k).setValues(['A8:B8', 'A9:B9'], [[1, 2], [3, 4]]))
      ;[k.A, k.B].forEach(function (n) { cek([[1, 2], [3, 4]], ujiNilai(k, n, 'A8:B9')) })
      // Header yang tidak ada dilewati tanpa menggeser nilai range setelahnya
      ujiRun(ujiR(k).setValues([[2, 'Tidak Ada'], [2, 'Umur']], ['p', 'q']))
      cek(['q', 'q'], [ujiNilai(k, k.A, 'B2')[0][0], ujiNilai(k, k.B, 'D2')[0][0]], 'header tidak ada')
      ujiRun(ujiR(k).setValues([[3, 'Umur'], [3, 'Khusus']], ['m', 'n']))
      cek(['m', ''], [ujiNilai(k, k.A, 'B3')[0][0], ujiNilai(k, k.A, 'I3')[0][0]], 'header hanya di B')
      cek(['m', 'n'], [ujiNilai(k, k.B, 'D3')[0][0], ujiNilai(k, k.B, 'I3')[0][0]], 'header hanya di B')
      ujiHarusError(cek, /tidak sama|not the same/i, function () { ujiR(k).setValues(['A1', 'B1'], [[1]]) }, 'jumlah nilai berbeda')
    })

    ujiKasus(k, 'insertAfter / toggleView / move / processRange', 'string selalu nama header, bukan huruf kolom', { api: [5, 0] }, function (cek) {
      var r = ujiR(k, k.A), pola = /judul C |titled C /
      ujiHarusError(cek, pola, function () { r.insertAfter('C', Column) })
      ujiHarusError(cek, pola, function () { r.toggleView(Column, false, { columnOrRow: 'C' }) })
      ujiHarusError(cek, pola, function () { r.move('Nama', Column, 'C') })
      cek(0, r.requests.length)
      cek([ujiData('A')[0]], ujiNilai(k, k.A, 'A1:H1'), 'kolom tidak berubah')
      ujiS(k, k.A).getRange('I1').setValue('C')
      SpreadsheetApp.flush()
      resetCache()
      cek([k.A + '!I2'], ujiR(k, k.A).processRange([2, 'C']))
    })

    ujiKasus(k, 'move / insertAfter / toggleView', 'angka dipakai apa adanya, baris berupa teks ditolak', { api: [3, 3] }, function (cek) {
      var r = ujiR(k, k.A)
      r.move(2, Column, 0)
      cek(['Kota', 'Nama', 'Umur'], ujiDatar(k, k.A, 'A1:C1'), 'move')
      r.insertAfter(2, Column)
      cek(['Kota', 'Nama', '', 'Umur'], ujiDatar(k, k.A, 'A1:D1'), 'insertAfter')
      ujiRun(r.toggleView(Column, false, { columnOrRow: 2, count: 2 }))
      cek([false, true, true, false], [1, 2, 3, 4].map(function (c) { return ujiS(k, k.A).isColumnHiddenByUser(c) }), 'toggleView')
      ujiHarusError(cek, /valid/i, function () { r.insertAfter('2', Row) })
      ujiHarusError(cek, /valid/i, function () { r.move(1, Row, '2') })
    })

    ujiKasus(k, 'toggleView / resize / filter / insertAfter', 'headerOrder, isLastHeader, headerRow untuk header kembar', { api: [6, 2] }, function (cek) {
      var r = ujiR(k, k.A)
      ujiHarusError(cek, /judul Nilai|titled Nilai/, function () { r.resize('Nilai', 54, { headerOrder: 3 }) })
      ujiRun(r
        .toggleView(Column, false, { columnOrRow: 'Nilai', headerOrder: 2 })
        .toggleView(Column, false, { columnOrRow: 'Bogor', headerRow: 2 })
        .resize('Nilai', 77)
        .resize('Nilai', 54, { isLastHeader: true })
        .filter('A1:H5', 'Nilai', { hiddenValues: ['100'] }, { headerOrder: 2 }))
      var sheet = ujiS(k, k.A)
      cek([false, false, true, false, false, true], [1, 2, 3, 4, 5, 6].map(function (c) { return sheet.isColumnHiddenByUser(c) }), 'toggleView')
      cek([77, 54], [sheet.getColumnWidth(4), sheet.getColumnWidth(6)], 'resize')
      cek([true, false, false, false], [2, 3, 4, 5].map(function (b) { return sheet.isRowHiddenByFilter(b) }), 'filter')
      r.insertAfter('Nilai', Column, { headerOrder: 2 })
      cek(['Nilai', '', 'Rumus'], ujiDatar(k, k.A, 'F1:H1'), 'insertAfter')
    })

    ujiKasus(k, 'move', 'header kembar, dan header dibaca ulang setelah kolom berpindah', { api: [7, 3] }, function (cek) {
      var r = ujiR(k, k.A)
      var kolom = function () { return [r.column('Umur'), r.processRange([2, 'Umur'])[0]] }
      cek([2, k.A + '!B2'], kolom())
      r.move('Nilai', Column, 'Nama', { headerOrder: 2 })
      cek([['Nilai', 'Nama', 'Umur', 'Kota', 'Nilai', 'Total'], [100, 'Ani', 20, 'Bogor', 1, 10]], ujiNilai(k, k.A, 'A1:F2'), 'headerOrder')
      cek([3, k.A + '!C2'], kolom(), 'header dibaca ulang')
      r.move('Nama', Column, 'Nilai', { toHeaderOrder: 2 })
      cek(['Nilai', 'Umur', 'Kota', 'Nama', 'Nilai', 'Total'], ujiDatar(k, k.A, 'A1:F1'), 'toHeaderOrder')
      r.move('Nilai', Column, 'Nilai', { isToLastHeader: true })
      cek([['Umur', 'Kota', 'Nama', 'Nilai', 'Nilai', 'Total'], [20, 'Bogor', 'Ani', 100, 1, 10]], ujiNilai(k, k.A, 'A1:F2'), 'isToLastHeader')
    })

    ujiKasus(k, 'filter', 'headerOrder di range hanya untuk range-nya', { api: [4, 1] }, function (cek) {
      ujiRun(ujiR(k, k.A).filter([1, 'Nilai', { headerOrder: 2, endColumn: 8, endRow: 5 }], 'Rumus', { hiddenValues: ['40'] }))
      cek(5, ujiMeta(k, k.A, 'basicFilter').basicFilter.range.startColumnIndex)
      cek([true, false], [ujiS(k, k.A).isRowHiddenByFilter(2), ujiS(k, k.A).isRowHiddenByFilter(3)])
    })
  })
}

/* ================= Bagian 11: sheet ================= */

/* Lima sheet U1 sampai U5 di posisi paling kiri. */
function ujiLimaSheet(k) {
  Sheets.Spreadsheets.batchUpdate({
    requests: [1, 2, 3, 4, 5].map(function (n, i) {
      return { addSheet: { properties: { title: ujiNamaLima(k, n), index: i, gridProperties: { rowCount: 2, columnCount: 2 } } } }
    })
  }, k.id)
  resetCache()
}

function ujiNamaLima(k, n) {
  return k.awalan + '_U' + n
}

/* Mengembalikan kelima sheet ke urutan 12345, menjalankan geser(), lalu membaca urutannya ('21345'). */
function ujiUrutanLima(k, pilihan, geser) {
  var r = ujiR(k, pilihan.map(function (n) { return ujiNamaLima(k, n) }))
  Sheets.Spreadsheets.batchUpdate({
    requests: [1, 2, 3, 4, 5].map(function (n, i) {
      return { updateSheetProperties: { properties: { sheetId: r.sheetId.object[ujiNamaLima(k, n)], index: i }, fields: 'index' } }
    })
  }, k.id)
  geser(r)
  return ujiJudul(k).filter(function (t) { return t.indexOf(k.awalan + '_U') === 0 }).map(function (t) { return t.slice(-1) }).join('')
}

function ujiBagian11(k) {
  ujiJalankan(k, 'bagian11', function (k) {
    ujiKasus(k, 'delete', 'Sheet dengan except', { api: [2, 1] }, function (cek) {
      ujiR(k).delete(Sheet, { except: k.A })
      cek([k.A], ujiJudulUji(k))
    })

    ujiKasus(k, 'placeSheetBefore', 'dari kiri, dari kanan, campuran, dan target ikut terpilih', { api: [14, 12] }, function (cek) {
      ujiLimaSheet(k)
      ;[[[5], 2, '15234'], [[1], 4, '23145'], [[1, 2], 5, '34125'], [[1, 5, 4], 3, '21543'], [[3, 5], 3, '12534'], [[1], 1, '12345']].forEach(function (c) {
        cek(c[2], ujiUrutanLima(k, c[0], function (r) { r.placeSheetBefore(ujiNamaLima(k, c[1])) }), c[0].join() + ' sebelum ' + c[1])
      })
    })

    ujiKasus(k, 'changeSheetPosition', 'ke kanan, ke kiri, tetap, beberapa sheet, paling kanan, sheet tidak ada', { api: [18, 14] }, function (cek) {
      ujiLimaSheet(k)
      ;[[[1], 3, '23145'], [[4], 2, '14235'], [[3], 3, '12345'], [[1, 4], 3, '23145'], [[5, 1], 2, '25134']].forEach(function (c) {
        cek(c[2], ujiUrutanLima(k, c[0], function (r) { r.changeSheetPosition(c[1]) }), c[0].join() + ' ke posisi ' + c[1])
      })
      var jumlah = ujiJudul(k).length
      cek('34512', ujiUrutanLima(k, [1, 2], function (r) { r.changeSheetPosition(jumlah) }), 'terlalu jauh ke kanan')
      var judul = ujiJudul(k)
      cek([ujiNamaLima(k, 1), ujiNamaLima(k, 2)], judul.slice(-2), 'jadi yang paling kanan')
      ujiR(k, k.awalan + '_TIDAK_ADA').changeSheetPosition(1)
      cek(judul, ujiJudul(k), 'sheet tidak ada')
    })

    ujiKasus(k, 'duplicateSheet / renameSheet', 'nama terpakai: beda huruf besar, sheet baru, nama kembar', { api: [9, 1] }, function (cek) {
      var pola = /sudah dipakai|already used/i
      var r = ujiR(k, k.A)
      ujiHarusError(cek, pola, function () { r.duplicateSheet(k.A) }, 'nama sendiri')
      ujiHarusError(cek, pola, function () { r.duplicateSheet(k.awalan + '_b') }, 'beda huruf besar')
      ujiHarusError(cek, /lebih dari satu|more than one/i, function () { ujiR(k).renameSheet(function () { return k.awalan + '_S' }) }, 'renameSheet nama kembar')
      // Dibuat setelah daftar sheet masuk cache
      SpreadsheetApp.openById(k.id).insertSheet(k.awalan + '_BARU')
      SpreadsheetApp.flush()
      ujiHarusError(cek, pola, function () { r.duplicateSheet(k.awalan + '_BARU') }, 'sheet baru')
      cek([k.A, k.B, k.awalan + '_BARU'].sort(), ujiJudulUji(k), 'tidak ada yang tersalin')
      cek([k.awalan + '_a'], ujiPilihan(r.renameSheet(k.awalan + '_a')), 'nama sendiri dengan huruf berbeda')
      cek(true, ujiJudulUji(k).indexOf(k.awalan + '_a') >= 0)
    })

    ujiKasus(k, 'renameSheet', 'headerRow dan ID mengikuti nama baru', { api: [4, 1] }, function (cek) {
      var id = ujiSheetId(k, k.A)
      var r = ujiR(k, null, { headerRow: ujiObjek(k.A, 2) }).renameSheet(function (n) { return n + '_h' })
      cek(ujiObjek(k.A + '_h', 2), r.headerRow.object)
      cek([id, false], [r.sheetId.object[k.A + '_h'], k.A in r.sheetId.object])
    })

    ujiKasus(k, 'duplicateSheet', 'ganti nama salinannya gagal: salinannya tetap terpilih', { api: [5, 3] }, function (cek) {
      var r = ujiR(k, k.A)
      // Kegagalan request dari API: batchUpdate() mengembalikan null setelah semua percobaan
      r.batchUpdate = function () { return null }
      r.duplicateSheet(k.awalan + '_S')
      delete r.batchUpdate
      var kopi = ujiPilihan(r)
      cek([1, false, false], [kopi.length, kopi[0] === k.A, kopi[0] === k.awalan + '_S'])
      ujiRun(r.setValues('I2', 'salinan'))
      cek('salinan', ujiApiSel(k, kopi[0], 'I2'))
      cek('', ujiApiSel(k, k.A, 'I2'), 'sumber tidak berubah')
    })

    ujiKasus(k, 'sheet tidak ada', 'dilewati, sheet lain tetap diproses', { api: [9, 3] }, function (cek) {
      var campur = [k.awalan + '_TIDAK_ADA', k.A]
      ujiRun(ujiR(k, campur).merge('I1:J1').setValues('I2', 'x'))
      ujiRun(ujiR(k, k.B).alignHorizontal('A1', Center, { sheet: campur }))
      cek([true, 'x', 'center'], [ujiS(k, k.A).getRange('I1').isPartOfMerge(), ujiNilai(k, k.A, 'I2')[0][0], ujiS(k, k.A).getRange('A1').getHorizontalAlignment()])
      cek([false, ''], [ujiS(k, k.B).getRange('I1').isPartOfMerge(), ujiNilai(k, k.B, 'I2')[0][0]], 'sheet yang tidak dipilih')
      cek(ujiObjek(k.A, ['Nama']), ujiR(k, campur).values('A1', { assignKeyWith: Sheet }))
      // Tanpa pengecekan, sheet yang tidak ada terbaca Sheets API sebagai sheet ber-ID 0
      var sisa = ujiJudul(k).filter(function (t) { return t !== k.A })
      ujiR(k, campur).delete(Sheet)
      cek(sisa, ujiJudul(k), 'delete')
    })

    ujiKasus(k, 'sheet tidak ada', 'semua yang dipilih tidak ada: tidak ada yang berubah', { api: [20, 0] }, function (cek) {
      var hilang = k.awalan + '_TIDAK_ADA'
      var isi = function () { return [ujiJudul(k), ujiTampil(k, k.A, 'A1:J10'), ujiTampil(k, k.B, 'A1:J10')] }
      var sebelum = isi()
      var r = ujiR(k, hilang)
      r.delete(Sheet).delete(Row, { number: 1 }).delete(Protection).renameSheet('X').duplicateSheet('X')
        .insertAfter(1, Row).protect().merge('A1:B1').setValues('A1', 1).empty('A1').copyPaste('A1', { targetSheet: k.B })
      cek([], r.run())
      r.append('A1', [[1]])
      cek(sebelum, isi())
      cek([], r.values('A1'))
      cek(undefined, r.value('A1'))
      cek(0, r.get({ fields: 'sheets(protectedRanges)' }).sheets.length)
      cek(['Nama'], ujiR(k, k.A).values([hilang + '!A1', k.A + '!A1']), 'nama sheet di range')
    })
  })
}

/* ================= Bagian 12: copyPaste ================= */

function ujiBagian12(k) {
  ujiJalankan(k, 'bagian12', function (k) {
    ujiKasus(k, 'copyPaste', 'targetRange dengan nama header, dan beberapa range', { api: [4, 1] }, function (cek) {
      ujiRun(ujiR(k)
        .copyPaste([2, 'Nama', { untilLastRow: true }], { targetRange: [2, 'Kota'] })
        .copyPaste(['D2:D3', 'E2:E3'], { targetRange: ['I2:I3', 'J2:J3'] }))
      cek(['Ani', 'Budi', 'Caca', 'Dodi'], ujiDatar(k, k.A, 'C2:C5'))
      cek(['Eka', 'Fani', 'Gita', 'Hadi'], ujiDatar(k, k.B, 'A2:A5'))
      cek([[1, 10], [2, 20]], ujiNilai(k, k.A, 'I2:J3'))
      cek([[21, 500], [31, 600]], ujiNilai(k, k.B, 'I2:J3'))
    })

    ujiKasus(k, 'copyPaste', 'jumlah range sumber dan tujuan berbeda di sheet yang sama: dilewati', { baca: true, api: [2, 0] }, function (cek) {
      cek(0, ujiR(k).copyPaste('A1', { targetRange: ['I1', 'J1'] }).requests.length)
      cek(0, ujiR(k).copyPaste([2, ['Nama', 'Umur']], { targetRange: [2, 'Kota'] }).requests.length)
    })

    ujiKasus(k, 'copyPaste', 'satu range ke beberapa range di satu sheet', { api: [2, 1] }, function (cek) {
      ujiRun(ujiR(k).copyPaste('A1', { targetRange: ['I1', 'J1'], sourceSheet: k.A, targetSheet: k.A }))
      cek(['Nama', 'Nama'], ujiDatar(k, k.A, 'I1:J1'))
      cek(['', ''], ujiDatar(k, k.B, 'I1:J1'))
    })

    ujiKasus(k, 'copyPaste', 'sourceSheet tidak ikut jadi tujuan, kecuali disebut di targetSheet', { api: [2, 2] }, function (cek) {
      ujiRun(ujiR(k).copyPaste('A2:A3', { targetRange: 'I2:I3', sourceSheet: k.A }))
      cek(['', ''], ujiDatar(k, k.A, 'I2:I3'))
      cek(['Ani', 'Budi'], ujiDatar(k, k.B, 'I2:I3'))
      ujiRun(ujiR(k).copyPaste('A2:A3', { targetRange: 'J2:J3', sourceSheet: k.A, targetSheet: [k.A, k.B] }))
      cek(['Ani', 'Budi'], ujiDatar(k, k.A, 'J2:J3'))
      cek(['Ani', 'Budi'], ujiDatar(k, k.B, 'J2:J3'))
    })

    ujiKasus(k, 'copyPaste', 'range sumber dipakai bergiliran', { api: [2, 1] }, function (cek) {
      ujiRun(ujiR(k).copyPaste(['A1', 'B1'], { targetRange: ['I1', 'J1', 'K1', 'L1'], sourceSheet: k.A, targetSheet: k.B }))
      cek(['Nama', 'Umur', 'Nama', 'Umur'], ujiDatar(k, k.B, 'I1:L1'))
    })
  })
}

/* ================= Bagian 13: Storage dan event edit ================= */

/* Memakai User Properties project uji, supaya deleteAll() tidak menghapus pengaturan tes di Script Properties. */
function ujiProperti() {
  var properti = PropertiesService.getUserProperties()
  properti.deleteAllProperties()
  return properti
}

function ujiBagian13(k) {
  ujiJalankan(k, 'bagian13', function (k) {
    ujiKasus(k, 'Storage', 'get: object, array, angka, beberapa key, key tidak ada', { tanpaSiap: true, api: [0, 0] }, function (cek) {
      var properti = ujiProperti()
      try {
        properti.setProperties({ a: '{"x":1}', b: '[1,2]', c: '2' })
        var storage = initStorage(properti)
        cek([true, true], [storage.get('a') instanceof KObject, storage.get('b') instanceof KArray])
        cek([{ x: 1 }, [1, 2], 2, null], [storage.get('a'), storage.get('b'), storage.get('c'), storage.get('z')])
        cek({ a: { x: 1 }, c: 2 }, storage.get('a', 'c').object)
        cek(2, storage.get(['c']), 'array berisi satu key')
      } finally {
        properti.deleteAllProperties()
      }
    })

    ujiKasus(k, 'Storage', 'set, add, delete, deleteAll', { tanpaSiap: true, api: [0, 0] }, function (cek) {
      var properti = ujiProperti()
      try {
        var storage = initStorage(properti)
        storage.set('a', [1]).add('a', 2).add('o', { x: 1 }, { defaultWrapAs: object })
        cek({ a: '[1,2]', o: '{"o":{"x":1}}' }, properti.getProperties())
        storage.set(['b', 'c'], [1, 2])
        ujiHarusError(cek, /tidak sama|same length/i, function () { storage.set(['b'], [1, 2]) })
        storage.delete('a', ['b'])
        cek(['c', 'o'], properti.getKeys().sort())
        storage.deleteAll()
        cek({}, properti.getProperties())
      } finally {
        properti.deleteAllProperties()
      }
    })

    ujiKasus(k, 'getEventDetail / getRemoteEventDetail', 'range dan spreadsheet asli', { baca: true, api: [0, 0] }, function (cek) {
      var event = {
        range: ujiS(k, k.B).getRange('B3'), source: SpreadsheetApp.openById(k.id),
        user: Session.getEffectiveUser(), value: 'x', oldValue: 'y'
      }
      var hasil = getEventDetail(event)
      cek([k.B, k.B + '!B3', 2, 3, 'x', 'y'], [hasil.sheet, hasil.range, hasil.column, hasil.row, hasil.value, hasil.oldValue])
      var jauh = getRemoteEventDetail(event, { columnInLetter: true })
      cek([true, 'B'], [jauh.spreadsheetId === k.id, jauh.column])
    })
  })
}

/* ================= Drive: mencari file, hanya pada file sementara buatan skrip ini ================= */

function ujiBagianDrive(k) {
  ujiJalankan(k, 'drive', function (k) {
    /* Menjalankan isi(buat); semua file yang dibuat lewat buat() dibuang ke trash setelahnya. */
    var sementara = function (isi) {
      var daftar = []
      try {
        isi(function (nama, tipe, folder) {
          var file = Drive.Files.create({ name: nama, mimeType: 'application/vnd.google-apps.' + tipe, parents: folder ? [folder] : undefined })
          daftar.unshift(file.id)
          return file.id
        })
      } finally {
        daftar.forEach(function (id) {
          try {
            Drive.Files.update({ trashed: true }, id)
          } catch (e) {
            Logger.log('File sementara ' + id + ' gagal dibuang ke trash, buang manual: ' + ujiPesan(e))
          }
        })
      }
    }

    ujiKasus(k, 'createRequest / getFileIdByName / searchFile', 'spreadsheet dicari dari judulnya', { tanpaSiap: true, api: [2, 0] }, function (cek) {
      sementara(function (buat) {
        var nama = 'UJI judul ' + Date.now()
        var id = buat(nama, 'spreadsheet')
        ujiTungguNama(nama)
        cek(true, createRequest(nama, null, { withLog: false }).spreadsheetId === id, 'createRequest')
        resetCache()
        var teks = initString(nama)
        cek([true, true], [teks instanceof KString, teks instanceof JKompactKString])
        cek(true, teks.searchFile() === id, 'searchFile')
      })
    })

    ujiKasus(k, 'getFileIdByName', 'file tidak ada: error, atau null dengan notRequiredToFound', { tanpaSiap: true, api: [0, 0] }, function (cek) {
      var nama = 'UJI tidak ada ' + Date.now()
      cek(null, getFileIdByName(nama, undefined, { notRequiredToFound: true }))
      ujiHarusError(cek, /Drive\.Files\.list return/, function () { getFileIdByName(nama) })
    })

    ujiKasus(k, 'getFileIdsIn', 'isi folder: daftar ID, dan withName', { tanpaSiap: true, api: [0, 0] }, function (cek) {
      sementara(function (buat) {
        var folder = buat('UJI folder ' + Date.now(), 'folder')
        var id = [buat('A', 'spreadsheet', folder), buat('B', 'spreadsheet', folder)]
        for (var i = 0; i < 10; i++) {
          if ((Drive.Files.list({ q: "'" + folder + "' in parents and trashed = false", fields: 'files(id)' }).files || []).length === 2) break
          Utilities.sleep(2000)
        }
        cek(true, Array.from(getFileIdsIn(folder)).sort().join() === id.slice().sort().join(), 'daftar ID')
        var bernama = getFileIdsIn(folder, { withName: true }).object
        cek([['A', 'B'], true], [Object.keys(bernama).sort(), bernama.A === id[0] && bernama.B === id[1]], 'withName')
      })
    })
  })
}
