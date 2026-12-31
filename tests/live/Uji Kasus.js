/* Kasus tes live per bagian. Kerangkanya ada di Uji Kerangka.js, lanjutannya di Uji Kasus Lanjutan.js. */

/* ================= Bagian 1: konstruktor, memilih sheet, get, header, kolom ================= */

function ujiBagian1(k) {
  ujiJalankan(k, 'bagian1', function (k) {
    ujiKasus(k, 'selectSheet', 'string, array, dan opsi except', { baca: true, api: [4, 0] }, function (cek) {
      cek([k.A, k.B], ujiPilihan(ujiR(k, k.A + ', ' + k.B)), 'string dipisah koma')
      var r = ujiR(k, [k.A])
      cek([k.B], ujiPilihan(r.selectSheet(k.B)), 'pilih ulang')
      cek([k.A], ujiPilihan(r.selectSheet([k.A, k.B], k.B)), 'except')
      cek([k.B], ujiPilihan(ujiR(k, [k.A, k.B], { except: [k.A] })), 'except di konstruktor')
      cek([k.A], ujiPilihan(r.selectSheet([k.A, k.awalan + '_TIDAK_ADA'])), 'sheet tidak ada dilewati')
    })

    ujiKasus(k, 'selectSheet', 'preset All (dengan except), Daily, DailyHelper', { baca: true, api: [3, 0] }, function (cek) {
      var semua = ujiJudul(k)
      var r = ujiR(k, k.A)
      cek(semua.filter(function (t) { return t !== k.B }).sort(), ujiPilihan(r.selectSheet(All, k.B)).sort(), 'All except B')
      cek(semua.filter(function (t) { return /^([1-9]|[12][0-9]|3[01])$/.test(t) }).sort(), ujiPilihan(r.selectSheet(Daily)).sort(), 'Daily')
      cek(semua.filter(function (t) { return /^H([1-9]|[12][0-9]|3[01])$/.test(t) }).sort(), ujiPilihan(r.selectSheet(DailyHelper)).sort(), 'DailyHelper')
    })

    ujiKasus(k, 'selectSheet', 'preset Monthly dengan except tidak mengubah daftar bulan global', { baca: true, api: [2, 0] }, function (cek) {
      var asli = Array.from(shortMonths)
      try {
        ujiR(k, k.A).selectSheet(Monthly, asli[0])
        cek(asli, Array.from(shortMonths), 'shortMonths setelah selectSheet')
      } finally {
        asli.forEach(function (bulan, i) { shortMonths[i] = bulan })
        shortMonths.length = asli.length
      }
    })

    ujiKasus(k, 'readSheetIds / existingSheets / processSheet', 'sheet yang dibuat di luar library ikut terbaca', { api: [5, 1] }, function (cek) {
      var r = ujiR(k, k.A)
      var baru = k.awalan + '_BARU'
      SpreadsheetApp.openById(k.id).insertSheet(baru)
      SpreadsheetApp.flush()
      cek([baru], Array.from(r.processSheet(baru, null)), 'processSheet membaca ulang')
      cek([k.A, k.B], Array.from(r.existingSheets(initArray([k.A, k.awalan + '_X', k.B]))), 'existingSheets')
      r.readSheetIds()
      cek(ujiSheetId(k, k.B), r.sheetId.object[k.B], 'readSheetIds')
      cek([k.B], Array.from(r.processSheet(k.A + ', ' + k.B, k.A)), 'processSheet except')
    })

    ujiKasus(k, 'get', 'fields, ranges dua sheet, sheet null, includeGridData', { baca: true, api: [6, 0] }, function (cek) {
      var r = ujiR(k)
      var judul = r.get({ fields: 'sheets.properties(title)' }).sheets.map(function (s) { return s.properties.title })
      cek([k.A, k.B].sort(), Array.from(judul).sort(), 'fields')
      var isi = r.get({ ranges: 'A2:A3', fields: 'sheets(properties(title),data(rowData(values(formattedValue))))' })
      isi.sheets.forEach(function (s) {
        cek(ujiDatarTampil(k, s.properties.title, 'A2:A3'), s.data[0].rowData.map(function (b) { return b.values[0].formattedValue }), 'ranges')
      })
      cek(2, isi.sheets.length, 'jumlah sheet')
      var semua = r.get({ sheet: null, fields: fields().sheets().properties().title() }).sheets
      cek(ujiJudul(k).length, semua.length, 'sheet null dengan fields()')
      var grid = r.get({ ranges: 'A1', sheet: k.B, includeGridData: true })
      cek('Kota', grid.sheets[0].data[0].rowData[0].values[0].formattedValue, 'includeGridData')
    })

    ujiKasus(k, 'headers', 'dua urutan kolom, unshiftCounts, opsi sheet', { baca: true, api: [5, 0] }, function (cek) {
      var r = ujiR(k)
      cek([''].concat(ujiData('A')[0]), Array.from(r.headers()), 'sheet pertama')
      cek([''].concat(ujiData('B')[0]), Array.from(r.headers({ sheet: k.B })), 'sheet B')
      cek(ujiData('B')[0], Array.from(r.headers({ sheet: k.B, unshiftCounts: 0 })), 'unshiftCounts 0')
    })

    ujiKasus(k, 'column', 'satu/banyak nama, isLetter, headerOrder, isLastHeader, withHeader', { baca: true, api: [5, 0] }, function (cek) {
      var r = ujiR(k)
      cek(2, r.column('Umur'))
      cek(4, r.column('Umur', { sheet: k.B }))
      cek(['B', 'D'], r.column(['Nama', 'Umur'], { sheet: k.B, isLetter: true }))
      cek(6, r.column('Nilai', { headerOrder: 2 }), 'headerOrder')
      cek(5, r.column('Nilai', { sheet: k.B, isLastHeader: true }), 'isLastHeader')
      cek({ xNama: 1, xUmur: 2 }, r.column(['Nama', 'Umur'], { withHeader: true, prefix: 'x' }), 'prefix')
      cek({ nama: 1, akhirNilai: 6 }, r.column('Nama', { withHeader: true, lastHeaders: 'Nilai', lastHeaderPrefix: 'akhir' }), 'lastHeaders')
      ujiHarusError(cek, /Tidak Ada/, function () { r.column('Tidak Ada') })
    })

    ujiKasus(k, 'columnNumber', 'nama header dan angka', { baca: true, api: [3, 0] }, function (cek) {
      var r = ujiR(k)
      cek(4, r.columnNumber('Umur', k.B))
      cek(7, r.columnNumber(7, k.B))
      cek(6, r.columnNumber('Nilai', k.A, { isLastHeader: true }))
    })

    ujiKasus(k, 'setHeaderRow', 'header dipindah ke baris 2 di dua sheet', { api: [6, 0] }, function (cek) {
      [k.A, k.B].forEach(function (n) {
        ujiS(k, n).insertRowBefore(1).getRange('A1').setValue('Judul')
      })
      SpreadsheetApp.flush()
      resetCache()
      var r = ujiR(k).setHeaderRow(2)
      cek(2, r.column('Umur'))
      cek(4, r.column('Umur', { sheet: k.B }))
      cek(2, ujiR(k, k.A, { headerRow: ujiObjek(k.A, 2) }).column('Umur'), 'opsi headerRow konstruktor')
    })

    ujiKasus(k, 'max', 'Row dan Column, isLetter, opsi sheet', { baca: true, api: [4, 0] }, function (cek) {
      var r = ujiR(k)
      cek(ujiS(k, k.A).getMaxRows(), r.max(Row))
      cek(ujiS(k, k.B).getMaxRows(), r.max(Row, { sheet: k.B }))
      cek(10, r.max(Column))
      cek('L', r.max(Column, { sheet: k.B, isLetter: true }))
    })

    ujiKasus(k, 'max', 'sheet yang dipilih setelah panggilan pertama', { baca: true, batasan: true, api: [3, 0] }, function (cek) {
      var r = ujiR(k, k.A)
      r.max(Row)
      r.selectSheet(k.B)
      cek(35, r.max(Row))
    })

    ujiKasus(k, 'timezone', 'sama dengan yang diatur di spreadsheet', { api: [2, 0] }, function (cek) {
      // Diatur dulu: untuk spreadsheet ber-timezone Etc/GMT, getSpreadsheetTimeZone() mengembalikan string kosong
      SpreadsheetApp.openById(k.id).setSpreadsheetTimeZone('Asia/Jakarta')
      SpreadsheetApp.flush()
      cek('Asia/Jakarta', ujiR(k).timezone())
    })

    ujiKasus(k, 'namedRanges', 'named range buatan uji terbaca', { api: [3, 0] }, function (cek) {
      var nama = k.awalan + '_nr'
      SpreadsheetApp.openById(k.id).setNamedRange(nama, ujiS(k, k.B).getRange('A1:B2'))
      SpreadsheetApp.flush()
      var ketemu = Array.from(ujiR(k).namedRanges()).filter(function (n) { return n.name === nama })
      cek(1, ketemu.length)
      cek(ujiSheetId(k, k.B), ketemu[0] && ketemu[0].range.sheetId)
    })
  })
}

function ujiObjek(key, nilai) {
  var o = {}
  o[key] = nilai
  return o
}

/* ================= Bagian 2: membaca nilai ================= */

function ujiBagian2(k) {
  ujiJalankan(k, 'bagian2', function (k) {
    ujiKasus(k, 'value', 'satu cell, header, opsi sheet, vro, cell kosong', { baca: true, api: [10, 0] }, function (cek) {
      var r = ujiR(k)
      cek('Ani', r.value('A2'), 'sheet pertama')
      cek('Bandung', r.value('A2', { sheet: k.B }))
      cek('21', r.value([2, 'Umur'], { sheet: k.B }))
      cek(21, r.value('D2', { sheet: k.B, vro: AsUnformatted }))
      cek('=B2*2', r.value('G2', { vro: AsFormula }))
      cek(undefined, r.value('J9'))
    })

    ujiKasus(k, 'values', 'daftar rata dua sheet', { baca: true, api: [3, 0] }, function (cek) {
      cek(ujiDatarTampil(k, k.A, 'A2:A3').concat(ujiDatarTampil(k, k.B, 'A2:A3')), ujiR(k).values('A2:A3'))
    })

    ujiKasus(k, 'values', 'nama header di dua sheet dengan urutan kolom berbeda', { baca: true, api: [4, 0] }, function (cek) {
      cek(['Ani', 'Budi', 'Caca', 'Dodi', 'Eka', 'Fani', 'Gita', 'Hadi'], ujiR(k).values([[2, 'Nama', { endRow: 5 }]]))
    })

    ujiKasus(k, 'values', 'isAll Horizontal dan Vertical dua sheet', { baca: true, api: [4, 0] }, function (cek) {
      var r = ujiR(k)
      var a = ujiTampil(k, k.A, 'A2:B3'), b = ujiTampil(k, k.B, 'A2:B3')
      cek(a.map(function (baris, i) { return baris.concat(b[i]) }), r.values('A2:B3', { isAll: true }), 'Horizontal')
      cek(a.concat(b), r.values('A2:B3', { isAll: true, stack: Vertical }), 'Vertical')
    })

    ujiKasus(k, 'values', 'opsi sheet, rentang terbuka, fillEmpty', { baca: true, api: [5, 0] }, function (cek) {
      var r = ujiR(k)
      cek(ujiDatarTampil(k, k.B, 'B2:B5'), r.values('B2:B', { sheet: k.B }))
      cek([ujiTampil(k, k.A, 'A2:H2')[0]], r.values('A2:2', { isAll: true, sheet: k.A }))
      cek([['1'], ['2'], ['']], r.values('H2:H4', { isAll: true, sheet: k.A }), 'sel kosong jadi string kosong')
    })

    ujiKasus(k, 'values', 'assignKeyWith Sheet (dua sheet)', { baca: true, api: [3, 0] }, function (cek) {
      var harapan = {}
      ;[k.A, k.B].forEach(function (n) { harapan[n] = ujiDatarTampil(k, n, 'A2:A3') })
      cek(harapan, ujiR(k).values('A2:A3', { assignKeyWith: Sheet }))
    })

    ujiKasus(k, 'values', 'assignKeyWith RangeAndSheet (dua sheet)', { baca: true, api: [3, 0] }, function (cek) {
      var harapan = {}
      ;[k.A, k.B].forEach(function (n) { harapan[n + '!A2:A3'] = ujiDatarTampil(k, n, 'A2:A3') })
      cek(harapan, ujiR(k).values('A2:A3', { assignKeyWith: RangeAndSheet }))
    })

    ujiKasus(k, 'values', 'assignKeyWith Range (satu sheet, dua range)', { baca: true, api: [3, 0] }, function (cek) {
      cek({ 'A2:A3': ['Ani', 'Budi'], 'B2:B3': ['20', '30'] }, ujiR(k, k.A).values(['A2:A3', 'B2:B3'], { assignKeyWith: Range }))
    })

    ujiKasus(k, 'values', 'assignKeyWith Range dengan dua sheet: key sama, data sheet pertama tertimpa', { baca: true, batasan: true, api: [3, 0] }, function (cek) {
      var hasil = ujiR(k).values('A2:A3', { assignKeyWith: Range })
      cek(4, Object.values(hasil.object).reduce(function (n, v) { return n + v.length }, 0), 'jumlah cell dari kedua sheet')
    })

    ujiKasus(k, 'values', 'assignKeyWith Sheet dengan dua range per sheet: range pertama tertimpa', { baca: true, batasan: true, api: [3, 0] }, function (cek) {
      var hasil = ujiR(k, k.A).values(['A2:A3', 'B2:B3'], { assignKeyWith: Sheet })
      cek(4, hasil.object[k.A].length, 'jumlah cell dari kedua range')
    })

    ujiKasus(k, 'values', 'assignKeyWith Header (satu sheet)', { baca: true, api: [5, 0] }, function (cek) {
      cek({ nama: ['Ani', 'Budi'], umur: ['20', '30'], kota: ['Bogor', 'Depok'] },
        ujiR(k, k.A).values([[2, 'Nama', { endColumn: 'Kota', endRow: 3 }]], { isAll: true, assignKeyWith: Header }))
    })

    ujiKasus(k, 'values', 'assignKeyWith Header dengan dua sheet memakai header sheet pertama', { baca: true, batasan: true, api: [5, 0] }, function (cek) {
      var hasil = ujiR(k).values('A2:B3', { isAll: true, assignKeyWith: Header }).object
      cek(['Ani', 'Budi', 'Eka', 'Fani'], [].concat(hasil.nama || []), 'nama dari kedua sheet')
    })

    ujiKasus(k, 'values', 'vro AsFormula dan AsUnformatted (dua sheet)', { baca: true, api: [4, 0] }, function (cek) {
      var r = ujiR(k)
      cek(['=B2*2', '=B3*2', '=D2*2', '=D3*2'], r.values('G2:G3', { vro: AsFormula }))
      cek([40, 60, 42, 62], r.values('G2:G3', { vro: AsUnformatted }))
    })

    ujiKasus(k, 'values', 'notFiltered dengan withRows (satu sheet)', { api: [6, 0] }, function (cek) {
      ujiPasangFilter(k, k.A, 3, ['Depok'])
      var hasil = ujiR(k, k.A).values('A2:A5', { notFiltered: true, withRows: true })
      cek(['Ani', 'Caca', 'Dodi'], hasil.object.values)
      cek([[2, 2], [4, 5]], hasil.object.rows)
    })

    ujiKasus(k, 'values', 'notFiltered dengan dua sheet memakai filter sheet pertama', { batasan: true, api: [6, 0] }, function (cek) {
      ujiPasangFilter(k, k.A, 3, ['Depok'])
      ujiPasangFilter(k, k.B, 1, ['Medan'])
      cek(['Ani', 'Caca', 'Dodi', 'Eka', 'Fani', 'Hadi'], ujiR(k).values([[2, 'Nama', { endRow: 5 }]], { notFiltered: true }))
    })

    ujiKasus(k, 'values', 'filterViewName', { api: [6, 1] }, function (cek) {
      Sheets.Spreadsheets.batchUpdate({
        requests: [{
          addFilterView: {
            filter: {
              title: k.awalan + '_fv',
              range: { sheetId: ujiSheetId(k, k.A), startRowIndex: 0, endRowIndex: 5, startColumnIndex: 0, endColumnIndex: 8 },
              filterSpecs: [{ columnIndex: 2, filterCriteria: { hiddenValues: ['Bogor'] } }]
            }
          }
        }]
      }, k.id)
      var semua = ujiTampil(k, k.A, 'A2:F5')
      cek([semua[1], semua[3]], ujiR(k, k.A).values('A2:F5', { isAll: true, notFiltered: true, filterViewName: k.awalan + '_fv' }))
    })

    ujiKasus(k, 'getVisibleRows', 'sheet terfilter, addition, sheet tanpa filter', { api: [5, 0] }, function (cek) {
      ujiPasangFilter(k, k.A, 3, ['Depok'])
      var r = ujiR(k)
      cek(ujiBarisTampak(k, k.A, 0), r.getVisibleRows(), 'sheet pertama')
      cek(ujiBarisTampak(k, k.A, 10), r.getVisibleRows({ addition: 10 }), 'addition')
      cek(ujiBarisTampak(k, k.B, 0), r.getVisibleRows({ sheet: k.B }), 'sheet B')
    })

    ujiKasus(k, 'rangeProtection', 'Get dua sheet yang sama-sama punya proteksi', { api: [3, 0] }, function (cek) {
      ujiPasangProteksi(k, k.A)
      ujiPasangProteksi(k, k.B)
      var hasil = ujiR(k).rangeProtection(k.awalan + '_p', Get)
      cek([k.A, k.B], Array.from(hasil, function (p) { return p.sheet }).sort())
    })

    ujiKasus(k, 'rangeProtection', 'Get saat salah satu sheet tidak punya proteksi', { api: [3, 0] }, function (cek) {
      ujiPasangProteksi(k, k.A)
      cek(1, ujiR(k).rangeProtection(k.awalan + '_p', Get).length)
    })
  })
}

function ujiPasangFilter(k, nama, kolom, disembunyikan) {
  var sheet = ujiS(k, nama)
  sheet.getRange('A1:H5').createFilter()
    .setColumnFilterCriteria(kolom, SpreadsheetApp.newFilterCriteria().setHiddenValues(disembunyikan).build())
  SpreadsheetApp.flush()
}

function ujiPasangProteksi(k, nama) {
  ujiS(k, nama).getRange('A1:B2').protect().setDescription(k.awalan + '_p')
  SpreadsheetApp.flush()
}

function ujiBarisTampak(k, nama, tambah) {
  var sheet = ujiS(k, nama), hasil = [], awal = 0, jumlah = sheet.getMaxRows()
  for (var baris = 1; baris <= jumlah; baris++) {
    if (sheet.isRowHiddenByFilter(baris)) {
      if (!awal) awal = baris + tambah
    } else {
      hasil.push([awal, baris + tambah])
      awal = 0
    }
  }
  if (awal) hasil.push([awal, jumlah + tambah])
  return hasil
}

/* ================= Bagian 3: menulis nilai dan antrean ================= */

function ujiBagian3(k) {
  ujiJalankan(k, 'bagian3', function (k) {
    ujiKasus(k, 'setValues', 'satu nilai dan satu baris ke dua sheet', { api: [3, 2] }, function (cek) {
      var r = ujiR(k).setValues('I2:J2', 'x').setValues('A7:C7', ['a', 'b', 'c'])
      ujiRun(r)
      ;[k.A, k.B].forEach(function (n) {
        cek([['x', 'x']], ujiNilai(k, n, 'I2:J2'))
        cek([['a', 'b', 'c']], ujiNilai(k, n, 'A7:C7'))
      })
    })

    ujiKasus(k, 'setValues', 'array 2D dan beberapa range', { api: [3, 2] }, function (cek) {
      var r = ujiR(k).setValues('I2:J3', [[1, 2], [3, 4]]).setValues(['I5', 'J6'], ['p', 'q'])
      ujiRun(r)
      ;[k.A, k.B].forEach(function (n) {
        cek([[1, 2], [3, 4]], ujiNilai(k, n, 'I2:J3'))
        cek([['p', ''], ['', 'q']], ujiNilai(k, n, 'I5:J6'))
      })
    })

    ujiKasus(k, 'setValues', 'range berdasarkan nama header di dua sheet', { api: [5, 1] }, function (cek) {
      ujiRun(ujiR(k).setValues([[2, 'Nama'], [2, 'Umur'], [2, 'Tidak Ada']], ['p', 'q', 'z']))
      cek(['p', 'q'], ujiDatar(k, k.A, 'A2:B2'))
      cek('p', ujiNilai(k, k.B, 'B2')[0][0])
      cek('q', ujiNilai(k, k.B, 'D2')[0][0])
    })

    ujiKasus(k, 'setValues', 'function', { api: [3, 1] }, function (cek) {
      ujiRun(ujiR(k).setValues('J2:J3', function (sheet, kolom, baris) { return sheet.slice(-1) + '-' + kolom + baris }))
      cek(['A-J2', 'A-J2'], ujiDatar(k, k.A, 'J2:J3'))
      cek(['B-J2', 'B-J2'], ujiDatar(k, k.B, 'J2:J3'))
    })

    ujiKasus(k, 'setValues', 'formula() dan formula().date()', { api: [3, 1] }, function (cek) {
      ujiRun(ujiR(k).setValues('I2', formula().set('SUM(H2:H3)')).setValues('J2', formula().date(2030, 3, 15)))
      ;[k.A, k.B].forEach(function (n) {
        cek('=SUM(H2:H3)', ujiS(k, n).getRange('I2').getFormula())
        cek(3, ujiNilai(k, n, 'I2')[0][0])
        cek('=DATE(2030, 3, 15)', ujiS(k, n).getRange('J2').getFormula())
      })
    })

    ujiKasus(k, 'setValues', 'range terbuka sampai baris dan kolom terakhir', { api: [3, 1] }, function (cek) {
      ujiRun(ujiR(k).setValues('I2:I', 'x').setValues('A7:7', 'y'))
      ;[k.A, k.B].forEach(function (n) {
        cek(['x', 'x', 'x', 'x', ''], ujiDatar(k, n, 'I2:I6'))
        cek(['y', 'y', 'y', 'y', 'y', 'y', 'y', 'y', ''], ujiDatar(k, n, 'A7:I7'))
      })
    })

    ujiKasus(k, 'updateDate', 'tahun dan bulan di kolom terakhir tiap sheet (10 dan 12 kolom)', { api: [3, 1] }, function (cek) {
      ujiRun(ujiR(k).updateDate(initDate(2030, 3, 15)))
      cek([2030, 3], ujiDatar(k, k.A, 'J1:J2'))
      cek([2030, 3], ujiDatar(k, k.B, 'L1:L2'))
    })

    ujiKasus(k, 'empty', 'notasi A1 dan nama header di dua sheet', { api: [5, 2] }, function (cek) {
      ujiRun(ujiR(k).empty('C2:D3').empty([[2, 'Umur', { endRow: 5 }]]))
      cek(['', '', '', ''], ujiDatar(k, k.A, 'C2:D3'))
      cek(['', '', '', ''], ujiDatar(k, k.A, 'B2:B5'))
      cek(['', '', '', ''], ujiDatar(k, k.B, 'D2:D5'))
      cek('Eka', ujiNilai(k, k.B, 'B2')[0][0], 'kolom lain tetap')
    })

    ujiKasus(k, 'inputAsRaw', 'teks formula disimpan apa adanya', { api: [2, 1] }, function (cek) {
      ujiRun(ujiR(k).inputAsRaw().setValues('I2', '=1+1'))
      ;[k.A, k.B].forEach(function (n) {
        cek('', ujiS(k, n).getRange('I2').getFormula())
        cek('=1+1', ujiNilai(k, n, 'I2')[0][0])
      })
    })

    ujiKasus(k, 'append', 'baris baru di sheet pertama saja, tanpa run()', { api: [2, 1] }, function (cek) {
      ujiR(k).append('A1', [['Ela', 60, 'Solo']])
      cek(['Ela', 60, 'Solo'], ujiDatar(k, k.A, 'A6:C6'))
      cek('', ujiNilai(k, k.B, 'B6')[0][0])
      cek(31, ujiS(k, k.A).getMaxRows(), 'baris disisipkan')
    })

    ujiKasus(k, 'append', 'opsi sheet, isRaw, overwrite', { api: [3, 1] }, function (cek) {
      ujiR(k).append('A1', [['=1+1']], { sheet: k.B, isRaw: true, overwrite: true })
      cek('=1+1', ujiNilai(k, k.B, 'A6')[0][0])
      cek('', ujiS(k, k.B).getRange('A6').getFormula())
      cek(35, ujiS(k, k.B).getMaxRows(), 'tidak menyisipkan baris')
    })

    ujiKasus(k, 'run', 'afterRun per batch dengan parameter, antrean kosong setelahnya', { api: [2, 2] }, function (cek) {
      var panggilan = []
      var r = ujiR(k, [k.A, k.B], { batch: 1, afterRun: function (sisa, tanda) { panggilan.push([sisa, tanda]) } })
      r.merge('I1:J1')
      cek(2, ujiRun(r, 'tanda').length, 'jumlah balasan')
      cek([[1, 'tanda'], [0, 'tanda']], panggilan)
      cek(0, r.requests.length + r.valueRequests.length)
      cek(2, r.run('lagi').length, 'run kosong mengembalikan balasan lama')
      cek(2, panggilan.length)
    })

    ujiKasus(k, 'run', 'updateValueFirst menentukan urutan', { api: [3, 4] }, function (cek) {
      var sisip = function (n) {
        return { insertDimension: { range: { sheetId: ujiSheetId(k, n), dimension: 'ROWS', startIndex: 0, endIndex: 1 } } }
      }
      ujiRun(ujiR(k, k.A).addRequests(sisip(k.A)).setValues('I2', 'tanda'))
      cek('tanda', ujiNilai(k, k.A, 'I2')[0][0], 'request dulu')
      var r = ujiR(k, k.B).addRequests(sisip(k.B)).setValues('I2', 'tanda')
      r.updateValueFirst = true
      ujiRun(r)
      cek('tanda', ujiNilai(k, k.B, 'I3')[0][0], 'value dulu')
    })

    ujiKasus(k, 'addRequests', 'array, object tunggal, dan antrean dari konstruktor', { api: [2, 2] }, function (cek) {
      var beku = function (n, baris) {
        return { updateSheetProperties: { properties: { sheetId: ujiSheetId(k, n), gridProperties: { frozenRowCount: baris } }, fields: 'gridProperties.frozenRowCount' } }
      }
      var r = ujiR(k, k.A, { requests: initArray([beku(k.A, 1)]), valueRequests: initArray([{ range: k.A + '!I1', values: [['awal']] }]) })
      r.addRequests([beku(k.B, 2)])
      cek(2, r.requests.length)
      ujiRun(r)
      cek([1, 2], [ujiS(k, k.A).getFrozenRows(), ujiS(k, k.B).getFrozenRows()])
      cek('awal', ujiNilai(k, k.A, 'I1')[0][0])
    })

    ujiKasus(k, 'batchUpdate', 'langsung dikirim; tanpa requests error', { api: [2, 1] }, function (cek) {
      var r = ujiR(k)
      var jawaban = r.batchUpdate({
        requests: [{ updateSheetProperties: { properties: { sheetId: ujiSheetId(k, k.B), gridProperties: { frozenColumnCount: 1 } }, fields: 'gridProperties.frozenColumnCount' } }],
        withoutRetry: true
      })
      cek(true, !!jawaban)
      cek(1, ujiS(k, k.B).getFrozenColumns())
      ujiHarusError(cek, /request/i, function () { r.batchUpdate() })
    })

    ujiKasus(k, 'processEdit / processRequest / deleteInvalidRequest / addValueRequests / addEmptyValueRequests', 'method internal', { api: [2, 3] }, function (cek) {
      var r = ujiR(k, k.A)
      r.addValueRequests({ range: k.A + '!I1', values: [['v']] }, [{}])
      r.addEmptyValueRequests(k.A + '!A2', [123])
      r.addRequests({}, { mergeCells: { range: { sheetId: ujiSheetId(k, k.A), startRowIndex: 8, endRowIndex: 9, startColumnIndex: 0, endColumnIndex: 2 }, mergeType: 'MERGE_ALL' } })
      r.deleteInvalidRequest()
      cek([1, 1, 1], [r.requests.length, r.valueRequests.length, r.emptyValueRequests.length])
      r.processEdit()
      r.processRequest()
      cek([0, 0], [r.requests.length, r.valueRequests.length])
      cek('v', ujiNilai(k, k.A, 'I1')[0][0])
      cek(true, ujiS(k, k.A).getRange('A9').isPartOfMerge())
    })

    ujiKasus(k, 'processRange / toGridRange / isRangesAnArray', 'hasil notasi dan GridRange', { api: [6, 0] }, function (cek) {
      var r = ujiR(k)
      cek([k.A + '!A1:B2', k.B + '!A1:B2'], r.processRange('A1:B2'))
      cek([k.A + '!A2:B2', k.B + '!B2:D2'], r.processRange([2, 'Nama', { endColumn: 'Umur' }]))
      cek([k.A + '!A2:C', k.B + '!A2:C'], r.processRange([2, 1, { endColumn: 3, untilLastRow: true }]))
      cek(['A1'], r.processRange('A1', { withoutSheet: true }))
      cek([k.A + '!#SKIP#', k.B + '!#SKIP#'], r.processRange([2, 'Tidak Ada'], { includeInvalid: true }))
      cek([k.B + '!A1'], r.processRange('A1', { except: k.A }))
      cek({ sheetId: ujiSheetId(k, k.B), startColumnIndex: 0, endColumnIndex: 3, startRowIndex: 0, endRowIndex: 3 }, r.toGridRange(k.B, 'A1:C3'))
      cek([true, false, true], [r.isRangesAnArray(['A1', 'B1']), r.isRangesAnArray([2, 'Nama']), r.isRangesAnArray([[2, 1], [3, 1]])])
    })

    ujiKasus(k, 'processRange', 'angka 0 sebagai baris atau kolom menghasilkan error', { baca: true, api: [2, 0] }, function (cek) {
      var r = ujiR(k)
      ;[[0, 1], [1, 0], [1, [1, 0]], [1, 1, { endRow: 0 }], [1, 1, { endColumn: 0 }], [[1, 1], [1, 0]]].forEach(function (range) {
        ujiHarusError(cek, /dimulai dari 1|start at 1/i, function () { r.processRange(range) }, JSON.stringify(range))
      })
      ujiHarusError(cek, /dimulai dari 1|start at 1/i, function () { ujiR(k, k.A).processRange([1, 0], { sheet: k.B }) }, 'opsi sheet di luar pilihan')
      cek([k.A + '!A2:C2', k.B + '!A2:C2'], r.processRange([2, 1, { endColumn: 3 }]), 'angka mulai dari 1 tetap jalan')
    })
  })
}

/* ================= Bagian 4: sheet (duplikat, ganti nama, posisi) ================= */

function ujiBagian4(k) {
  ujiJalankan(k, 'bagian4', function (k) {
    ujiKasus(k, 'duplicateSheet', 'function untuk dua sheet, lalu setValues ke salinannya', { api: [5, 5] }, function (cek) {
      var r = ujiR(k).duplicateSheet(function (n) { return n + '_kopi' })
      var kopi = [k.A + '_kopi', k.B + '_kopi']
      cek(kopi, ujiPilihan(r))
      cek([k.A, k.B].concat(kopi).sort(), ujiJudulUji(k))
      ujiRun(r.setValues('J3', 'salinan'))
      cek(['salinan', 'salinan'], kopi.map(function (n) { return ujiApiSel(k, n, 'J3') }))
      cek(['', ''], [ujiApiSel(k, k.A, 'J3'), ujiApiSel(k, k.B, 'J3')], 'sumber tidak berubah')
      cek(ujiApiBlok(k, k.B, 'A1:H5'), ujiApiBlok(k, kopi[1], 'A1:H5'), 'isi salinan')
    })

    ujiKasus(k, 'duplicateSheet', 'string untuk satu sheet', { api: [4, 3] }, function (cek) {
      var r = ujiR(k, k.A).duplicateSheet(k.awalan + '_S')
      cek([k.awalan + '_S'], ujiPilihan(r))
      cek(ujiApiBlok(k, k.A, 'A1:H5'), ujiApiBlok(k, k.awalan + '_S', 'A1:H5'))
    })

    ujiKasus(k, 'duplicateSheet', 'string dengan dua sheet dan nama terpakai: error tanpa menyalin', { api: [6, 0] }, function (cek) {
      var sebelum = ujiJudulUji(k)
      ujiHarusError(cek, /function/i, function () { ujiR(k).duplicateSheet(k.awalan + '_S') })
      var r = ujiR(k, k.A)
      ujiHarusError(cek, /dipakai|used/i, function () { r.duplicateSheet(k.B) })
      ujiHarusError(cek, /lebih dari satu|more than one/i, function () { ujiR(k).duplicateSheet(function () { return k.awalan + '_S' }) })
      cek(sebelum, ujiJudulUji(k))
      cek([k.A], ujiPilihan(r), 'pilihan tidak berubah')
      cek('Kota', ujiApiSel(k, k.B, 'A1'))
    })

    ujiKasus(k, 'renameSheet', 'string untuk satu sheet, lalu setValues langsung', { api: [5, 3] }, function (cek) {
      var baru = k.awalan + '_R'
      var id = ujiSheetId(k, k.A)
      var r = ujiR(k, k.A).renameSheet(baru)
      cek([baru], ujiPilihan(r))
      cek([k.B, baru].sort(), ujiJudulUji(k))
      ujiRun(r.setValues('I2', 'setelah'))
      cek('setelah', ujiApiSel(k, baru, 'I2'))
      cek(id, ujiApiSheetId(k, baru))
    })

    ujiKasus(k, 'renameSheet', 'function untuk dua sheet, lalu setValues', { api: [5, 3] }, function (cek) {
      var r = ujiR(k).renameSheet(function (n) { return n + '_baru' })
      cek([k.A + '_baru', k.B + '_baru'].sort(), ujiJudulUji(k))
      ujiRun(r.setValues('I2', 'dua'))
      cek(['dua', 'dua'], [ujiApiSel(k, k.A + '_baru', 'I2'), ujiApiSel(k, k.B + '_baru', 'I2')])
    })

    ujiKasus(k, 'renameSheet', 'string dengan dua sheet dan nama terpakai: error', { api: [5, 0] }, function (cek) {
      ujiHarusError(cek, /function/i, function () { ujiR(k).renameSheet(k.awalan + '_R') })
      ujiHarusError(cek, /dipakai|used/i, function () { ujiR(k, k.A).renameSheet(k.B) })
      cek([k.A, k.B], ujiJudulUji(k))
    })

    ujiKasus(k, 'renameSheet', 'menukar dua nama', { api: [4, 2] }, function (cek) {
      var r = ujiR(k).renameSheet(function (n) { return n === k.A ? k.B : k.A })
      cek([k.B, k.A], ujiPilihan(r))
      cek('Kota', ujiApiSel(k, k.A, 'A1'))
      cek('Nama', ujiApiSel(k, k.B, 'A1'))
      ujiRun(r.setValues('I2', function (n) { return n }))
      cek(k.B, ujiApiSel(k, k.B, 'I2'), 'setValues setelah tukar')
    })

    ujiKasus(k, 'newSheetNames / applySheetNames / resetLayoutCache', 'method internal', { api: [5, 2] }, function (cek) {
      var r = ujiR(k)
      var nama = r.newSheetNames(function (n) { return n + '_i' }, false)
      cek([k.A + '_i', k.B + '_i'], nama)
      r.applySheetNames(nama)
      cek([k.A + '_i', k.B + '_i'].sort(), ujiJudulUji(k))
      r.headers()
      r.max(Row)
      r.resetLayoutCache()
      cek(0, Object.keys(r.cache).filter(function (key) { return /^(headers_|max_)/.test(key) }).length)
    })

    ujiKasus(k, 'changeSheetPosition', 'dua sheet ke posisi 1 sesuai urutan pilihan', { api: [4, 1] }, function (cek) {
      ujiR(k, [k.B, k.A]).changeSheetPosition(1)
      cek([k.B, k.A], ujiJudul(k).slice(0, 2))
    })

    ujiKasus(k, 'placeSheetBefore', 'dua sheet ke sebelum sheet ketiga, dan target tidak ada', { api: [6, 2] }, function (cek) {
      var c = k.awalan + '_C'
      SpreadsheetApp.openById(k.id).insertSheet(c, 0)
      SpreadsheetApp.flush()
      var r = ujiR(k, [k.B, k.A])
      r.placeSheetBefore(c)
      var judul = ujiJudul(k), posisi = judul.indexOf(k.B)
      cek([k.B, k.A, c], judul.slice(posisi, posisi + 3))
      r.placeSheetBefore(k.awalan + '_TIDAK_ADA')
      cek(judul, ujiJudul(k))
    })

    ujiKasus(k, 'toggleView', 'sembunyikan dan tampilkan sheet, dengan except', { api: [6, 3] }, function (cek) {
      var tersembunyi = function () {
        return ujiDaftarSheet(k).filter(function (p) { return p.title === k.A || p.title === k.B })
          .sort(function (a, b) { return a.title < b.title ? -1 : 1 }).map(function (p) { return !!p.hidden })
      }
      ujiRun(ujiR(k).toggleView(Sheet, false, { except: k.B }))
      cek([true, false], tersembunyi(), 'except B')
      ujiRun(ujiR(k).toggleView(Sheet, false))
      cek([true, true], tersembunyi())
      ujiRun(ujiR(k).toggleView(Sheet, true))
      cek([false, false], tersembunyi())
    })
  })
}

/* ================= Bagian 5: format dan tampilan ================= */

function ujiBagian5(k) {
  ujiJalankan(k, 'bagian5', function (k) {
    var duaSheet = function (fungsi) { [k.A, k.B].forEach(fungsi) }

    ujiKasus(k, 'alignHorizontal', 'Center di dua sheet', { api: [2, 1] }, function (cek) {
      ujiRun(ujiR(k).alignHorizontal('A2:B3', Center))
      duaSheet(function (n) {
        cek('center', ujiS(k, n).getRange('B3').getHorizontalAlignment())
      })
    })

    ujiKasus(k, 'merge', 'MergeAll dan MergeHorizontally di dua sheet', { api: [3, 2] }, function (cek) {
      ujiRun(ujiR(k).merge('I2:J3').merge('I5:J6', MergeHorizontally))
      duaSheet(function (n) {
        var daftar = ujiS(k, n).getRange('I1:J8').getMergedRanges().map(function (r) { return r.getA1Notation() }).sort()
        cek(['I2:J3', 'I5:J5', 'I6:J6'], daftar)
      })
    })

    ujiKasus(k, 'unmerge', 'dua sheet', { api: [2, 1] }, function (cek) {
      duaSheet(function (n) { ujiS(k, n).getRange('I2:J3').merge() })
      SpreadsheetApp.flush()
      ujiRun(ujiR(k).unmerge('I2:J3'))
      duaSheet(function (n) { cek(false, ujiS(k, n).getRange('I2').isPartOfMerge()) })
    })

    ujiKasus(k, 'setColor', 'Text hex dan Background object di dua sheet', { api: [2, 2] }, function (cek) {
      ujiRun(ujiR(k).setColor('A1:B1', '#ff0000', Text).setColor('A1:B1', { red: 0, green: 1, blue: 0 }, Background))
      duaSheet(function (n) {
        cek('#ff0000', ujiS(k, n).getRange('B1').getFontColor())
        cek('#00ff00', ujiS(k, n).getRange('B1').getBackground())
      })
    })

    ujiKasus(k, 'setColor', 'object kosong menghapus warna; tipe tidak valid dilewati', { api: [2, 1] }, function (cek) {
      duaSheet(function (n) { ujiS(k, n).getRange('A1').setBackground('#123456') })
      SpreadsheetApp.flush()
      var r = ujiR(k).setColor('A1', '#000', 'SALAH')
      cek(0, r.requests.length, 'tipe tidak valid')
      ujiRun(r.setColor('A1', {}, Background))
      duaSheet(function (n) { cek('#ffffff', ujiS(k, n).getRange('A1').getBackground()) })
    })

    ujiKasus(k, 'addConditionalFormatting', 'BooleanRule dan GradientRule di dua sheet', { api: [4, 2] }, function (cek) {
      var r = ujiR(k)
        .addConditionalFormatting('B2:B5', BooleanRule, { condition: { type: NumberGreater, values: [{ userEnteredValue: '25' }] }, format: { backgroundColor: { red: 1 } } })
        .addConditionalFormatting('D2:D5', GradientRule, { minpoint: { color: { red: 1 }, type: 'MIN' }, maxpoint: { color: { green: 1 }, type: 'MAX' } })
      ujiRun(r)
      duaSheet(function (n) {
        var aturan = ujiMeta(k, n, 'conditionalFormats').conditionalFormats || []
        cek(2, aturan.length, n)
        cek([true, true], [aturan.some(function (a) { return !!a.booleanRule }), aturan.some(function (a) { return !!a.gradientRule })])
      })
    })

    ujiKasus(k, 'resize', 'nomor kolom dan nama header', { api: [4, 1] }, function (cek) {
      ujiRun(ujiR(k).resize(9, 222).resize(['Umur', 'Kota'], 155))
      duaSheet(function (n) { cek(222, ujiS(k, n).getColumnWidth(9)) })
      cek([155, 155], [ujiS(k, k.A).getColumnWidth(2), ujiS(k, k.A).getColumnWidth(3)])
      cek([155, 155], [ujiS(k, k.B).getColumnWidth(4), ujiS(k, k.B).getColumnWidth(1)])
    })

    ujiKasus(k, 'autoFill', 'pola angka di dua sheet', { api: [2, 1] }, function (cek) {
      ujiRun(ujiR(k).autoFill('H2:H6'))
      duaSheet(function (n) { cek([1, 2, 3, 4, 5], ujiDatar(k, n, 'H2:H6')) })
    })

    ujiKasus(k, 'formatDate', 'pola tanggal di dua sheet', { api: [2, 1] }, function (cek) {
      ujiRun(ujiR(k).formatDate('I2:I5', 'yyyy-mm-dd'))
      duaSheet(function (n) { cek('yyyy-mm-dd', ujiS(k, n).getRange('I5').getNumberFormat()) })
    })

    ujiKasus(k, 'toggleView', 'baris: sembunyikan lalu tampilkan', { api: [3, 2] }, function (cek) {
      var status = function (n) {
        var s = ujiS(k, n)
        return [1, 2, 3, 4].map(function (b) { return s.isRowHiddenByUser(b) })
      }
      ujiRun(ujiR(k).toggleView(Row, false, { columnOrRow: 2, count: 2 }))
      duaSheet(function (n) { cek([false, true, true, false], status(n)) })
      ujiRun(ujiR(k).toggleView(Row, true, { columnOrRow: 2, count: 2 }))
      duaSheet(function (n) { cek([false, false, false, false], status(n)) })
    })

    ujiKasus(k, 'toggleView', 'kolom berdasarkan nama header', { api: [4, 1] }, function (cek) {
      ujiRun(ujiR(k).toggleView(Column, false, { columnOrRow: 'Umur' }))
      cek([false, true, false], [1, 2, 3].map(function (c) { return ujiS(k, k.A).isColumnHiddenByUser(c) }))
      cek([false, true, false], [3, 4, 5].map(function (c) { return ujiS(k, k.B).isColumnHiddenByUser(c) }))
    })

    ujiKasus(k, 'replace', 'teks di dua sheet, dan except', { api: [3, 2] }, function (cek) {
      ujiRun(ujiR(k).replace({ find: 'Bogor', replace: 'Bekasi' }))
      cek(['Bekasi', 'Depok', 'Bekasi', 'Bandung'], ujiDatar(k, k.A, 'C2:C5'))
      cek(['Bandung', 'Bekasi', 'Medan', 'Bekasi'], ujiDatar(k, k.B, 'A2:A5'))
      ujiRun(ujiR(k).replace({ find: 'Bekasi', replace: 'Tegal', except: k.B }))
      cek('Tegal', ujiNilai(k, k.A, 'C2')[0][0])
      cek('Bekasi', ujiNilai(k, k.B, 'A3')[0][0], 'except')
    })

    ujiKasus(k, 'replace', 'range, matchEntire, matchCase, regex, includeFormula, find kosong', { api: [3, 2] }, function (cek) {
      var r = ujiR(k)
      cek(0, r.replace({ find: '' }).requests.length, 'find kosong')
      r.replace({ find: 'bogor', replace: 'X', matchCase: true })
        .replace({ find: 'Bog', replace: 'Y', matchEntire: true })
        .replace({ find: '^Bandung$', replace: 'Z', regex: true, range: 'A2:C5' })
        .replace({ find: 'B2*2', replace: 'B2*3', includeFormula: true, sheet: k.A })
      ujiRun(r)
      cek(['Bogor', 'Depok', 'Bogor', 'Z'], ujiDatar(k, k.A, 'C2:C5'))
      cek(['Z', 'Bogor', 'Medan', 'Bogor'], ujiDatar(k, k.B, 'A2:A5'))
      cek('=B2*3', ujiS(k, k.A).getRange('G2').getFormula())
    })

    ujiKasus(k, 'filter', 'nama header di dua sheet', { api: [5, 2] }, function (cek) {
      ujiRun(ujiR(k).filter('A1:H5', 'Kota', { hiddenValues: ['Bogor'] }))
      var status = function (n) {
        var s = ujiS(k, n)
        return [2, 3, 4, 5].map(function (b) { return s.isRowHiddenByFilter(b) })
      }
      cek([true, false, true, false], status(k.A))
      cek([false, true, false, true], status(k.B))
    })

    ujiKasus(k, 'filter', 'nomor kolom, filter lama diganti', { api: [3, 1] }, function (cek) {
      ujiPasangFilter(k, k.A, 3, ['Depok'])
      ujiRun(ujiR(k, k.A).filter('A1:H5', 2, { hiddenValues: ['20'] }))
      cek([true, false], [ujiS(k, k.A).isRowHiddenByFilter(2), ujiS(k, k.A).isRowHiddenByFilter(3)])
    })

    ujiKasus(k, 'filter', 'range array dengan headerRow per sheet (memakai baris 1)', { batasan: true, api: [6, 2] }, function (cek) {
      duaSheet(function (n) { ujiS(k, n).insertRowBefore(1).getRange('A1').setValue('Judul') })
      SpreadsheetApp.flush()
      resetCache()
      var headerRow = {}
      headerRow[k.A] = 2
      headerRow[k.B] = 2
      ujiRun(ujiR(k, null, { headerRow: headerRow }).filter([[2, 1, { endColumn: 8, endRow: 6 }]], 'Kota', { hiddenValues: ['Bogor'] }))
      cek([true, false], [ujiS(k, k.A).isRowHiddenByFilter(3), ujiS(k, k.A).isRowHiddenByFilter(4)])
      cek([false, true], [ujiS(k, k.B).isRowHiddenByFilter(3), ujiS(k, k.B).isRowHiddenByFilter(4)])
    })

    ujiKasus(k, 'search', 'Row: header, daftar teks, NotEmpty, teks kosong, default', { api: [10, 0] }, function (cek) {
      var r = ujiR(k)
      cek(3, r.search(1, 'Nama', 'Budi', Row))
      cek(3, r.search(1, 'Nama', 'Fani', Row, { sheet: k.B }), 'sheet B')
      cek(4, r.search(1, 1, ['Zzz', 'Caca'], Row), 'daftar')
      cek(5, r.search(1, 1, NotEmpty, Row), 'NotEmpty')
      cek(6, r.search(1, 1, '', Row), 'kosong')
      cek(-1, r.search(1, 1, 'Zzz', Row, { defaultValue: -1 }), 'default')
    })

    ujiKasus(k, 'search', 'Column: mencari ke kanan di satu baris', { baca: true, api: [3, 0] }, function (cek) {
      cek(3, ujiR(k).search(3, 1, 'Depok', Column))
    })

    ujiKasus(k, 'search', 'Row: matchEntire, matchCase, regex, includeFormula', { baca: true, api: [10, 0] }, function (cek) {
      var r = ujiR(k)
      cek(0, r.search(1, 1, 'Bud', Row, { matchEntire: true }))
      cek(0, r.search(1, 1, 'budi', Row, { matchCase: true }))
      cek(4, r.search(1, 1, '^Ca', Row, { regex: true }))
      cek(2, r.search(1, 7, 'B2*2', Row, { includeFormula: true }))
    })
  })
}

/* ================= Bagian 6: struktur (hapus, salin, sisip, pindah) ================= */

function ujiBagian6(k) {
  ujiJalankan(k, 'bagian6', function (k) {
    var duaSheet = function (fungsi) { [k.A, k.B].forEach(fungsi) }

    ujiKasus(k, 'delete', 'Row: rentang di dua sheet', { api: [2, 1] }, function (cek) {
      ujiR(k).delete(Row, { number: [3, 4] })
      cek(['Ani', 'Dodi', ''], ujiDatar(k, k.A, 'A2:A4'))
      cek(['Eka', 'Hadi', ''], ujiDatar(k, k.B, 'B2:B4'))
      cek(28, ujiS(k, k.A).getMaxRows())
    })

    ujiKasus(k, 'delete', 'Column dengan except', { api: [2, 1] }, function (cek) {
      var r = ujiR(k).delete(Column, { number: 1, except: k.B })
      cek('Umur', ujiNilai(k, k.A, 'A1')[0][0])
      cek('Kota', ujiNilai(k, k.B, 'A1')[0][0])
      cek([k.A], ujiPilihan(r), 'pilihan ikut berubah')
    })

    ujiKasus(k, 'delete', 'Sheet dengan include', { api: [3, 1] }, function (cek) {
      ujiR(k).delete(Sheet, { include: k.B })
      cek([k.A], ujiJudulUji(k))
    })

    ujiKasus(k, 'delete', 'Sheet dua sekaligus', { api: [3, 1] }, function (cek) {
      ujiR(k).delete(Sheet)
      cek([], ujiJudulUji(k))
    })

    ujiKasus(k, 'delete', 'Protection dengan key, lalu semua', { api: [6, 2] }, function (cek) {
      duaSheet(function (n) {
        ujiPasangProteksi(k, n)
        ujiS(k, n).getRange('D1:D2').protect().setDescription('lain')
      })
      SpreadsheetApp.flush()
      var deskripsi = function (n) {
        return (ujiMeta(k, n, 'protectedRanges').protectedRanges || []).map(function (p) { return p.description })
      }
      ujiRun(ujiR(k).delete(Protection, { key: k.awalan + '_p' }))
      duaSheet(function (n) { cek(['lain'], deskripsi(n)) })
      ujiRun(ujiR(k).delete(Protection))
      duaSheet(function (n) { cek([], deskripsi(n)) })
    })

    ujiKasus(k, 'delete', 'Filter di dua sheet', { api: [3, 1] }, function (cek) {
      ujiPasangFilter(k, k.A, 3, ['Depok'])
      ujiPasangFilter(k, k.B, 1, ['Medan'])
      ujiRun(ujiR(k).delete(Filter))
      duaSheet(function (n) { cek(false, !!ujiMeta(k, n, 'basicFilter').basicFilter) })
    })

    ujiKasus(k, 'copyPaste', 'tanpa targetRange: sheet pertama ke sheet lain', { api: [3, 1] }, function (cek) {
      ujiRun(ujiR(k).copyPaste('A1:B2'))
      cek(ujiNilai(k, k.A, 'A1:B2'), ujiNilai(k, k.B, 'A1:B2'))
      cek('Nama', ujiNilai(k, k.B, 'A1')[0][0])
    })

    ujiKasus(k, 'copyPaste', 'targetRange: tiap sheet menyalin miliknya, PasteValues', { api: [3, 1] }, function (cek) {
      ujiRun(ujiR(k).copyPaste('G2:G3', { targetRange: 'I2:I3', pasteType: PasteValues }))
      cek([40, 60], ujiDatar(k, k.A, 'I2:I3'))
      cek([42, 62], ujiDatar(k, k.B, 'I2:I3'))
      cek('', ujiS(k, k.A).getRange('I2').getFormula(), 'PasteValues')
    })

    ujiKasus(k, 'copyPaste', 'sourceSheet, dan targetSheet', { api: [4, 2] }, function (cek) {
      ujiRun(ujiR(k).copyPaste('A2', { sourceSheet: k.B }))
      cek('Bandung', ujiNilai(k, k.A, 'A2')[0][0])
      ujiRun(ujiR(k).copyPaste('B2', { sourceSheet: k.A, targetSheet: k.B, targetRange: 'I5' }))
      cek(20, ujiNilai(k, k.B, 'I5')[0][0])
      cek('', ujiNilai(k, k.A, 'I5')[0][0])
    })

    ujiKasus(k, 'insertAfter', 'baris dengan count di dua sheet', { api: [2, 1] }, function (cek) {
      ujiR(k).insertAfter(2, Row, { count: 2 })
      duaSheet(function (n) {
        cek(['', ''], ujiDatar(k, n, 'A3:A4'))
      })
      cek('Budi', ujiNilai(k, k.A, 'A5')[0][0])
      cek(32, ujiS(k, k.A).getMaxRows())
    })

    ujiKasus(k, 'insertAfter', 'kolom setelah header, dan input tidak valid', { api: [4, 1] }, function (cek) {
      var r = ujiR(k)
      r.insertAfter('Umur', Column, { inherit: false })
      cek(['Umur', '', 'Kota'], ujiDatar(k, k.A, 'B1:D1'))
      cek(['Umur', '', 'Nilai'], ujiDatar(k, k.B, 'D1:F1'))
      cek(4, r.column('Kota'), 'nomor kolom ikut bergeser')
      ujiHarusError(cek, /valid/i, function () { r.insertAfter('Nama', Row) })
      ujiHarusError(cek, /valid/i, function () { r.insertAfter(1, 'SALAH') })
    })

    ujiKasus(k, 'move', 'kolom berdasarkan nama header di dua sheet', { api: [4, 1] }, function (cek) {
      ujiR(k).move('Nama', Column, 'Total')
      cek(['Umur', 'Kota', 'Nilai', 'Nama', 'Total'], ujiDatar(k, k.A, 'A1:E1'))
      cek(['Kota', 'Nilai', 'Umur', 'Nilai', 'Nama', 'Total'], ujiDatar(k, k.B, 'A1:F1'))
    })

    ujiKasus(k, 'move', 'baris berdasarkan indeks, opsi sheet, dan baris berupa teks', { api: [3, 1] }, function (cek) {
      var r = ujiR(k)
      r.move(1, Row, 4, { sheet: k.A })
      cek(['Nama', 'Budi', 'Caca', 'Ani', 'Dodi'], ujiDatar(k, k.A, 'A1:A5'))
      cek(['Nama', 'Eka', 'Fani', 'Gita', 'Hadi'], ujiDatar(k, k.B, 'B1:B5'))
      ujiHarusError(cek, /valid/i, function () { r.move('Nama', Row, 2) })
    })

    ujiKasus(k, 'insertCell', 'geser ke bawah dan ke kanan di dua sheet', { api: [3, 2] }, function (cek) {
      ujiR(k).insertCell('A2:A3', Row)
      cek(['', '', 'Ani'], ujiDatar(k, k.A, 'A2:A4'))
      cek(['', '', 'Bandung'], ujiDatar(k, k.B, 'A2:A4'))
      ujiR(k).insertCell('B5', Column)
      cek(['', 50], ujiDatar(k, k.A, 'B5:C5'))
      ujiHarusError(cek, /tipe|type/i, function () { ujiR(k).insertCell('A1', '') })
    })
  })
}

/* ================= Bagian 7: proteksi ================= */

function ujiBagian7(k) {
  ujiJalankan(k, 'bagian7', function (k) {
    var duaSheet = function (fungsi) { [k.A, k.B].forEach(fungsi) }
    var saya = Session.getEffectiveUser().getEmail()
    var proteksi = function (n) { return ujiMeta(k, n, 'protectedRanges').protectedRanges || [] }
    var punyaSaya = function (p) {
      var users = (p.editors && p.editors.users) || []
      return users.map(function (u) { return u.toLowerCase() }).indexOf(saya.toLowerCase()) >= 0
    }

    ujiKasus(k, 'protect', 'seluruh sheet dengan unprotectedRange, lalu diganti', { api: [6, 2] }, function (cek) {
      ujiRun(ujiR(k).protect({ description: 'ujiP', editors: saya, unprotectedRange: 'A2:B3' }))
      duaSheet(function (n) {
        var daftar = proteksi(n)
        cek(1, daftar.length)
        cek([1, true], [(daftar[0].unprotectedRanges || []).length, punyaSaya(daftar[0])])
      })
      ujiRun(ujiR(k).protect({ description: 'ujiP2', editors: saya }))
      duaSheet(function (n) { cek(['ujiP2'], proteksi(n).map(function (p) { return p.description })) })
    })

    ujiKasus(k, 'protect', 'range, deleteOldProtection true dan false', { api: [8, 3] }, function (cek) {
      ujiRun(ujiR(k).protect({ range: 'A1:B2', editors: saya }))
      ujiRun(ujiR(k).protect({ range: 'A1:B2', editors: saya }))
      duaSheet(function (n) { cek(1, proteksi(n).length, 'proteksi lama dihapus') })
      ujiRun(ujiR(k).protect({ range: 'D1:D2', editors: saya, deleteOldProtection: false }))
      duaSheet(function (n) { cek(2, proteksi(n).length) })
    })

    if (/@gmail\.com$/i.test(saya))
      ujiKasus(k, 'protect', 'editor tanpa @ dilengkapi jadi alamat Gmail', { api: [6, 2] }, function (cek) {
        var nama = saya.split('@')[0]
        var editorAntrean = function (r) {
          return Array.from(r.requests).filter(function (q) { return !!q.addProtectedRange }).map(function (q) {
            return Array.from(q.addProtectedRange.protectedRange.editors.users)
          })
        }
        var r = ujiR(k).protect({ range: 'A1:B2', editors: nama })
        cek([[nama + '@gmail.com'], [nama + '@gmail.com']], editorAntrean(r), 'satu nama')
        ujiRun(r)
        duaSheet(function (n) { cek([true], proteksi(n).map(punyaSaya)) })
        cek([[nama + '@gmail.com', 'orang@contoh.com']], editorAntrean(ujiR(k, k.A).protect({ range: 'D1:D2', editors: [nama, 'orang@contoh.com'] })), 'array, alamat lengkap tetap')
      })
    else
      ujiLewati(k, 'protect', 'editor tanpa @ dilengkapi jadi alamat Gmail', 'akun uji bukan akun Gmail')

    ujiKasus(k, 'protect', 'dua kali pada object yang sama tidak menumpuk proteksi', { api: [6, 2] }, function (cek) {
      var r = ujiR(k)
      ujiRun(r.protect({ range: 'A1:B2', editors: saya }))
      ujiRun(r.protect({ range: 'A1:B2', editors: saya }))
      duaSheet(function (n) { cek(1, proteksi(n).length) })
    })

    ujiKasus(k, 'rangeProtection', 'Add dan Update hanya dengan email sendiri', { api: [8, 2] }, function (cek) {
      duaSheet(function (n) { ujiPasangProteksi(k, n) })
      var deskripsi = k.awalan + '_p'
      ujiRun(ujiR(k).rangeProtection(deskripsi, Add, { editors: [saya] }))
      duaSheet(function (n) { cek([1, true], [proteksi(n).length, punyaSaya(proteksi(n)[0])], 'Add') })
      ujiRun(ujiR(k).rangeProtection(deskripsi, Update, { editors: [saya] }))
      duaSheet(function (n) { cek([1, true], [proteksi(n).length, punyaSaya(proteksi(n)[0])], 'Update') })
    })

    ujiKasus(k, 'rangeProtection', 'Delete editor (pemilik tetap), lalu Delete proteksinya', { api: [8, 2] }, function (cek) {
      duaSheet(function (n) { ujiPasangProteksi(k, n) })
      var deskripsi = k.awalan + '_p'
      ujiRun(ujiR(k).rangeProtection(deskripsi, Delete, { editors: [saya] }))
      duaSheet(function (n) { cek(1, proteksi(n).length, 'proteksi masih ada') })
      ujiRun(ujiR(k).rangeProtection(deskripsi, Delete))
      duaSheet(function (n) { cek(0, proteksi(n).length) })
    })

    ujiKasus(k, 'rangeProtection', 'Get, Add, Update, Delete saat satu sheet tidak punya proteksi', { api: [12, 3] }, function (cek) {
      ujiPasangProteksi(k, k.A)
      var deskripsi = k.awalan + '_p'
      cek([k.A], Array.from(ujiR(k).rangeProtection(deskripsi, Get), function (p) { return p.sheet }), 'Get')
      cek(0, ujiR(k, k.B).rangeProtection(deskripsi, Get).length, 'Get hanya sheet tanpa proteksi')
      ;[['Add', Add], ['Update', Update], ['Delete', Delete]].forEach(function (aksi) {
        var r = ujiR(k).rangeProtection(deskripsi, aksi[1], { editors: [saya] })
        cek(1, r.requests.length, aksi[0])
        ujiRun(r)
        cek([1, 0], [proteksi(k.A).length, proteksi(k.B).length], aksi[0] + ' tidak mengubah jumlah proteksi')
      })
      ujiRun(ujiR(k).rangeProtection(deskripsi, Delete))
      cek([0, 0], [proteksi(k.A).length, proteksi(k.B).length], 'Delete tanpa editors')
    })

    ujiLewati(k, 'rangeProtection', 'menambah/menghapus editor orang lain', 'butuh email orang lain; Add/Update hanya diuji dengan email sendiri')
  })
}

/* ================= Bagian 8: yang butuh UI ================= */

function ujiBagian8(k) {
  ujiJalankan(k, 'bagian8', function (k) {
    ['moveFocus', 'selectedSheet', 'selectedItems', 'selectedItem'].forEach(function (metode) {
      ujiLewati(k, metode, 'seleksi user', 'butuh UI spreadsheet yang terbuka')
    })
    ujiLewati(k, 'selectSheet', 'preset Active', 'butuh UI spreadsheet yang terbuka')
  })
}

/* ================= Izin: grant() dan copyEditorFrom(), hanya pada file sementara buatan skrip ini ================= */

function ujiBagianIzin(k) {
  ujiJalankan(k, 'izin', function (k) {
    if (!ujiMulaiUtuh(k)) return
    var sementara = []
    var buat = function (nama) {
      var ss = SpreadsheetApp.create(nama)
      sementara.push(ss.getId())
      ss.setSpreadsheetLocale('en_US')
      ss.getSheets()[0].setName('Data')
      SpreadsheetApp.flush()
      return ss
    }
    var cap = Date.now()
    try {
      ujiKasus(k, 'grant', 'tanpa range: sumber dari formula IMPORTRANGE', { tanpaSiap: true, api: [20, 0] }, function (cek) {
        var isi = 'nilai-uji-' + cap
        var sumber = buat('UJI izin sumber grant ' + cap)
        sumber.getSheets()[0].getRange('A1').setValue(isi)
        var target = buat('UJI izin target grant ' + cap)
        target.getSheets()[0].getRange('A1').setFormula('=IMPORTRANGE("' + sumber.getId() + '","A1")')
        SpreadsheetApp.flush()
        ujiUjiGrant(k, cek, target.getId(), isi, function () {
          createRequest(target.getId(), null, { withLog: false }).grant().run()
        })
      })

      ujiKasus(k, 'grant', 'dengan range berisi ID sumber, target terpisah', { tanpaSiap: true, api: [20, 0] }, function (cek) {
        var isi = 'nilai-range-' + cap
        var sumber = buat('UJI izin sumber grant range ' + cap)
        sumber.getSheets()[0].getRange('A1').setValue(isi)
        var target = buat('UJI izin target grant range ' + cap)
        target.getSheets()[0].getRange('B1').setValue(sumber.getId())
        target.getSheets()[0].getRange('A1').setFormula('=IMPORTRANGE(B1,"A1")')
        SpreadsheetApp.flush()
        ujiUjiGrant(k, cek, target.getId(), isi, function () {
          createRequest(target.getId(), 'Data', { withLog: false }).grant('B1').run()
        })
      })

      if (!ujiEmailKedua()) {
        ujiLewati(k, 'copyEditorFrom', 'semua kasus', 'Script Property UJI_EMAIL_KEDUA kosong: isi dengan email akun kedua')
        return
      }

      var namaSumber = 'UJI izin sumber ' + cap
      var namaPenulis = 'UJI izin target ' + cap
      var namaPembaca = 'UJI izin target viewer ' + cap
      var penulis = '', pembaca = ''

      ujiKasus(k, 'copyEditorFrom', 'tanpa opsi: email jadi writer', { tanpaSiap: true, api: [4, 0] }, function (cek) {
        var sumber = buat(namaSumber)
        penulis = buat(namaPenulis).getId()
        pembaca = buat(namaPembaca).getId()
        Drive.Permissions.create({ type: 'user', role: 'writer', emailAddress: ujiEmailKedua() }, sumber.getId(), { sendNotificationEmail: false })
        ;[namaSumber, namaPenulis, namaPembaca].forEach(ujiTungguNama)
        createRequest(namaPenulis, null, { withLog: false }).copyEditorFrom(namaSumber)
        cek(['writer'], ujiTungguIzin(penulis, 'writer'))
      })

      ujiKasus(k, 'copyEditorFrom', 'asViewer true: email jadi reader', { tanpaSiap: true, api: [3, 0] }, function (cek) {
        createRequest(namaPembaca, null, { withLog: false }).copyEditorFrom(namaSumber, { asViewer: true })
        cek(['reader'], ujiTungguIzin(pembaca, 'reader'))
      })

      ujiKasus(k, 'copyEditorFrom', 'dipanggil dua kali: izin tidak dobel', { tanpaSiap: true, api: [3, 0] }, function (cek) {
        createRequest(namaPenulis, null, { withLog: false }).copyEditorFrom(namaSumber)
        Utilities.sleep(3000)
        cek(['writer'], ujiIzinEmail(penulis))
      })

      ujiKasus(k, 'copyEditorFrom', 'email yang sudah punya akses dilewati (role tidak berubah)', { tanpaSiap: true, api: [3, 0] }, function (cek) {
        createRequest(namaPenulis, null, { withLog: false }).copyEditorFrom(namaSumber, { asViewer: true })
        Utilities.sleep(5000)
        cek(['writer'], ujiIzinEmail(penulis))
      })
    } finally {
      sementara.forEach(function (id) {
        try {
          Drive.Files.update({ trashed: true }, id)
        } catch (e) {
          Logger.log('File sementara ' + id + ' gagal dibuang ke trash, buang manual: ' + ujiPesan(e))
        }
      })
    }
  })
}

function ujiCellA1(id) {
  var hasil = Sheets.Spreadsheets.Values.get(id, 'A1')
  return hasil.values ? String(hasil.values[0][0]) : ''
}

/* Catat keadaan sebelum grant, jalankan grant, lalu tunggu nilainya muncul (paling lama 45 detik). */
function ujiUjiGrant(k, cek, idTarget, isi, jalankan) {
  var sebelum = ''
  for (var i = 0; i < 5; i++) {
    Utilities.sleep(2000)
    sebelum = ujiCellA1(idTarget)
    if (sebelum && sebelum !== 'Loading...') break
  }
  if (sebelum === isi)
    ujiCatat(k, 'grant', 'keadaan sebelum grant', 'BATASAN', '#REF!', 'sudah terisi sebelum grant(), jadi hasil setelahnya tidak membuktikan apa pun')
  else
    cek('#REF!', sebelum, 'sebelum grant')
  jalankan()
  SpreadsheetApp.flush()
  var sesudah = ''
  for (var j = 0; j < 14 && sesudah !== isi; j++) {
    Utilities.sleep(3000)
    sesudah = ujiCellA1(idTarget)
  }
  cek(isi, sesudah, 'sesudah grant')
}

function ujiTungguNama(nama) {
  for (var i = 0; i < 20; i++) {
    var hasil = Drive.Files.list({
      q: "name = '" + nama + "' and trashed = false and mimeType = 'application/vnd.google-apps.spreadsheet'",
      fields: 'files(id)', includeItemsFromAllDrives: true, supportsAllDrives: true
    })
    if (hasil.files && hasil.files.length) return
    Utilities.sleep(3000)
  }
  throw Error('file ' + nama + ' belum muncul di pencarian Drive setelah 60 detik')
}

/* Role yang dimiliki email kedua di sebuah file. Email tidak pernah ditulis ke hasil. */
function ujiIzinEmail(id) {
  var daftar = Drive.Permissions.list(id, { fields: 'permissions(emailAddress,role)', supportsAllDrives: true }).permissions || []
  return daftar.filter(function (p) {
    return p.emailAddress && p.emailAddress.toLowerCase() === ujiEmailKedua().toLowerCase()
  }).map(function (p) { return p.role })
}

function ujiTungguIzin(id, role) {
  var hasil = []
  for (var i = 0; i < 8; i++) {
    hasil = ujiIzinEmail(id)
    if (hasil.indexOf(role) >= 0) break
    Utilities.sleep(2500)
  }
  return hasil
}
