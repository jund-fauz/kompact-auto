/*
 * Kerangka tes live: menjalankan library di Apps Script dan spreadsheet ASLI.
 * Hanya untuk project uji, tidak ikut ke dist/. Cara memakainya ada di README, bagian Development.
 *
 * Pengaturan ada di Script Properties project uji, bukan di file ini:
 * - UJI_SPREADSHEET_ID: spreadsheet dummy. Kosong: dibuat sekali, lalu ID-nya disimpan di sini.
 * - UJI_EMAIL_KEDUA: email akun kedua untuk copyEditorFrom(), bukan pemilik script. Kosong: kasusnya dilewati.
 *
 * Titik masuknya ujiSemua(). Satu eksekusi Apps Script paling lama 6 menit, jadi ujiSemua() berhenti di antara dua
 * kasus dan menyimpan posisinya di UJI_LANJUT; panggilan berikutnya melanjutkan dari kasus setelahnya.
 */

/* Setelah selama ini tidak ada kasus baru yang dimulai. CI memakai yang pendek supaya koneksi HTTP-nya tidak terlalu lama. */
var UJI_BATAS_CI = 150000
var UJI_BATAS_MANUAL = 200000

/* ================= Titik masuk ================= */

/*
 * jalan: penanda satu rangkaian tes (CI memakai nomor run-nya); jalan yang sama melanjutkan atau membaca hasilnya lagi.
 * Kosong (dijalankan dari editor): melanjutkan yang belum selesai, atau mulai dari awal.
 * kode: commit yang harus sedang terpasang. Kalau berbeda, tidak ada kasus yang dijalankan.
 */
function ujiSemua(jalan, kode) {
  // Dari editor atau trigger, argumen pertama bisa berupa object event
  var penanda = typeof jalan === 'string' ? jalan : ''
  if (kode && kode !== UJI_KODE) return { status: 'kode-lama', kode: UJI_KODE }
  var kunci = LockService.getScriptLock()
  if (!kunci.tryLock(1000)) return { status: 'sibuk', kode: UJI_KODE }
  try {
    var k = ujiKonteks(penanda)
    if (!k.tamat) ujiSemuaBagian(k)
    return ujiRingkasan(k)
  } finally {
    kunci.releaseLock()
  }
}

function ujiSemuaBagian(k) {
  var daftar = [
    ujiBagian1, ujiBagian2, ujiBagian3, ujiBagian4, ujiBagian5, ujiBagian6, ujiBagian7, ujiBagian8,
    ujiBagian9, ujiBagian10, ujiBagian11, ujiBagian12, ujiBagian13, ujiBagianDrive, ujiBagianIzin
  ]
  for (var i = 0; i < daftar.length && !k.berhenti; i++) {
    try {
      daftar[i](k)
    } catch (e) {
      ujiCatat(k, '-', daftar[i].name + ' berhenti', 'GAGAL', 'bagian selesai', ujiPesan(e))
    }
  }
  k.tamat = !k.berhenti
  ujiSimpan(k)
}

/* ================= Kerangka ================= */

function ujiSpreadsheetId() {
  var properti = PropertiesService.getScriptProperties()
  var id = properti.getProperty('UJI_SPREADSHEET_ID')
  if (!id) {
    var baru = SpreadsheetApp.create('kompact-auto UJI')
    baru.setSpreadsheetLocale('en_US')
    id = baru.getId()
    properti.setProperty('UJI_SPREADSHEET_ID', id)
  }
  return id
}

function ujiEmailKedua() {
  return PropertiesService.getScriptProperties().getProperty('UJI_EMAIL_KEDUA') || ''
}

function ujiKonteks(penanda) {
  var lama = JSON.parse(PropertiesService.getScriptProperties().getProperty('UJI_LANJUT') || 'null')
  var lanjut = lama && (penanda ? lama.jalan === penanda : !lama.tamat) ? lama : null
  var awalan = lanjut ? lanjut.awalan : 'UJI_' + Date.now()
  var k = {
    id: ujiSpreadsheetId(), jalan: lanjut ? lanjut.jalan : penanda || 'manual-' + Date.now(),
    awalan: awalan, A: awalan + '_A', B: awalan + '_B', bagian: '',
    mulai: Date.now(), batas: penanda ? UJI_BATAS_CI : UJI_BATAS_MANUAL,
    bersih: false, terpakai: false, utuh: false, berhenti: false, tamat: !!(lanjut && lanjut.tamat),
    // nomor: kasus yang sedang dilewati loop; selesai: kasus terakhir yang sudah punya hasil; dikerjakan: di eksekusi ini
    nomor: 0, selesai: lanjut ? lanjut.selesai : 0, dikerjakan: 0,
    riwayat: lanjut ? lanjut.riwayat : []
  }
  if (!lanjut) {
    ujiSheetHasil(k).clear().appendRow(['waktu', 'bagian', 'metode', 'kasus', 'status', 'harapan', 'hasil'])
    SpreadsheetApp.flush()
    ujiHapusSheetUji(k, true)
    ujiSimpan(k)
  } else if (lanjut.berjalan) {
    // Eksekusi sebelumnya mati di tengah kasus ini: dicatat gagal lalu dilewati, supaya tidak terulang terus
    k.selesai++
    ujiCatat(k, '-', lanjut.berjalan, 'GAGAL', 'kasus selesai', 'eksekusi Apps Script terputus di tengah kasus ini')
    ujiSimpan(k)
  }
  return k
}

function ujiSimpan(k, berjalan) {
  PropertiesService.getScriptProperties().setProperty('UJI_LANJUT', JSON.stringify({
    jalan: k.jalan, awalan: k.awalan, selesai: k.selesai, riwayat: k.riwayat, tamat: k.tamat, berjalan: berjalan || ''
  }))
}

/* Apakah kasus berikutnya dijalankan di eksekusi ini: belum punya hasil, dan waktunya masih cukup. */
function ujiGiliran(k) {
  k.nomor++
  if (k.berhenti || k.nomor <= k.selesai) return false
  if (!k.utuh && Date.now() - k.mulai > k.batas) {
    k.berhenti = true
    return false
  }
  k.dikerjakan++
  return true
}

/* Untuk bagian yang kasusnya saling bergantung: seluruhnya dijalankan dalam satu eksekusi yang baru dimulai. */
function ujiMulaiUtuh(k) {
  if (k.dikerjakan) k.berhenti = true
  k.utuh = !k.berhenti
  return k.utuh
}

function ujiJalankan(k, bagian, isi) {
  // Bagian dijalankan langsung dari editor: mulai rangkaian baru yang hanya berisi bagian itu
  var sendiri = !k || !k.awalan
  if (sendiri) {
    k = ujiKonteks('manual-' + bagian + '-' + Date.now())
    k.batas = 280000
  }
  k.bagian = bagian
  k.bersih = false
  try {
    isi(k)
  } finally {
    if (k.terpakai) ujiBersihkan(k)
    if (sendiri) {
      k.tamat = true
      ujiSimpan(k)
      ujiRingkasan(k)
      if (k.berhenti) Logger.log('Waktu habis sebelum bagian ini selesai: pakai ujiSemua(), yang bisa melanjutkan.')
    }
  }
}

/* Dibaca dari sheet HASIL, jadi isinya mencakup semua eksekusi dalam rangkaian ini. */
function ujiRingkasan(k) {
  SpreadsheetApp.flush()
  var hasil = { status: k.tamat ? 'selesai' : 'lanjut', kode: UJI_KODE, hitung: {}, catatan: [] }
  ujiSheetHasil(k).getDataRange().getDisplayValues().slice(1).forEach(function (baris) {
    var status = baris[4]
    hasil.hitung[status] = (hasil.hitung[status] || 0) + 1
    if (status === 'LULUS') return
    hasil.catatan.push({
      status: status, bagian: baris[1], metode: baris[2], kasus: ujiSamarkan(baris[3]),
      rincian: ujiSamarkan('harapan: ' + baris[5] + ' | hasil: ' + baris[6])
    })
  })
  Logger.log('RINGKASAN: ' + JSON.stringify(hasil.hitung))
  hasil.catatan.forEach(function (c) {
    if (c.status === 'GAGAL') Logger.log('GAGAL ' + c.bagian + ' | ' + c.metode + ' | ' + c.kasus + ' | ' + c.rincian)
  })
  Logger.log(k.tamat ? 'SELESAI. Hasil lengkap ada di sheet HASIL.' : 'BELUM SELESAI: jalankan ujiSemua() sekali lagi untuk melanjutkan.')
  return hasil
}

/* Ringkasan dikirim ke log CI yang bisa dibaca siapa pun: email dan ID file disamarkan. */
function ujiSamarkan(teks) {
  return String(teks).replace(/[\w.+-]+@[\w-]+(\.[\w-]+)+/g, '<email>').replace(/[\w-]{25,}/g, function (kata) {
    return /^UJI_\d{13}/.test(kata) ? kata : '<id>'
  })
}

function ujiSheetHasil(k) {
  var ss = SpreadsheetApp.openById(k.id)
  return ss.getSheetByName('HASIL') || ss.insertSheet('HASIL')
}

function ujiCatat(k, metode, kasus, status, harapan, hasil) {
  Logger.log(status + ' ' + metode + ': ' + kasus)
  ujiSheetHasil(k).appendRow([new Date(), k.bagian, metode, kasus, status, ujiSel(harapan), ujiSel(hasil)])
  SpreadsheetApp.flush()
}

/* Kasus yang tidak bisa dijalankan di sini, dicatat supaya tetap terlihat. */
function ujiLewati(k, metode, kasus, alasan) {
  if (!ujiGiliran(k)) return
  ujiCatat(k, metode, kasus, 'DILEWATI', 'dijalankan', alasan)
  k.selesai = k.nomor
  ujiSimpan(k)
}

function ujiSel(nilai) {
  var teks = typeof nilai === 'string' ? nilai : JSON.stringify(ujiNormal(nilai))
  teks = String(teks)
  if (/^[=+\-]/.test(teks)) teks = "'" + teks
  return teks.slice(0, 800)
}

/* Object diurutkan key-nya supaya perbandingan tidak tergantung urutan. KObject dibaca lewat toJSON(). */
function ujiNormal(nilai) {
  if (nilai === undefined) return '(undefined)'
  if (nilai === null || typeof nilai !== 'object') return nilai
  if (Array.isArray(nilai)) return Array.from(nilai, ujiNormal)
  if (typeof nilai.toJSON === 'function') return ujiNormal(nilai.toJSON())
  var hasil = {}
  Object.keys(nilai).sort().forEach(function (key) {
    hasil[key] = ujiNormal(nilai[key])
  })
  return hasil
}

function ujiPesan(e) {
  return String(e && e.message ? e.message : e)
}

function ujiKenaKuota(pesan) {
  return /429|quota|rate.?limit|RESOURCE_EXHAUSTED|too many|kuota/i.test(pesan)
}

/* Menahan laju pemakaian Sheets API: paling banyak 45 baca dan 45 tulis dalam 60 detik. */
function ujiJeda(k, baca, tulis) {
  for (;;) {
    var kini = Date.now()
    k.riwayat = k.riwayat.filter(function (r) {
      return kini - r.waktu < 61000
    })
    var totalBaca = k.riwayat.reduce(function (n, r) { return n + r.baca }, 0)
    var totalTulis = k.riwayat.reduce(function (n, r) { return n + r.tulis }, 0)
    if (!k.riwayat.length || (totalBaca + baca <= 45 && totalTulis + tulis <= 45)) break
    Utilities.sleep(Math.max(1000, 61000 - (kini - k.riwayat[0].waktu)))
  }
  k.riwayat.push({ waktu: Date.now(), baca: baca, tulis: tulis })
}

/*
 * Satu kasus. opsi.baca: hanya membaca, jadi sheet uji boleh dipakai ulang. opsi.batasan: keterbatasan yang
 * sudah diketahui, hasil yang tidak sesuai dicatat BATASAN. opsi.api: perkiraan [baca, tulis] Sheets API.
 * isi(cek) memanggil cek(harapan, hasil, keterangan) sebanyak yang perlu.
 */
function ujiKasus(k, metode, nama, opsi, isi) {
  if (!ujiGiliran(k)) return
  ujiSimpan(k, metode + ': ' + nama)
  var harapanSemua = [], hasilSemua = [], beda = [], jumlah = 0
  var cek = function (harapan, hasil, keterangan) {
    jumlah++
    var h = JSON.stringify(ujiNormal(harapan)), a = JSON.stringify(ujiNormal(hasil))
    harapanSemua.push(h)
    hasilSemua.push(a)
    if (h !== a) beda.push((keterangan ? keterangan + ': ' : '') + 'harapan ' + h + ' hasil ' + a)
  }
  try {
    var api = opsi.api || [5, 3]
    ujiJeda(k, api[0], api[1])
    if (!opsi.tanpaSiap && !(opsi.baca && k.bersih)) ujiSiapkan(k)
    k.bersih = !!opsi.baca
    isi(cek)
    if (!jumlah) throw Error('kasus tidak memeriksa apa pun')
    var status = beda.length ? (opsi.batasan ? 'BATASAN' : 'GAGAL') : 'LULUS'
    ujiCatat(k, metode, nama, status, beda.length ? beda.join(' ; ') : harapanSemua.join(' ; '), beda.length ? 'lihat kolom harapan' : hasilSemua.join(' ; '))
  } catch (e) {
    k.bersih = false
    var pesan = ujiPesan(e)
    var kuota = ujiKenaKuota(pesan)
    ujiCatat(k, metode, nama, opsi.batasan && !kuota ? 'BATASAN' : 'GAGAL', 'tidak error', (kuota ? 'KUOTA 429: ' : 'ERROR: ') + pesan + (beda.length ? ' ; ' + beda.join(' ; ') : ''))
    if (kuota) Utilities.sleep(30000)
  }
  k.selesai = k.nomor
  ujiSimpan(k)
}

/* run() menelan error batchUpdate (hasilnya null), jadi jumlah balasan dicek supaya kegagalan tidak lolos diam-diam. */
function ujiRun(r) {
  var antre = r.requests.length
  var sebelum = r.responses.length
  var parameter = Array.prototype.slice.call(arguments, 1)
  var balasan = r.run.apply(r, parameter)
  SpreadsheetApp.flush()
  if (balasan.length - sebelum < antre)
    throw Error('run(): batchUpdate gagal diam-diam, balasan ' + (balasan.length - sebelum) + ' dari ' + antre + ' request (lihat log Retry)')
  return balasan
}

function ujiHarusError(cek, pola, fungsi, keterangan) {
  var pesan = null
  try {
    fungsi()
  } catch (e) {
    pesan = ujiPesan(e)
  }
  if (pesan !== null && ujiKenaKuota(pesan)) throw Error(pesan)
  cek(true, pesan !== null && pola.test(pesan), (keterangan || 'harus error') + ' (pesan: ' + pesan + ')')
}

/* ================= Data dan pembaca independen ================= */

function ujiData(huruf) {
  if (huruf === 'A') return [
    ['Nama', 'Umur', 'Kota', 'Nilai', 'Total', 'Nilai', 'Rumus', 'Urut'],
    ['Ani', 20, 'Bogor', 1, 10, 100, '=B2*2', 1],
    ['Budi', 30, 'Depok', 2, 20, 200, '=B3*2', 2],
    ['Caca', 40, 'Bogor', 3, 30, 300, '=B4*2', ''],
    ['Dodi', 50, 'Bandung', 4, 40, 400, '=B5*2', '']
  ]
  return [
    ['Kota', 'Nama', 'Nilai', 'Umur', 'Nilai', 'Total', 'Rumus', 'Urut'],
    ['Bandung', 'Eka', 5, 21, 500, 50, '=D2*2', 1],
    ['Bogor', 'Fani', 6, 31, 600, 60, '=D3*2', 2],
    ['Medan', 'Gita', 7, 41, 700, 70, '=D4*2', ''],
    ['Bogor', 'Hadi', 8, 51, 800, 80, '=D5*2', '']
  ]
}

/* semua: termasuk sisa rangkaian lama yang terputus, bukan hanya sheet milik rangkaian ini. */
function ujiHapusSheetUji(k, semua) {
  var milikUji = function (nama) {
    return semua ? /UJI_\d{13}/.test(nama) : nama.indexOf(k.awalan) >= 0
  }
  var ss = SpreadsheetApp.openById(k.id)
  SpreadsheetApp.flush()
  ss.getNamedRanges().forEach(function (n) {
    if (milikUji(n.getName())) n.remove()
  })
  var daftar = Sheets.Spreadsheets.get(k.id, { fields: 'sheets.properties(sheetId,title)' }).sheets
  var requests = daftar.filter(function (s) {
    return milikUji(s.properties.title)
  }).map(function (s) {
    return { deleteSheet: { sheetId: s.properties.sheetId || 0 } }
  })
  if (requests.length) Sheets.Spreadsheets.batchUpdate({ requests: requests }, k.id)
}

function ujiSiapkan(k) {
  k.terpakai = true
  ujiJeda(k, 1, 2)
  ujiHapusSheetUji(k)
  var requests = [[k.A, 30, 10], [k.B, 35, 12]].map(function (s) {
    return { addSheet: { properties: { title: s[0], gridProperties: { rowCount: s[1], columnCount: s[2] } } } }
  })
  Sheets.Spreadsheets.batchUpdate({ requests: requests }, k.id)
  SpreadsheetApp.flush()
  var ss = SpreadsheetApp.openById(k.id)
  ss.getSheetByName(k.A).getRange('A1:H5').setValues(ujiData('A'))
  ss.getSheetByName(k.B).getRange('A1:H5').setValues(ujiData('B'))
  SpreadsheetApp.flush()
  resetCache()
}

function ujiBersihkan(k) {
  try {
    ujiJeda(k, 1, 1)
    ujiHapusSheetUji(k)
  } catch (e) {
    Logger.log('Sheet uji berawalan ' + k.awalan + ' gagal dihapus, hapus manual: ' + ujiPesan(e))
  }
  resetCache()
}

function ujiS(k, nama) {
  SpreadsheetApp.flush()
  var sheet = SpreadsheetApp.openById(k.id).getSheetByName(nama)
  if (!sheet) throw Error('sheet ' + nama + ' tidak ada')
  return sheet
}

function ujiNilai(k, nama, a1) {
  return ujiS(k, nama).getRange(a1).getValues()
}

function ujiTampil(k, nama, a1) {
  return ujiS(k, nama).getRange(a1).getDisplayValues()
}

function ujiDatar(k, nama, a1) {
  return ujiNilai(k, nama, a1).reduce(function (a, b) { return a.concat(b) }, [])
}

function ujiDatarTampil(k, nama, a1) {
  return ujiTampil(k, nama, a1).reduce(function (a, b) { return a.concat(b) }, [])
}

/* Untuk sheet yang dibuat atau diganti namanya oleh library: dibaca langsung dari Sheets API. */
function ujiApiBlok(k, nama, a1) {
  SpreadsheetApp.flush()
  return Sheets.Spreadsheets.Values.get(k.id, "'" + nama + "'!" + a1, { valueRenderOption: 'UNFORMATTED_VALUE' }).values || []
}

function ujiApiSel(k, nama, a1) {
  var blok = ujiApiBlok(k, nama, a1)
  return blok.length && blok[0].length ? blok[0][0] : ''
}

function ujiApiSheetId(k, nama) {
  var p = ujiDaftarSheet(k).filter(function (s) { return s.title === nama })[0]
  if (!p) throw Error('sheet ' + nama + ' tidak ada')
  return p.sheetId || 0
}

/* Semua sheet (urut posisi) langsung dari Sheets API. */
function ujiDaftarSheet(k) {
  SpreadsheetApp.flush()
  return Sheets.Spreadsheets.get(k.id, { fields: 'sheets.properties(sheetId,title,index,hidden)' }).sheets
    .map(function (s) { return s.properties })
    .sort(function (a, b) { return (a.index || 0) - (b.index || 0) })
}

function ujiJudul(k) {
  return ujiDaftarSheet(k).map(function (p) { return p.title })
}

function ujiJudulUji(k) {
  return ujiJudul(k).filter(function (t) { return t.indexOf(k.awalan) >= 0 }).sort()
}

/* Satu sheet lengkap dengan metadatanya, langsung dari Sheets API. */
function ujiMeta(k, nama, isi) {
  SpreadsheetApp.flush()
  var sheets = Sheets.Spreadsheets.get(k.id, { fields: 'sheets(properties(title,sheetId),' + isi + ')' }).sheets
  return sheets.filter(function (s) { return s.properties.title === nama })[0]
}

function ujiSheetId(k, nama) {
  return ujiS(k, nama).getSheetId()
}

/* Request builder untuk sheet uji; default dua sheet A dan B. */
function ujiR(k, sheet, opsi) {
  var semuaOpsi = { withLog: false }
  Object.keys(opsi || {}).forEach(function (key) { semuaOpsi[key] = opsi[key] })
  return createRequest(k.id, sheet || [k.A, k.B], semuaOpsi)
}

function ujiPilihan(r) {
  return Array.from(r.sheet, String)
}

