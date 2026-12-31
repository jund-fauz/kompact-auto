/*
 * Project runner: web app yang menjalankan tes live di project uji saat dipanggil GitHub Actions.
 * Dipasang sekali secara manual (langkahnya di README, bagian Development) dan tidak perlu di-deploy ulang:
 * library UJI memakai mode pengembangan, jadi yang jalan selalu kode terakhir yang di-push ke project uji.
 *
 * Script Property UJI_TOKEN: token rahasia yang sama dengan secret GitHub UJI_TOKEN. Tanpa token yang cocok,
 * permintaan ditolak.
 */

function doPost(e) {
  var token = PropertiesService.getScriptProperties().getProperty('UJI_TOKEN')
  try {
    var isi = JSON.parse(e.postData.contents)
    if (!token || isi.token !== token) return jawab({ status: 'ditolak' })
    if (!isi.jalan || !isi.kode) return jawab({ status: 'error', pesan: 'jalan dan kode wajib diisi' })
    return jawab(UJI.ujiSemua(isi.jalan, isi.kode))
  } catch (kesalahan) {
    return jawab({ status: 'error', pesan: UJI.ujiSamarkan(kesalahan && kesalahan.message ? kesalahan.message : kesalahan) })
  }
}

function jawab(isi) {
  return ContentService.createTextOutput(JSON.stringify(isi)).setMimeType(ContentService.MimeType.JSON)
}

/* Dijalankan sekali dari editor untuk memunculkan permintaan izin Google. */
function mintaIzin() {
  Logger.log('Project uji tersambung. Contoh: ' + UJI.ujiSamarkan('nama@contoh.com'))
}
