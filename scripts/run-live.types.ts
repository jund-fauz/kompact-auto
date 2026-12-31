/** Satu baris sheet HASIL yang tidak lulus */
export type LiveNote = {
  status: 'GAGAL' | 'BATASAN' | 'DILEWATI'
  bagian: string
  metode: string
  kasus: string
  rincian: string
}

/** Balasan `ujiSemua()` di project uji */
export type LiveResult = {
  status: 'lanjut' | 'selesai'
  kode: string
  hitung: Partial<Record<LiveNote['status'] | 'LULUS', number>>
  catatan: LiveNote[]
}

/** Semua balasan web app pelari (tests/live/pelari/Kode.js) */
export type LiveReply = LiveResult
  | { status: 'sibuk' | 'kode-lama', kode: string }
  | { status: 'ditolak' }
  | { status: 'error', pesan: string }
