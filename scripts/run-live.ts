/**
 * Menjalankan tes live di project uji lewat web app pelari, dan menunggu hasilnya (bun run test:live).
 *
 * Satu panggilan menjalankan tes selama beberapa menit (satu eksekusi Apps Script dibatasi 6 menit), lalu dipanggil lagi
 * dengan `jalan` yang sama sampai selesai. Exit code 1 kalau ada kasus GAGAL, kalau tidak ada yang LULUS,
 * atau kalau tesnya tidak selesai. Kasus yang gagal ditulis di log dan `$GITHUB_STEP_SUMMARY`.
 *
 * Variabel lingkungan:
 * - UJI_URL: URL web app pelari (berakhiran /exec).
 * - UJI_TOKEN: token rahasia, sama dengan Script Property UJI_TOKEN di project pelari.
 * - GITHUB_SHA: commit yang sudah dipush ke project uji (default `lokal`, sama dengan default build:live).
 * - GITHUB_RUN_ID, GITHUB_RUN_ATTEMPT: penanda rangkaian tes (default: waktu sekarang).
 * - UJI_BATAS_MENIT: batas waktu menunggu seluruh tes (default `45`).
 * - UJI_JEDA_DETIK: jeda sebelum mencoba lagi setelah gangguan (default `30`).
 */
import { appendFileSync } from 'node:fs'
import type { LiveReply, LiveResult } from './run-live.types.ts'

const { UJI_URL, UJI_TOKEN, GITHUB_SHA = 'lokal', GITHUB_RUN_ID, GITHUB_RUN_ATTEMPT = '1', GITHUB_STEP_SUMMARY } = process.env,
  jalan = GITHUB_RUN_ID ? `${GITHUB_RUN_ID}-${GITHUB_RUN_ATTEMPT}` : `lokal-${Date.now()}`,
  deadline = Date.now() + Number(process.env.UJI_BATAS_MENIT ?? 45) * 60_000,
  retryDelay = Number(process.env.UJI_JEDA_DETIK ?? 30) * 1000,
  // Gangguan berturut-turut yang masih dimaklumi: koneksi putus, eksekusi sebelumnya masih jalan, kode baru belum terbaca
  MAX_TROUBLES = 15

/** Menulis ke ringkasan run GitHub Actions; di tempat lain tidak melakukan apa pun. */
function summarize(text: string) {
  if (GITHUB_STEP_SUMMARY)
    appendFileSync(GITHUB_STEP_SUMMARY, `${text}\n`)
}

function fail(message: string): never {
  console.log(`::error title=Tes live::${message}`)
  summarize(`## Tes live: GAGAL\n\n${message}`)
  process.exit(1)
}

/** Satu panggilan ke web app. Isi balasan yang bukan JSON tidak dicetak: halaman error Google bisa memuat data akun. */
async function call(): Promise<LiveReply | string> {
  try {
    // Lebih lama dari batas 6 menit Apps Script, supaya yang berhenti duluan eksekusinya
    const response = await fetch(UJI_URL!, {
        method: 'POST',
        headers: { 'Content-Type': 'application/json' },
        body: JSON.stringify({ token: UJI_TOKEN, jalan, kode: GITHUB_SHA }),
        redirect: 'follow',
        signal: AbortSignal.timeout(400_000)
      }),
      text = await response.text()
    try {
      return (JSON.parse as (text: string) => LiveReply)(text)
    } catch {
      return `balasan bukan JSON (HTTP ${response.status})`
    }
  } catch (error) {
    return `koneksi gagal (${error instanceof Error ? error.name : 'tidak diketahui'})`
  }
}

/** Memanggil web app sampai tesnya selesai. */
async function runAll(): Promise<LiveResult> {
  let troubles = 0, progress = 'belum ada kasus yang jalan'
  while (Date.now() < deadline) {
    const reply = await call()
    if (typeof reply !== 'string') {
      switch (reply.status) {
        case 'selesai':
          return reply
        case 'lanjut':
          troubles = 0
          progress = JSON.stringify(reply.hitung)
          console.log(`Lanjut: ${progress}`)
          continue
        case 'ditolak':
          fail('Web app pelari menolak token: samakan secret UJI_TOKEN dengan Script Property UJI_TOKEN di project pelari.')
      }
    }
    const trouble = typeof reply === 'string' ? reply : reply.status === 'error' ? `error: ${reply.pesan}` : reply.status
    console.log(`Dicoba lagi: ${trouble}`)
    if (++troubles >= MAX_TROUBLES)
      fail(`Tes berhenti setelah ${MAX_TROUBLES} gangguan berturut-turut. Yang terakhir: ${trouble}. Hasil sejauh ini: ${progress}.`)
    await Bun.sleep(retryDelay)
  }
  return fail(`Tes belum selesai sampai batas waktu. Hasil sejauh ini: ${progress}.`)
}

if (!UJI_URL || !UJI_TOKEN)
  fail('Secret UJI_URL atau UJI_TOKEN belum diisi. Langkah pemasangannya ada di README, bagian Development.')

const { hitung, catatan } = await runAll(),
  failed = catatan.filter(({ status }) => status === 'GAGAL'),
  isPassed = !failed.length && !!hitung.LULUS,
  cell = (text: string) => text.replace(/[\r\n]+/g, ' ').replaceAll('|', '\\|').replaceAll('<', '&lt;'),
  table = (notes: typeof catatan) => ['| Bagian | Metode | Kasus | Rincian |', '|---|---|---|---|',
    ...notes.map(({ bagian, metode, kasus, rincian }) => `| ${[bagian, metode, kasus, rincian].map(cell).join(' | ')} |`)].join('\n')

console.log(`Hasil: ${JSON.stringify(hitung)}`)
summarize(`## Tes live: ${isPassed ? 'LULUS' : 'GAGAL'}\n\n${Object.entries(hitung).map(([status, count]) => `${status}: ${count}`).join(', ')}`)
if (failed.length) {
  summarize(`\n### Kasus yang gagal\n\nKode ini sudah terpasang di project Apps Script tujuan.\n\n${table(failed)}`)
  for (const { bagian, metode, kasus, rincian } of failed)
    console.log(`::error title=${`${metode} (${bagian})`.replace(/[:,]/g, ' ')}::${`${kasus}: ${rincian}`.replaceAll('%', '%25').replace(/[\r\n]+/g, ' ')}`)
}
for (const [status, title] of [['BATASAN', 'Keterbatasan yang sudah diketahui'], ['DILEWATI', 'Dilewati']] as const) {
  const notes = catatan.filter(note => note.status === status)
  if (notes.length)
    summarize(`\n<details><summary>${title} (${notes.length})</summary>\n\n${table(notes)}\n\n</details>`)
}
if (!isPassed)
  process.exit(1)
