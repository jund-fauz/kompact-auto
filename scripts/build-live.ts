/**
 * Menyiapkan project uji Apps Script (bun run build:live, setelah bun run build)  →  dist.live/
 *
 * Isinya hasil build library (dist/) ditambah tes live (tests/live/*.js), jadi yang diuji kode yang sama dengan yang
 * dipush. dist/ sendiri tidak berubah: tes live tidak pernah ikut ke library produksi.
 * File privat `Z Internal *.js` tidak disalin, karena library tidak memakainya.
 *
 * `Uji Kode.js` menyimpan commit yang dibangun. CI mengirim commit yang sama saat memulai tes, jadi tes tidak pernah
 * berjalan terhadap kode lama.
 *
 * Build gagal kalau tes live menimpa nama milik library, atau memakai nama yang tidak ada: kesalahan seperti itu
 * baru muncul di tengah tes kalau tidak dicek di sini.
 */
import { copyFileSync, existsSync, mkdirSync, readdirSync, readFileSync, rmSync, writeFileSync } from 'node:fs'
import { join } from 'node:path'
import { ESLint } from 'eslint'

const libraryDir = 'dist',
  liveDir = 'tests/live',
  outDir = 'dist.live',
  // Global milik Apps Script yang dipakai tes live
  GAS_GLOBALS = ['CacheService', 'Drive', 'LockService', 'Logger', 'PropertiesService', 'Session', 'Sheets', 'SpreadsheetApp', 'Utilities']

if (!existsSync(join(libraryDir, 'appsscript.json')))
  throw Error(`${libraryDir}/ not found: run bun run build first`)

rmSync(outDir, { recursive: true, force: true })
mkdirSync(outDir)

/** Nama top-level di sebuah file, termasuk yang ada di rangkaian `var a = 1,\n\n  b = 2` */
const topLevelNames = (code: string) => [
  ...code.matchAll(/^(?:class|const|let|var|function|async function) +([\w$]+)/gm),
  ...code.matchAll(/^ {2}([\w$]+) = /gm)
].map(([, name]) => name!)

const libraryFiles = readdirSync(libraryDir).filter(file => !file.startsWith('Z Internal ')),
  liveFiles = readdirSync(liveDir).filter(file => file.endsWith('.js')),
  libraryNames = new Set(libraryFiles.filter(file => file.endsWith('.js')).flatMap(file => topLevelNames(readFileSync(join(libraryDir, file), 'utf8')))),
  liveNames = new Set(['UJI_KODE'])
for (const file of libraryFiles)
  copyFileSync(join(libraryDir, file), join(outDir, file))
for (const file of liveFiles) {
  if (libraryFiles.includes(file))
    throw Error(`${liveDir}/${file} has the same name as a library file`)
  for (const [, name] of readFileSync(join(liveDir, file), 'utf8').matchAll(/^(?:var|function) +([\w$]+)/gm)) {
    if (libraryNames.has(name!) || liveNames.has(name!))
      throw Error(`'${name}' in ${liveDir}/${file} is declared twice`)
    liveNames.add(name!)
  }
  copyFileSync(join(liveDir, file), join(outDir, file))
}
writeFileSync(join(outDir, 'Uji Kode.js'), `/* Dibuat oleh scripts/build-live.ts: commit yang sedang diuji. */\nvar UJI_KODE = ${JSON.stringify(process.env.GITHUB_SHA ?? 'lokal')}\n`)

const eslint = new ESLint({
    overrideConfigFile: true,
    overrideConfig: [{
      languageOptions: {
        // Batas sintaks parser Apps Script
        ecmaVersion: 2020,
        sourceType: 'script',
        globals: Object.fromEntries([...libraryNames, ...liveNames, ...GAS_GLOBALS].map(name => [name, 'readonly' as const]))
      },
      rules: { 'no-undef': 'error', 'no-dupe-keys': 'error' }
    }]
  }),
  problems = (await eslint.lintFiles(liveFiles.map(file => join(liveDir, file).replaceAll('\\', '/'))))
    .flatMap(({ filePath, messages }) => messages.map(({ line, message }) => `${filePath}:${line} ${message}`))
if (problems.length)
  throw Error(`Problems in ${liveDir}/:\n${problems.join('\n')}`)

console.log(`Built ${outDir}/ for the test project: ${libraryFiles.length} library files and ${liveFiles.length + 1} test files`)
