/**
 * Membangun kompact-auto jadi satu folder berisi file Apps Script
 * (`JS-Array.js`, `DS-Range.js`, `Z Type.js`, ...): bun run build  →  dist/
 *
 * 1. j-kompact berasal dari JSR: TypeScript mentah versi yang terpasang (src/ dan scripts/) diunduh
 *    dari jsr.io ke .j-kompact/<version>/ (checksum dicek, disimpan sebagai cache). src/ miliknya dan file `.ts`
 *    di src/ sini dibangun dengan `buildGas()` miliknya
 *    (ts-to-jsdoc, JSDoc gaya Apps Script, ES2020, ESLint).
 * 2. Setiap file j-kompact masuk ke file library yang memuat function-nya (`FILE_OF`);
 *    file kompact-auto dengan nama sama ditaruh di belakangnya (mis. `JS-String.js`, `Z Type.js`).
 * 3. Nama yang dideklarasikan keduanya:
 *    - class (`KString`): punya j-kompact diganti nama (`JKompactKString`), punya kompact-auto meng-extend-nya;
 *    - function (`initString`): punya j-kompact dibuang, jadi seluruh library memakai punya kompact-auto.
 *    File di subfolder src/ dapat prefix dari nama foldernya (`PREFIX_OF`): `Spreadsheet/Range.ts` -> `DS-Range.js`.
 *    File `types/<name>.ts` di src/ (hanya deklarasi type) masuk ke `<name>.js`, di depan kodenya.
 * 4. File `.js` di src/ yang belum dikonversi disalin apa adanya, begitu juga
 *    `appsscript.json` dan, kalau ada di lokal, file privat `Z Internal *.js` (tidak ada di git).
 * 5. Build gagal kalau `class`, `const`, `let`, atau `function` top-level dideklarasikan dua kali,
 *    karena Apps Script menolaknya atau menimpanya diam-diam.
 * 6. Type JSDoc dari `@jund-fauz/google-apps-script-types` (`SheetsV4.Color`) dikembalikan ke nama global
 *    `@types/google-apps-script` (`GoogleAppsScript.Sheets.Schema.Color`): file hasil build tidak meng-import apa pun.
 * 7. Semua `var` di file yang terdaftar di `CHAINED_VARS` jadi satu rangkaian `var` (`var a = 1,\n\n  b = 2`),
 *    setelah statement lain di file itu.
 */
import { copyFileSync, existsSync, mkdirSync, readdirSync, readFileSync, rmSync, writeFileSync } from 'node:fs'
import { createHash } from 'node:crypto'
import { basename, dirname, join, resolve } from 'node:path'
import { pathToFileURL } from 'node:url'

const jKompactVersion: string = (JSON.parse as (text: string) => { version: string })(readFileSync('node_modules/@jund-fauz/j-kompact/package.json', 'utf8')).version,
  jKompactDir = await downloadJKompact(jKompactVersion),
  { buildGas } = await import(pathToFileURL(resolve(jKompactDir, 'scripts/build-gas.ts')).href) as {
    buildGas(options: { srcDir: string, outDir: string, header: string, skippedFiles?: string[], keepConst?: string[] }): Promise<string[]>
  },
  outDir = 'dist',
  partsDir = 'dist.parts',
  // File j-kompact -> file library
  FILE_OF: Record<string, string> = {
    'Array.js': 'JS-Array.js',
    'Boolean.js': 'JS-Boolean.js',
    'Collection.js': 'JS-Array.js',
    'Comparison.js': 'JS-Comparison.js',
    'Date.js': 'JS-Date.js',
    'Utilites.js': 'JS-Date.js',
    'Dynamic.js': 'GAS-Functionality.js',
    'Error.js': 'JS-Error.js',
    'Iteration.js': 'JS-Iteration.js',
    'Language.js': 'JS-Language.js',
    'LanguageBase.js': 'JS-Language.js',
    'Logic.js': 'JS-Logic.js',
    'Manipulation.js': 'JS-Manipulation.js',
    'Math.js': 'JS-Math.js',
    'Number.js': 'JS-Number.js',
    'Object.js': 'JS-Object.js',
    'String.js': 'JS-String.js',
    'Type.js': 'Z Type.js'
  },
  // Folder di src/ -> prefix nama file library. File langsung di src/ tidak dapat prefix.
  PREFIX_OF: Record<string, string> = {
    AppScript: 'GAS-',
    Drive: 'F-',
    // Tanpa prefix: nama filenya dipakai apa adanya (`Cache.ts`, `JS-String.ts`, `Z Type.ts`)
    Etc: '',
    Spreadsheet: 'DS-',
    Test: 'T-'
  },
  // Folder di src/ yang semua filenya digabung jadi satu file library bernama folder itu, sesuai urutan di sini
  // (class induk sebelum class yang meng-extend-nya): `Spreadsheet/API/Get Fields/*.ts` -> `DS-Get Fields.js`
  MERGED_FOLDERS: Record<string, string[]> = {
    'Spreadsheet/API/Get Fields': ['BasePayload', 'Payload', 'Functions'],
    'Spreadsheet/API/Request Builder': ['RequestBase', 'RequestRead', 'RequestWrite', 'Functions']
  },
  // Di-export oleh file kompact-auto, tapi tidak terlihat oleh project yang memakai library
  KEEP_CONST = ['CacheType'],
  // Namespace @jund-fauz/google-apps-script-types -> namespace global, untuk JSDoc file hasil build
  GLOBAL_NAMESPACES: Record<string, string> = {
    DriveV3: 'GoogleAppsScript.Drive_v3.Drive.V3.Schema',
    SheetsV4: 'GoogleAppsScript.Sheets.Schema'
  },
  // File hasil build yang semua `var` top-level-nya ditulis sebagai satu rangkaian `var`
  CHAINED_VARS = ['Z Type.js'],
  header = `// Dibangun dari kompact-auto (src/) dan j-kompact v${jKompactVersion}: edit sumbernya, bukan file ini.`

/**
 * Mengunduh TypeScript mentah (src/ dan scripts/) sebuah versi j-kompact dari JSR ke .j-kompact/<version>/.
 * Setiap file dicek dengan sha256 di manifest JSR, dan import `npm:name@range` dari JSR dikembalikan jadi `name`.
 * File yang sudah ada (dan tidak berubah) dipertahankan.
 * Ditaruh di dalam repo ini supaya import di script build-nya (eslint, ...) ditemukan di node_modules sini.
 *
 * @return Folder versi itu
 */
async function downloadJKompact(version: string): Promise<string> {
  const base = `https://jsr.io/@jund-fauz/j-kompact/${version}`,
    dir = join('.j-kompact', version),
    response = await fetch(`${base}_meta.json`)
  if (!response.ok)
    throw Error(`j-kompact ${version} not found on JSR (${response.status})`)
  const { manifest } = await response.json() as { manifest: Record<string, { checksum: string }> },
    sha256 = (data: Uint8Array) => `sha256-${createHash('sha256').update(data).digest('hex')}`,
    files = Object.entries(manifest).filter(([path]) => /^\/(src|scripts)\//.test(path))
  if (!files.some(([path]) => path === '/scripts/build-gas.ts'))
    throw Error(`j-kompact ${version} on JSR has no scripts/build-gas.ts (needs j-kompact 0.4.0 or later)`)
  // JSR menyajikan import paket npm sebagai `npm:name@range`, yang tidak dibaca Bun: dikembalikan jadi `name`.
  // `/* @ts-types=... */` yang ditulisnya di depan sebagian import ikut dibuang: `buildGas()` hanya menghapus import di awal baris.
  // Checksum setiap file yang ditulis disimpan di .checksums.json, untuk tahu file mana yang sudah ada.
  const unNpm = (code: string) => code.replace(/^\/\* @ts-types=.*? \*\/ (?=import )/gm, '').replace(/(['"])npm:((?:@[\w.-]+\/)?[\w.-]+)@[^'"/]+(\/[^'"]*)?\1/g, '$1$2$3$1'),
    checksumsFile = join(dir, '.checksums.json'),
    written: Record<string, string> = existsSync(checksumsFile) ? (JSON.parse as (text: string) => Record<string, string>)(readFileSync(checksumsFile, 'utf8')) : {}
  let downloaded = 0
  for (const [path, { checksum }] of files) {
    const file = join(dir, path)
    if (existsSync(file) && written[path] === sha256(readFileSync(file)))
      continue
    const fileResponse = await fetch(base + path)
    if (!fileResponse.ok)
      throw Error(`Cannot download ${base + path} (${fileResponse.status})`)
    const data = new Uint8Array(await fileResponse.arrayBuffer())
    if (sha256(data) !== checksum)
      throw Error(`Checksum mismatch for ${base + path}`)
    const code = new TextEncoder().encode(unNpm(new TextDecoder().decode(data)))
    mkdirSync(dirname(file), { recursive: true })
    writeFileSync(file, code)
    written[path] = sha256(code)
    downloaded++
  }
  writeFileSync(checksumsFile, JSON.stringify(written, null, 2))
  if (downloaded)
    console.log(`Downloaded ${downloaded} file(s) of j-kompact ${version} from JSR into ${dir}/`)
  return dir
}

/**
 * Deklarasi top-level di sebuah file hasil build.
 */
function declarations(code: string): Array<{ kind: string, name: string }> {
  return [...code.matchAll(/^(class|const|let|var|function|async function) +([\w$]+)/gm)]
    .map(([, kind, name]) => ({ kind: kind!.replace('async ', ''), name: name! }))
}

/**
 * Menulis semua statement `var` top-level di sebuah file hasil build jadi satu rangkaian `var`, setelah statement lain:
 * `var a = 1\n\nvar b = 2` -> `var a = 1,\n\n  b = 2`. Komentar di atas sebuah `var` ikut dipindah, dan
 * baris kosong di antara `var` dipertahankan.
 */
function chainVars(code: string): string {
  const lines = code.split('\n'),
    // Header file (komentar baris pertama) tetap paling atas
    header = lines[0]!.startsWith('//') ? lines.shift()! : null,
    isComment = (line: string) => /^(\/\/|\/\*| \*)/.test(line),
    // Baris lanjutan statement di atasnya: menjorok, atau menutup kurung
    isContinuation = (line: string) => /^(\s|[}\])])/.test(line) && !/^ \*/.test(line),
    statements: Array<{ comments: string[], blankLine: boolean, lines: string[] }> = []
  let comments: string[] = [], blankLine = false
  for (let i = 0; i < lines.length; i++) {
    const line = lines[i]!
    if (!line.trim()) {
      if (!comments.length)
        blankLine = true
      continue
    }
    if (isComment(line)) {
      comments.push(line)
      continue
    }
    const statement = { comments, blankLine, lines: [line] }
    while (i + 1 < lines.length) {
      let next = i + 1
      while (next < lines.length && !lines[next]!.trim())
        next++
      if (next >= lines.length || !isContinuation(lines[next]!))
        break
      statement.lines.push(...lines.slice(i + 1, next + 1))
      i = next
    }
    statements.push(statement)
    comments = []
    blankLine = false
  }
  const isVar = (statement: { lines: string[] }) => statement.lines[0]!.startsWith('var '),
    vars = statements.filter(isVar)
  if (vars.length < 2)
    return code
  const others = statements.filter(statement => !isVar(statement))
    .map(({ comments, lines }) => [...comments, ...lines].join('\n')),
    chain = vars.map(({ comments, blankLine, lines }, index) => {
      if (index === 0)
        return [...comments, ...lines].join('\n')
      const indented = [...comments, lines[0]!.replace(/^var /, ''), ...lines.slice(1)]
        .map(line => line ? `  ${line}` : line)
      return `,\n${blankLine ? '\n' : ''}${indented.join('\n')}`
    }).join('')
  return `${header === null ? '' : `${header}\n`}${[...others, chain].join('\n\n')}\n`
}

/**
 * Menghapus sebuah function top-level (dan JSDoc tepat di atasnya) dari file hasil build.
 */
function dropFunction(code: string, name: string): string {
  const lines = code.split('\n'),
    start = lines.findIndex(line => new RegExp(`^(async )?function ${name}\\(`).test(line))
  if (start < 0)
    return code
  let end = start
  while (lines[end] !== '}')
    end++
  let from = start
  if (lines[from - 1]?.trim() === '*/')
    while (!lines[from - 1]!.startsWith('/**'))
      from--
  if (from !== start)
    from--
  lines.splice(from, end - from + 1)
  return lines.join('\n').replace(/\n{3,}/g, '\n\n')
}

/**
 * Mengganti nama yang di-import dengan alias (`import { KString as BaseKString }`) dengan nama di hasil build.
 */
function importAliases(source: string, renamed: Record<string, string>): Record<string, string> {
  const aliases: Record<string, string> = {}
  for (const [, names] of source.matchAll(/import\s*\{([^}]*)\}\s*from\s*'@jund-fauz\/j-kompact'/g))
    for (const [, original, alias] of names!.matchAll(/(?:type\s+)?([\w$]+)\s+as\s+([\w$]+)/g))
      aliases[alias!] = renamed[original!] ?? original!
  return aliases
}

/**
 * Mendaftar file `.ts` dan `.js` di src/ beserta nama file library-nya: `Spreadsheet/Range.ts` -> `Range.ts`.
 * Prefix-nya ditentukan folder paling atas (`PREFIX_OF`); folder di dalamnya tidak memengaruhi nama.
 *
 * @return Path file di src/ (`source`) dan nama berprefix-nya (`name`)
 * @throws Kalau foldernya belum ada di `PREFIX_OF`, nama filenya masih memakai prefix folder itu, atau nama hasilnya kembar
 */
function listSources(): Array<{ source: string, name: string }> {
  const sources = new Map<string, string>()
  for (const path of readdirSync('src', { recursive: true, encoding: 'utf8' })) {
    if (!/\.[jt]s$/.test(path))
      continue
    const source = path.replaceAll('\\', '/'),
      folder = source.includes('/') ? source.split('/')[0]! : null,
      prefix = folder === null ? '' : PREFIX_OF[folder]
    if (prefix === undefined)
      throw Error(`No prefix for the folder src/${folder} (add it to PREFIX_OF)`)
    if (prefix && basename(source).startsWith(prefix))
      throw Error(`src/${source} already gets the prefix '${prefix}' from its folder: remove it from the file name`)
    // Subfolder `types/` dianggap bagian dari folder di atasnya. `buildGas()` mengenali file type dari akhiran `.types.ts`
    const isType = /\/types\/[^/]+\.ts$/.test(source),
      parent = dirname(source).replace(/\/types$/, ''),
      file = isType ? basename(source).replace(/(\.types)?\.ts$/, '.types.ts') : basename(source),
      parts = MERGED_FOLDERS[parent]
    if (parts && !isType && !parts.includes(basename(source).replace(/\.[jt]s$/, '')))
      throw Error(`src/${source} is not listed in MERGED_FOLDERS['${parent}']`)
    // File yang digabung memakai nama foldernya juga, jadi `RequestBase.ts` boleh ada di beberapa folder
    const name = prefix + (parts ? `${basename(parent)}~` : '') + file
    if (sources.has(name))
      throw Error(`src/${source} and src/${sources.get(name)} both become ${name}`)
    sources.set(name, source)
  }
  return [...sources].map(([name, source]) => ({ source, name }))
}

const sources = listSources(),
  // Salinan src/ dengan nama berprefix: `buildGas()` membuang nama folder, jadi prefix dipasang sebelumnya
  stagedDir = join(partsDir, 'src')

rmSync(outDir, { recursive: true, force: true })
rmSync(partsDir, { recursive: true, force: true })
mkdirSync(stagedDir, { recursive: true })
for (const { source, name } of sources)
  if (name.endsWith('.ts'))
    copyFileSync(join('src', source), join(stagedDir, name))
// `buildGas()` butuh file kode untuk setiap `.types.ts`: di folder yang digabung namanya bebas, jadi dibuatkan file kosong
const typesOnly = sources.map(({ name }) => name)
  .filter(name => name.includes('~') && name.endsWith('.types.ts') && !sources.some(other => other.name === name.replace('.types.ts', '.ts')))
  .map(name => name.replace('.types.ts', '.ts'))
for (const name of typesOnly)
  writeFileSync(join(stagedDir, name), 'export {}\n')

// 1. Bangun kedua sumber
const jKompactFiles: string[] = await buildGas({ srcDir: join(jKompactDir, 'src'), outDir: join(partsDir, 'j-kompact'), header: '' }),
  ownFiles: string[] = await buildGas({ srcDir: stagedDir, outDir: join(partsDir, 'kompact-auto'), header: '', keepConst: KEEP_CONST })
const read = (part: string, file: string) => readFileSync(join(partsDir, part, file), 'utf8').replace(/^\n/, '')

const unmapped = jKompactFiles.filter(file => !FILE_OF[file])
if (unmapped.length)
  throw Error(`No library file for the j-kompact file(s): ${unmapped.join(', ')} (add them to FILE_OF)`)

// 3. Nama yang dideklarasikan keduanya
const jKompactNames = new Map(jKompactFiles.flatMap(file => declarations(read('j-kompact', file)).map(({ kind, name }) => [name, kind] as const))),
  ownNames = new Map(ownFiles.flatMap(file => declarations(read('kompact-auto', file)).map(({ kind, name }) => [name, kind] as const))),
  renamed: Record<string, string> = {},
  dropped: string[] = []
for (const [name, kind] of ownNames) {
  if (!jKompactNames.has(name))
    continue
  if (kind === 'class' && jKompactNames.get(name) === 'class')
    renamed[name] = `JKompact${name}`
  else if (kind === 'function' && jKompactNames.get(name) === 'function')
    dropped.push(name)
  else
    throw Error(`'${name}' is declared by j-kompact (${jKompactNames.get(name)}) and kompact-auto (${kind})`)
}

// 2. Satu file untuk setiap file library
const files = new Map<string, string[]>()
const add = (file: string, code: string) => files.set(file, [...(files.get(file) ?? []), code])
for (const file of jKompactFiles) {
  let code = read('j-kompact', file)
  for (const [name, newName] of Object.entries(renamed))
    code = code.replace(new RegExp(`\\b${name}\\b`, 'g'), newName)
  for (const name of dropped)
    code = dropFunction(code, name)
  add(FILE_OF[file]!, code)
}
// File `<name>.types.ts` (hanya deklarasi type) masuk ke `<name>.js`, di depan kodenya
const isTypes = (file: string) => file.endsWith('.types.js')
for (const file of [...ownFiles.filter(isTypes), ...ownFiles.filter(file => !isTypes(file))]) {
  let code = read('kompact-auto', file)
  const aliases = importAliases(readFileSync(join(stagedDir, file.replace(/\.js$/, '.ts')), 'utf8'), renamed)
  for (const [alias, name] of Object.entries(aliases))
    code = code.replace(new RegExp(`\\b${alias}\\b`, 'g'), name)
  add(file.replace(/\.types\.js$/, '.js'), code)
}

// File dari satu folder `MERGED_FOLDERS` digabung, sesuai urutannya
for (const [folder, parts] of Object.entries(MERGED_FOLDERS)) {
  const target = PREFIX_OF[folder.split('/')[0]!] + basename(folder),
    types = typesOnly.filter(name => name.startsWith(`${target}~`)).map(name => name.slice(target.length + 1, -3)),
    codes = [...types, ...parts].flatMap(part => {
      const file = `${target}~${part}.js`,
        code = files.get(file)
      if (!code)
        throw Error(`src/${folder}/${part}.ts in MERGED_FOLDERS does not exist`)
      files.delete(file)
      return code
    })
  if (files.has(`${target}.js`))
    throw Error(`src/${folder}/ has the same name as a built file (${target}.js)`)
  files.set(`${target}.js`, codes)
}

mkdirSync(outDir, { recursive: true })
for (const [file, parts] of files) {
  let code = `${header}\n${parts.join('\n')}`
  for (const [name, globalName] of Object.entries(GLOBAL_NAMESPACES))
    code = code.replace(new RegExp(`\\b${name}\\.(?=[A-Z])`, 'g'), `${globalName}.`)
  writeFileSync(join(outDir, file), code)
}

// 4. File yang disalin apa adanya
const copied = sources.filter(({ name }) => name.endsWith('.js'))
for (const { source, name } of copied) {
  if (files.has(name))
    throw Error(`src/${source} has the same name as a built file (${name})`)
  copyFileSync(join('src', source), join(outDir, name))
}
copyFileSync('appsscript.json', join(outDir, 'appsscript.json'))
// big.js (global `Big`), dipakai `sum({ needPrecision: true })` dari j-kompact
copyFileSync('node_modules/big.js/big.js', join(outDir, '0_Big.js'))
const internal = readdirSync('.').filter(file => /^Z Internal .*\.js$/.test(file))
for (const file of internal)
  copyFileSync(file, join(outDir, file))

// 5. Tidak ada nama yang dideklarasikan dua kali
const seen = new Map<string, string>()
for (const file of readdirSync(outDir).filter(file => file.endsWith('.js')).sort())
  for (const { kind, name } of declarations(readFileSync(join(outDir, file), 'utf8'))) {
    if (seen.has(name) && (kind !== 'var' || !seen.get(name)!.startsWith('var ')))
      throw Error(`'${name}' is declared twice: ${seen.get(name)} and ${kind} in ${file}`)
    seen.set(name, `${kind} in ${file}`)
  }

// File hasil build tidak memuat sintaks module, yang ditolak Apps Script
for (const file of files.keys()) {
  const leftover = readFileSync(join(outDir, file), 'utf8').replace(/\/\*[\s\S]*?\*\//g, '').match(/^\s*(import|export)\b.*$/m)
  if (leftover)
    throw Error(`Module syntax left in ${file}: ${leftover[0].trim()}`)
}

// 7. Rangkaian var
for (const file of CHAINED_VARS) {
  if (!files.has(file))
    throw Error(`${file} in CHAINED_VARS is not a built file`)
  writeFileSync(join(outDir, file), chainVars(readFileSync(join(outDir, file), 'utf8')))
}

rmSync(partsDir, { recursive: true, force: true })
console.log(`Built ${files.size} files and copied ${copied.length + internal.length + 1} into ${outDir}/` +
  (Object.keys(renamed).length ? `\n- renamed from j-kompact: ${Object.entries(renamed).map(([a, b]) => `${a} -> ${b}`).join(', ')}` : '') +
  (dropped.length ? `\n- dropped from j-kompact (kompact-auto's one is used): ${dropped.join(', ')}` : '') +
  (internal.length ? `\n- private files: ${internal.join(', ')}` : ''))
