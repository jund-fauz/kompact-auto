/**
 * Builds kompact-auto into one folder of Apps Script files
 * (`JS-Array.js`, `DS-Range.js`, `Z Type.js`, ...): bun run build  →  dist/
 *
 * 1. j-kompact comes from JSR: the raw TypeScript of the installed version (src/ and scripts/) is downloaded
 *    from jsr.io into .j-kompact/<version>/ (checksums checked, kept as a cache). Its src/ and the `.ts` files
 *    of our src/ are built with its `buildGas()`
 *    (ts-to-jsdoc, JSDoc in the Apps Script style, ES2020, ESLint).
 * 2. Every j-kompact file goes into the library file that holds its functions (`FILE_OF`);
 *    a kompact-auto file of the same name is appended after it (e.g. `JS-String.js`, `Z Type.js`).
 * 3. A name declared by both:
 *    - a class (`KString`): j-kompact's one is renamed (`JKompactKString`), kompact-auto's one extends it;
 *    - a function (`initString`): j-kompact's one is dropped, so the whole library uses kompact-auto's one.
 *    A `<name>.types.ts` file of src/ (type declarations only) goes into `<name>.js`, before its code.
 * 4. The `.js` files of src/ that are not converted yet are copied as they are, and so are
 *    `appsscript.json` and, when they exist locally, the private `Z Internal *.js` files (not in git).
 * 5. The build fails when a top-level `class`, `const`, `let` or `function` is declared twice,
 *    which Apps Script rejects or silently overrides.
 * 6. The JSDoc types of `@jund-fauz/google-apps-script-types` (`SheetsV4.Color`) go back to the global names of
 *    `@types/google-apps-script` (`GoogleAppsScript.Sheets.Schema.Color`): the built files import nothing.
 * 7. The `var`s of the files in `CHAINED_VARS` become one `var` chain (`var a = 1,\n\n  b = 2`),
 *    after the other statements of the file.
 */
import { copyFileSync, existsSync, mkdirSync, readdirSync, readFileSync, rmSync, writeFileSync } from 'node:fs'
import { createHash } from 'node:crypto'
import { dirname, join, resolve } from 'node:path'
import { pathToFileURL } from 'node:url'

const jKompactVersion: string = (JSON.parse as (text: string) => { version: string })(readFileSync('node_modules/@jund-fauz/j-kompact/package.json', 'utf8')).version,
  jKompactDir = await downloadJKompact(jKompactVersion),
  { buildGas } = await import(pathToFileURL(resolve(jKompactDir, 'scripts/build-gas.ts')).href) as {
    buildGas(options: { srcDir: string, outDir: string, header: string, skippedFiles?: string[], keepConst?: string[] }): Promise<string[]>
  },
  outDir = 'dist',
  partsDir = 'dist.parts',
  // j-kompact file -> library file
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
  // Exported by a kompact-auto file, but not visible to the projects that use the library
  KEEP_CONST = ['CacheType'],
  // Namespace of @jund-fauz/google-apps-script-types -> global namespace, for the JSDoc of the built files
  GLOBAL_NAMESPACES: Record<string, string> = {
    DriveV3: 'GoogleAppsScript.Drive_v3.Drive.V3.Schema',
    SheetsV4: 'GoogleAppsScript.Sheets.Schema'
  },
  // Built files whose top-level `var`s are written as one `var` chain
  CHAINED_VARS = ['Z Type.js'],
  header = `// Built from kompact-auto (src/) and j-kompact v${jKompactVersion}: edit the source, not this file.`

/**
 * Downloads the raw TypeScript (src/ and scripts/) of a j-kompact version from JSR into .j-kompact/<version>/,
 * checking every file against the sha256 of the JSR manifest, with the `npm:name@range` imports of JSR back to `name`.
 * Files already there (and unchanged) are kept.
 * Inside this repository, so the bare imports of its build script (eslint, ...) resolve from our node_modules.
 *
 * @return The folder of that version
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
  // JSR serves the imports of npm packages as `npm:name@range`, which Bun does not read: they go back to `name`.
  // The `/* @ts-types=... */` it writes before some of them goes too: `buildGas()` only removes imports that start a line.
  // The checksum of every written file is kept in .checksums.json, to know which files are already there.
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
 * The top-level declarations of a built file.
 */
function declarations(code: string): Array<{ kind: string, name: string }> {
  return [...code.matchAll(/^(class|const|let|var|function|async function) +([\w$]+)/gm)]
    .map(([, kind, name]) => ({ kind: kind!.replace('async ', ''), name: name! }))
}

/**
 * Writes the top-level `var` statements of a built file as one `var` chain, after the other statements:
 * `var a = 1\n\nvar b = 2` -> `var a = 1,\n\n  b = 2`. The comments above a `var` go with it, and the
 * blank lines between the `var`s are kept.
 */
function chainVars(code: string): string {
  const lines = code.split('\n'),
    // The file header (first line comment) stays first
    header = lines[0]!.startsWith('//') ? lines.shift()! : null,
    isComment = (line: string) => /^(\/\/|\/\*| \*)/.test(line),
    // A line of the statement above: indented, or closing a bracket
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
 * Removes a top-level function (and the JSDoc right above it) from a built file.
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
 * Replaces the names imported with an alias (`import { KString as BaseKString }`) by the names of the build.
 */
function importAliases(source: string, renamed: Record<string, string>): Record<string, string> {
  const aliases: Record<string, string> = {}
  for (const [, names] of source.matchAll(/import\s*\{([^}]*)\}\s*from\s*'@jund-fauz\/j-kompact'/g))
    for (const [, original, alias] of names!.matchAll(/(?:type\s+)?([\w$]+)\s+as\s+([\w$]+)/g))
      aliases[alias!] = renamed[original!] ?? original!
  return aliases
}

rmSync(outDir, { recursive: true, force: true })
rmSync(partsDir, { recursive: true, force: true })

// 1. Build both sources
const jKompactFiles: string[] = await buildGas({ srcDir: join(jKompactDir, 'src'), outDir: join(partsDir, 'j-kompact'), header: '' }),
  ownFiles: string[] = await buildGas({ srcDir: 'src', outDir: join(partsDir, 'kompact-auto'), header: '', keepConst: KEEP_CONST })
const read = (part: string, file: string) => readFileSync(join(partsDir, part, file), 'utf8').replace(/^\n/, '')

const unmapped = jKompactFiles.filter(file => !FILE_OF[file])
if (unmapped.length)
  throw Error(`No library file for the j-kompact file(s): ${unmapped.join(', ')} (add them to FILE_OF)`)

// 3. Names declared by both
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

// 2. One file per library file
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
// A `<name>.types.ts` file (type declarations only) goes into `<name>.js`, before its code
const isTypes = (file: string) => file.endsWith('.types.js')
for (const file of [...ownFiles.filter(isTypes), ...ownFiles.filter(file => !isTypes(file))]) {
  let code = read('kompact-auto', file)
  const aliases = importAliases(readFileSync(join('src', file.replace(/\.js$/, '.ts')), 'utf8'), renamed)
  for (const [alias, name] of Object.entries(aliases))
    code = code.replace(new RegExp(`\\b${alias}\\b`, 'g'), name)
  add(file.replace(/\.types\.js$/, '.js'), code)
}

mkdirSync(outDir, { recursive: true })
for (const [file, parts] of files) {
  let code = `${header}\n${parts.join('\n')}`
  for (const [name, globalName] of Object.entries(GLOBAL_NAMESPACES))
    code = code.replace(new RegExp(`\\b${name}\\.(?=[A-Z])`, 'g'), `${globalName}.`)
  writeFileSync(join(outDir, file), code)
}

// 4. Files copied as they are
const copied = readdirSync('src').filter(file => file.endsWith('.js'))
for (const file of copied) {
  if (files.has(file))
    throw Error(`src/${file} has the same name as a built file`)
  copyFileSync(join('src', file), join(outDir, file))
}
copyFileSync('appsscript.json', join(outDir, 'appsscript.json'))
// big.js (global `Big`), used by `sum({ needPrecision: true })` of j-kompact
copyFileSync('node_modules/big.js/big.js', join(outDir, '0_Big.js'))
const internal = readdirSync('.').filter(file => /^Z Internal .*\.js$/.test(file))
for (const file of internal)
  copyFileSync(file, join(outDir, file))

// 5. No name declared twice
const seen = new Map<string, string>()
for (const file of readdirSync(outDir).filter(file => file.endsWith('.js')).sort())
  for (const { kind, name } of declarations(readFileSync(join(outDir, file), 'utf8'))) {
    if (seen.has(name) && (kind !== 'var' || !seen.get(name)!.startsWith('var ')))
      throw Error(`'${name}' is declared twice: ${seen.get(name)} and ${kind} in ${file}`)
    seen.set(name, `${kind} in ${file}`)
  }

// The built files have no module syntax, which Apps Script rejects
for (const file of files.keys()) {
  const leftover = readFileSync(join(outDir, file), 'utf8').replace(/\/\*[\s\S]*?\*\//g, '').match(/^\s*(import|export)\b.*$/m)
  if (leftover)
    throw Error(`Module syntax left in ${file}: ${leftover[0].trim()}`)
}

// 7. var chains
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
