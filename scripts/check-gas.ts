/**
 * Mengecek type di dist/: tidak boleh ada yang jadi `any` (bun run test:gas, setelah bun run build).
 *
 * `src/` tidak memakai `any`, jadi `any` di hasil build adalah type yang hilang saat build. Pengeceknya, `checkGas()`,
 * berasal dari j-kompact versi yang terpasang, yang diunduh `bun run build` ke .j-kompact/<version>/.
 * Di GitHub Actions masalahnya jadi warning kuning dan tabel di ringkasan run, tanpa menghentikan push.
 * Di tempat lain exit code-nya 1.
 */
import { existsSync, readFileSync } from 'node:fs'
import { resolve } from 'node:path'
import { pathToFileURL } from 'node:url'

type GasCheck = { checked: number, problems: Array<{ name: string, problem: string, versions: string[] }> }

const { version } = (JSON.parse as (text: string) => { version: string })(readFileSync('node_modules/@jund-fauz/j-kompact/package.json', 'utf8')),
  file = resolve('.j-kompact', version, 'scripts/check-gas.ts')
if (!existsSync(file))
  throw Error(`${file} not found: run bun run build first (needs a j-kompact version later than 0.18.0)`)

const { checkGas, reportGas } = await import(pathToFileURL(file).href) as {
  checkGas(options: { outDir: string, srcDir?: string, skippedFiles?: string[] }): Promise<GasCheck>
  reportGas(result: GasCheck): void
}
reportGas(await checkGas({ outDir: 'dist', srcDir: 'src' }))

export {}
