import { execFileSync } from 'node:child_process'
import { mkdtemp, readdir, rm, writeFile } from 'node:fs/promises'
import { tmpdir } from 'node:os'
import { join, resolve } from 'node:path'
import { fileURLToPath } from 'node:url'
import { readSuiteCandidate, writeSuiteEvidence } from './helpers/suite_candidate.ts'

const root = fileURLToPath(new URL('../', import.meta.url))
const usage = 'Usage: pnpm test:consumer [--profile=floor|latest|all] [--package=<archive.tgz>]'

const options = new Map<string, string>()
for (const arg of process.argv.slice(2)) {
  const match = /^--(profile|package)=(.+)$/.exec(arg)
  if (!match || options.has(match[1])) {
    console.error(`Unexpected argument: ${arg}\n${usage}`)
    process.exit(1)
  }
  options.set(match[1], match[2])
}

const profile = options.get('profile') ?? 'latest'
if (!['floor', 'latest', 'all'].includes(profile)) {
  console.error(`Unknown profile: ${profile}\n${usage}`)
  process.exit(1)
}
const profiles = profile === 'all' ? ['floor', 'latest'] : [profile]

const consumerEnv: NodeJS.ProcessEnv = {
  ...process.env,
  COREPACK_ENABLE_DOWNLOAD_PROMPT: '0',
  NODE_ENV: 'test',
  FORCE_COLOR: '0',
  NO_COLOR: '1',
}
for (const key of ['ENV_PATH', 'NODE_OPTIONS', 'NODE_PATH']) delete consumerEnv[key]

function run(command: string, args: string[], cwd: string) {
  console.log(`[consumer] (${cwd}) ${command} ${args.join(' ')}`)
  execFileSync(command, args, { cwd, stdio: 'inherit', env: consumerEnv })
}

const tsconfig = {
  compilerOptions: {
    module: 'NodeNext',
    moduleResolution: 'NodeNext',
    target: 'ES2024',
    strict: true,
    skipLibCheck: false,
    noEmit: true,
  },
  include: ['check.ts'],
}

const minimalProbe = `import assert from 'node:assert/strict'
import {
  CsvImporter,
  SimpleSpreadsheetReader,
  SimpleSpreadsheetWriter,
  defineImporter,
  errors,
  formatCsvCell,
  type FormulaHandling,
  type MappedHeaders,
} from '@kevinjohn/adonisjs-simple-spreadsheet'
import type { FormulaHandling as SubpathFormulaHandling } from '@kevinjohn/adonisjs-simple-spreadsheet/types'
import { mapHeaders } from '@kevinjohn/adonisjs-simple-spreadsheet/importer'
import { xlsxDriver } from '@kevinjohn/adonisjs-simple-spreadsheet/xlsx'

const handling: FormulaHandling = 'reject'
const sameHandling: SubpathFormulaHandling = handling
assert.equal(sameHandling, 'reject')

const rows = await SimpleSpreadsheetReader.fromString('Full Name,Email\\nAda,ada@example.com\\n')
  .normalizeHeaders()
  .toArray()
assert.equal(rows[0].data.full_name, 'Ada')

const writer = SimpleSpreadsheetWriter.toMemory()
await writer.addRow({ name: '=1+1' })
await writer.close()
assert.ok(writer.toString().includes("'=1+1"))
assert.equal(formatCsvCell('=1+1'), "'=1+1")

const mapped: MappedHeaders<'name'> = mapHeaders({ name: { required: true } }, ['name'])
assert.equal(mapped.columns.name, 0)

const importer = defineImporter({
  columns: { name: { required: true } },
})
assert.ok(importer instanceof CsvImporter)
const preview = await importer.preview('name\\n=EVIL\\n', undefined)
assert.equal(preview.counts.error, 1)
assert.equal(errors.E_SPREADSHEET_FORMULA.code, 'E_SPREADSHEET_FORMULA')

const workbook = SimpleSpreadsheetWriter.toMemory({ driver: xlsxDriver() })
await workbook.addRow({ name: 'Ada' })
await workbook.close()
const xlsxImporter = defineImporter({ formats: ['xlsx'], columns: { name: { required: true } } })
const xlsxPreview = await xlsxImporter.preview(workbook.toBuffer(), undefined)
assert.equal(xlsxPreview.counts.create, 1)
const eitherPreview = await importer.preview(workbook.toBuffer(), undefined)
assert.equal(eitherPreview.counts.create, 1)
const csvOnly = defineImporter({ formats: ['csv'], columns: { name: { required: true } } })
await assert.rejects(
  () => csvOnly.preview(workbook.toBuffer(), undefined),
  errors.E_SPREADSHEET_MALFORMED
)
await assert.rejects(
  () => xlsxImporter.preview(Buffer.from('name\\nAda\\n'), undefined),
  errors.E_SPREADSHEET_MALFORMED
)

let subpathBlocked = false
try {
  await import('@kevinjohn/adonisjs-simple-spreadsheet/src/source.js' as string)
} catch (error) {
  subpathBlocked = (error as NodeJS.ErrnoException).code === 'ERR_PACKAGE_PATH_NOT_EXPORTED'
}
assert.equal(subpathBlocked, true)
`

const candidate = await readSuiteCandidate()
if (candidate && (options.has('package') || profiles.length !== 1)) {
  throw new Error('A readiness candidate needs one profile and no --package')
}

const work = await mkdtemp(join(tmpdir(), 'simple-spreadsheet-consumer-'))
try {
  let tarballPath: string
  if (candidate) {
    tarballPath = candidate.path
  } else if (options.has('package')) {
    tarballPath = resolve(root, options.get('package')!)
  } else {
    run('pnpm', ['build'], root)
    run('pnpm', ['pack', '--pack-destination', work], root)
    const files = await readdir(work)
    const tarball = files.find((file) => file.endsWith('.tgz'))
    if (!tarball) throw new Error('Failed to pack tarball.')
    tarballPath = join(work, tarball)
  }

  for (const currentProfile of profiles) {
    const coreVersion = currentProfile === 'floor' ? '7.0.0' : '^7.0.1'
    const tsVersion = currentProfile === 'floor' ? '5.9.3' : '^5.9.3'

    const consumerDir = join(work, `consumer-${currentProfile}-minimal`)
    await writeFile(join(work, `setup-${currentProfile}.tmp`), currentProfile).catch(() => {})
    execFileSync('mkdir', ['-p', consumerDir])
    await writeFile(join(consumerDir, 'pnpm-workspace.yaml'), "allowBuilds:\n  '@swc/core': true\n")
    await writeFile(
      join(consumerDir, 'package.json'),
      JSON.stringify(
        {
          name: `consumer-simple-spreadsheet-${currentProfile}`,
          private: true,
          type: 'module',
          dependencies: {
            '@adonisjs/core': coreVersion,
            '@kevinjohn/adonisjs-simple-spreadsheet': `file:${tarballPath}`,
          },
          devDependencies: {
            '@types/node': '^24.0.0',
            'typescript': tsVersion,
          },
        },
        null,
        2
      )
    )
    await writeFile(join(consumerDir, 'tsconfig.json'), JSON.stringify(tsconfig, null, 2))
    await writeFile(join(consumerDir, 'check.ts'), minimalProbe)

    run('pnpm', ['install', '--no-frozen-lockfile', '--strict-peer-dependencies'], consumerDir)
    run('pnpm', ['exec', 'tsc', '--noEmit'], consumerDir)
    run('node', ['--experimental-strip-types', 'check.ts'], consumerDir)
    if (candidate) {
      const installed = join(consumerDir, 'node_modules/@kevinjohn/adonisjs-simple-spreadsheet')
      await writeSuiteEvidence(candidate, installed, currentProfile, 'none')
    }
  }
} finally {
  await rm(work, { recursive: true, force: true })
}
