import { spawnSync } from 'node:child_process'
import { fileURLToPath } from 'node:url'
import { test } from '@japa/runner'

const root = fileURLToPath(new URL('../', import.meta.url))

function listPackedFiles(): string[] {
  const pack = spawnSync('pnpm', ['pack', '--dry-run', '--json'], { cwd: root, encoding: 'utf8' })
  if (pack.status !== 0) throw new Error(pack.stderr)
  return (JSON.parse(pack.stdout) as { files: { path: string }[] }).files.map((file) => file.path)
}

if (process.env.TEST_BUILT_EXPORTS === '1') {
  test('packs only the built package and release documents', ({ assert }) => {
    const files = listPackedFiles()
    assert.include(files, 'build/index.js')
    assert.include(files, 'build/index.d.ts')
    assert.include(files, 'build/src/importer.js')
    assert.include(files, 'build/src/importer.d.ts')
    assert.include(files, 'build/src/types.d.ts')
    assert.include(files, 'build/src/xlsx.js')
    assert.include(files, 'build/src/xlsx.d.ts')
    assert.include(files, 'CHANGELOG.md')
    for (const file of files) {
      assert.notMatch(file, /^(?:tests|bin|docs)\//)
      assert.notMatch(file, /\.spec\./)
    }
  })
}
