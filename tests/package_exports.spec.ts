import { test } from '@japa/runner'
import { readFile } from 'node:fs/promises'

const entrySpecifier = process.env.TEST_BUILT_EXPORTS ? '../build/index.js' : '../index.ts'
const importerSpecifier = process.env.TEST_BUILT_EXPORTS
  ? '../build/src/importer.js'
  : '../src/importer.ts'
const xlsxSpecifier = process.env.TEST_BUILT_EXPORTS ? '../build/src/xlsx.js' : '../src/xlsx.ts'

test.group('package exports', () => {
  test('root entry exports the exact expected public API', async ({ assert }) => {
    const mod = await import(entrySpecifier)
    const actualKeys = Object.keys(mod).sort()
    const expectedKeys = [
      'CsvImporter',
      'DEFAULT_MAX_BYTES',
      'DEFAULT_MAX_COLUMNS',
      'DEFAULT_MAX_ROWS',
      'E_SPREADSHEET_FORMULA',
      'E_SPREADSHEET_HEADERS',
      'E_SPREADSHEET_MALFORMED',
      'E_SPREADSHEET_ROW_VALIDATION',
      'E_SPREADSHEET_TOO_LARGE',
      'E_SPREADSHEET_VALIDATION',
      'E_SPREADSHEET_WRITER_STATE',
      'SimpleSpreadsheetReader',
      'SimpleSpreadsheetWriter',
      'SpreadsheetFormulaException',
      'SpreadsheetHeaderException',
      'SpreadsheetImportValidationException',
      'SpreadsheetMalformedException',
      'SpreadsheetRowValidationException',
      'SpreadsheetTooLargeException',
      'SpreadsheetWriterStateException',
      'applyFormulaHandling',
      'buildCsvTemplate',
      'buildXlsxTemplate',
      'defineImporter',
      'errors',
      'escapeFormulaCell',
      'formatCsvCell',
      'formatCsvRow',
      'hasFormulaPrefix',
      'mapHeaders',
      'normalizeHeader',
      'parseCsvText',
    ].sort()
    assert.deepEqual(actualKeys, expectedKeys)
  })

  test('./importer subpath exports importer primitives', async ({ assert }) => {
    const mod = await import(importerSpecifier)
    assert.deepEqual(Object.keys(mod).sort(), [
      'CsvImporter',
      'buildCsvTemplate',
      'buildXlsxTemplate',
      'defineImporter',
      'mapHeaders',
      'normalizeHeader',
    ])
  })

  test('./xlsx subpath exports the driver', async ({ assert }) => {
    const mod = await import(xlsxSpecifier)
    assert.deepEqual(Object.keys(mod), ['xlsxDriver'])
  })

  test('has no runtime dependencies', async ({ assert }) => {
    const pkg = JSON.parse(await readFile(new URL('../package.json', import.meta.url), 'utf8'))
    assert.notProperty(pkg, 'dependencies')
    assert.notProperty(pkg, 'optionalDependencies')
  })

  test('exports map matches built targets', async ({ assert }) => {
    const pkg = JSON.parse(await readFile(new URL('../package.json', import.meta.url), 'utf8'))
    assert.deepEqual(pkg.exports, {
      '.': './build/index.js',
      './types': { types: './build/src/types.d.ts', default: './build/src/types.js' },
      './importer': './build/src/importer.js',
      './xlsx': './build/src/xlsx.js',
    })
  })
})
