import { spawnSync } from 'node:child_process'
import { writeFile } from 'node:fs/promises'
import { join } from 'node:path'
import { Readable } from 'node:stream'
import { fileURLToPath } from 'node:url'
import { test } from '@japa/runner'
import { InvalidArgumentsException } from '@adonisjs/core/exceptions'
import {
  E_SPREADSHEET_HEADERS,
  E_SPREADSHEET_MALFORMED,
  E_SPREADSHEET_TOO_LARGE,
  SimpleSpreadsheetReader,
  buildXlsxTemplate,
  defineImporter,
  type CsvSourceInput,
  type ImporterFormat,
} from '../index.ts'
import { xlsxDriver } from '../src/xlsx.ts'
import { buildWorkbook, text } from './helpers/xlsx.ts'

const columns = { name: { required: true } }
const csv = Buffer.from('name\nAda\n')
const xlsx = buildWorkbook({
  rows: `<row>${text('A1', 'name')}</row><row>${text('A2', 'Ada')}</row>`,
})
const legacyXls = Buffer.from([0xd0, 0xcf, 0x11, 0xe0, 0xa1, 0xb1, 0x1a, 0xe1])

async function labels(source: CsvSourceInput, formats?: ImporterFormat[]): Promise<string[]> {
  const preview = await defineImporter({ columns, formats }).preview(source, undefined)
  return preview.rows.map((row) => row.label)
}

/** Yields `bytes` in small pieces from one buffer, which it overwrites every time. */
async function* reusingChunks(bytes: Buffer, size: number) {
  const shared = Buffer.alloc(size)
  for (let at = 0; at < bytes.length; at += size) {
    const length = bytes.copy(shared, 0, at, at + size)
    yield shared.subarray(0, length)
  }
}

test.group('importer formats', () => {
  test('one importer accepts CSV and .xlsx from every kind of source', async ({ assert, fs }) => {
    await fs.mkdir('.')
    for (const bytes of [csv, xlsx]) {
      // The name says nothing about the content.
      const tmpPath = join(fs.basePath, 'upload.tmp')
      await writeFile(tmpPath, bytes)
      assert.deepEqual(await labels(bytes), ['Ada'])
      assert.deepEqual(await labels({ tmpPath, clientName: 'wrong.pdf' }), ['Ada'])
      assert.deepEqual(await labels(Readable.from([bytes])), ['Ada'])
      assert.deepEqual(await labels(reusingChunks(bytes, 1)), ['Ada'])
      assert.deepEqual(await labels(reusingChunks(bytes, 3)), ['Ada'])
    }
    assert.deepEqual(await labels('name\nAda\n'), ['Ada'])
    // Shorter than the bytes that identify a workbook.
    const short = await labels(Buffer.from('a')).catch((error) => error)
    assert.instanceOf(short, E_SPREADSHEET_HEADERS)
  })

  test('refuses the formats an importer does not accept', async ({ assert }) => {
    assert.deepEqual(await labels(csv, ['csv']), ['Ada'])
    assert.deepEqual(await labels(xlsx, ['xlsx']), ['Ada'])
    const refusals: Array<[string | Buffer, ImporterFormat[], RegExp]> = [
      [xlsx, ['csv'], /not a CSV file. Save it as CSV UTF-8/],
      [legacyXls, ['csv'], /not a CSV file. Save it as CSV UTF-8/],
      [csv, ['xlsx'], /not an .xlsx workbook. Save it as .xlsx/],
      ['name\nAda\n', ['xlsx'], /not an .xlsx workbook. Save it as .xlsx/],
      [legacyXls, ['csv', 'xlsx'], /legacy .xls or password-protected/],
    ]
    for (const [bytes, formats, message] of refusals) {
      const error = await labels(bytes, formats).catch((thrown) => thrown)
      assert.instanceOf(error, E_SPREADSHEET_MALFORMED)
      assert.match(error.message, message)
    }
  })

  test('releases the source when it refuses a file', async ({ assert }) => {
    const source = Readable.from([xlsx, xlsx])
    await labels(source, ['csv']).catch(() => {})
    assert.isTrue(source.destroyed)
  })

  test('uses the sheet for workbooks only', async ({ assert }) => {
    const importer = defineImporter({ columns, sheet: 'Data' })
    for (const bytes of [csv, xlsx]) {
      const { counts } = await importer.preview(bytes, undefined)
      assert.equal(counts.create, 1)
    }
    const missing = defineImporter({ columns, sheet: 'Other' })
    const { counts } = await missing.preview(csv, undefined)
    assert.equal(counts.create, 1)
    await assert.rejects(() => missing.preview(xlsx, undefined))
  })

  test('rejectExtraCells leaves workbooks alone', async ({ assert }) => {
    const workbook = buildWorkbook({
      rows: `<row>${text('A1', 'name')}</row><row>${text('A2', 'Ada')}${text('B2', ' ')}</row>`,
    })
    const importer = defineImporter({ columns, rejectExtraCells: true })
    const { counts } = await importer.preview(workbook, undefined)
    assert.equal(counts.create, 1)
    await assert.rejects(() => importer.preview('name\nAda, \n', undefined))
  })

  test('advises on semicolons for CSV only', async ({ assert }) => {
    const workbook = buildWorkbook({ rows: `<row>${text('A1', 'Name;Total')}</row>` })
    const fromCsv = await labels('Name;Total\n').catch((error) => error)
    const fromXlsx = await labels(workbook).catch((error) => error)
    assert.instanceOf(fromCsv, E_SPREADSHEET_HEADERS)
    assert.match(fromCsv.message, /semicolon/)
    assert.instanceOf(fromXlsx, E_SPREADSHEET_HEADERS)
    assert.notMatch(fromXlsx.message, /semicolon/)
  })

  test('builds a CSV template only when it could read it back', ({ assert }) => {
    assert.equal(defineImporter({ columns }).buildTemplate().filename.endsWith('.csv'), true)
    assert.throws(
      () => defineImporter({ columns, formats: ['xlsx'] }).buildTemplate(),
      InvalidArgumentsException
    )
  })

  test('builds an .xlsx template, escapes formula examples and round-trips into preview()', async ({
    assert,
  }) => {
    const schema = {
      name: { required: true, example: '=Acme Corp' },
      email: { example: 'ops@acme.example' },
    }
    const both = defineImporter({ columns: schema })
    const template = await both.buildXlsxTemplate()
    assert.equal(template.filename, 'import-template.xlsx')
    assert.instanceOf(template.content, Buffer)

    // Formula example was escaped so preview() accepts the template cleanly.
    const preview = await both.preview(template.content, undefined)
    assert.equal(preview.counts.create, 1)
    assert.equal(preview.counts.error, 0)

    // Works for xlsx-only importers and honours custom sheet/filename.
    const xlsxOnly = defineImporter({
      formats: ['xlsx'],
      sheet: 'Clients',
      columns: { name: { required: true } },
    })
    const sheetTemplate = await xlsxOnly.buildXlsxTemplate({ filename: 'clients.xlsx' })
    assert.equal(sheetTemplate.filename, 'clients.xlsx')
    const reader = SimpleSpreadsheetReader.fromBuffer(sheetTemplate.content, {
      driver: xlsxDriver(),
    })
    assert.deepEqual(await reader.getSheetNames(), ['Clients'])
    const xlsxOnlyPreview = await xlsxOnly.preview(sheetTemplate.content, undefined)
    assert.equal(xlsxOnlyPreview.totalRows, 0)

    // Standalone buildXlsxTemplate helper works too.
    const standalone = await buildXlsxTemplate(schema, {
      filename: 'custom.xlsx',
      sheetName: 'Template',
    })
    assert.equal(standalone.filename, 'custom.xlsx')
    assert.deepEqual(
      await SimpleSpreadsheetReader.fromBuffer(standalone.content, {
        driver: xlsxDriver(),
      }).getSheetNames(),
      ['Template']
    )

    // Refuses csv-only and custom-driver importers.
    await assert.rejects(
      () => defineImporter({ columns, formats: ['csv'] }).buildXlsxTemplate(),
      InvalidArgumentsException
    )
    await assert.rejects(
      () => defineImporter({ columns, driver: xlsxDriver() }).buildXlsxTemplate(),
      InvalidArgumentsException
    )
  })

  test('buildTemplate places its CSV header on headerOnRow', async ({ assert }) => {
    const schema = { name: { required: true, example: 'Ada' } }
    const positioned = defineImporter({ columns: schema, headerOnRow: 3 })

    const csvTemplate = positioned.buildTemplate()
    const csvPreview = await positioned.preview(csvTemplate.content, undefined)
    assert.equal(csvPreview.counts.create, 1)
    assert.equal(csvPreview.rows[0].label, 'Ada')
    assert.deepEqual(csvTemplate.content.split('\n').slice(0, 3), ['', '', 'name'])
  })

  test('buildXlsxTemplate places its header on headerOnRow', async ({ assert }) => {
    const schema = { name: { required: true, example: 'Ada' } }
    const positioned = defineImporter({ columns: schema, headerOnRow: 3 })
    const xlsxTemplate = await positioned.buildXlsxTemplate()
    const xlsxPreview = await positioned.preview(xlsxTemplate.content, undefined)
    assert.equal(xlsxPreview.counts.create, 1)
    assert.equal(xlsxPreview.rows[0].label, 'Ada')
    const positionedReader = SimpleSpreadsheetReader.fromBuffer(xlsxTemplate.content, {
      driver: xlsxDriver(),
      headerOnRow: 3,
    })
    assert.deepEqual(await positionedReader.getHeaders(), ['name'])
  })

  test('buildXlsxTemplate supports a numeric selected sheet', async ({ assert }) => {
    const schema = { name: { required: true, example: 'Ada' } }
    const secondSheet = defineImporter({ columns: schema, sheet: 2 })
    const secondSheetTemplate = await secondSheet.buildXlsxTemplate()
    const secondSheetPreview = await secondSheet.preview(secondSheetTemplate.content, undefined)
    assert.equal(secondSheetPreview.counts.create, 1)
    assert.equal(secondSheetPreview.rows[0].label, 'Ada')
    assert.deepEqual(
      await SimpleSpreadsheetReader.fromBuffer(secondSheetTemplate.content, {
        driver: xlsxDriver(),
      }).getSheetNames(),
      ['Sheet1', 'Sheet2']
    )

    const renamedTemplate = await secondSheet.buildXlsxTemplate({ sheetName: 'Import Data' })
    assert.deepEqual(
      await SimpleSpreadsheetReader.fromBuffer(renamedTemplate.content, {
        driver: xlsxDriver(),
      }).getSheetNames(),
      ['Sheet1', 'Import Data']
    )
    const renamedPreview = await secondSheet.preview(renamedTemplate.content, undefined)
    assert.equal(renamedPreview.rows[0].label, 'Ada')
  })

  test('buildXlsxTemplate reserves the requested name for the selected sheet', async ({
    assert,
  }) => {
    const importer = defineImporter({
      columns: { name: { required: true, example: 'Ada' } },
      sheet: 2,
      headerOnRow: 3,
    })
    const template = await importer.buildXlsxTemplate({ sheetName: ' sheet1 ' })
    const reader = SimpleSpreadsheetReader.fromBuffer(template.content, { driver: xlsxDriver() })
    const names = await reader.getSheetNames()
    assert.equal(names[1], 'sheet1')
    assert.notEqual(names[0].toLowerCase(), 'sheet1')
    const preview = await importer.preview(template.content, undefined)
    assert.equal(preview.rows[0].label, 'Ada')
  })

  test('buildXlsxTemplate can target a third sheet after two preliminary sheets', async ({
    assert,
  }) => {
    const importer = defineImporter({
      columns: { name: { required: true, example: 'Ada' } },
      sheet: 3,
    })
    const template = await importer.buildXlsxTemplate()
    const reader = SimpleSpreadsheetReader.fromBuffer(template.content, { driver: xlsxDriver() })
    assert.deepEqual(await reader.getSheetNames(), ['Sheet1', 'Sheet2', 'Sheet3'])
    const preview = await importer.preview(template.content, undefined)
    assert.equal(preview.counts.create, 1)
    assert.equal(preview.rows[0].label, 'Ada')
  })

  test('template layouts respect preamble limits and reject sanitized configured sheet names', async ({
    assert,
  }) => {
    const oversized = defineImporter({ columns, headerOnRow: 10_002 })
    assert.throws(() => oversized.buildTemplate(), E_SPREADSHEET_TOO_LARGE)
    await assert.rejects(() => oversized.buildXlsxTemplate(), E_SPREADSHEET_TOO_LARGE)

    const unsafeName = defineImporter({ columns, sheet: 'Client/Details' })
    await assert.rejects(
      () => unsafeName.buildXlsxTemplate(),
      /Excel sanitizes the configured sheet name to "Client_Details"/
    )

    const sheetLimit = defineImporter({ columns, sheet: 2, limits: { maxEntries: 5 } })
    await assert.rejects(() => sheetLimit.buildXlsxTemplate(), E_SPREADSHEET_TOO_LARGE)
  })

  test('supports headerOnRow in defineImporter() for both CSV and .xlsx', async ({ assert }) => {
    const importer = defineImporter({
      headerOnRow: 3,
      columns: { name: { required: true } },
    })
    const csvWithPreamble = 'Report Title\n\nname\nAda\nGrace\n'
    const xlsxWithPreamble = buildWorkbook({
      rows:
        `<row r="1">${text('A1', 'Report Title')}</row>` +
        `<row r="3">${text('A3', 'name')}</row>` +
        `<row r="4">${text('A4', 'Ada')}</row>` +
        `<row r="5">${text('A5', 'Grace')}</row>`,
    })

    for (const source of [csvWithPreamble, xlsxWithPreamble]) {
      const preview = await importer.preview(source, undefined)
      assert.equal(preview.counts.create, 2)
      assert.deepEqual(
        preview.rows.map((r) => [r.rowNumber, r.label]),
        [
          [4, 'Ada'],
          [5, 'Grace'],
        ]
      )
      const committed: string[] = []
      const applied = await importer.apply(source, undefined, async (rows) => {
        committed.push(...rows.map((r) => r.name))
      })
      assert.equal(applied.created, 2)
      assert.deepEqual(committed, ['Ada', 'Grace'])
    }

    // Missing/blank headerOnRow throws E_SPREADSHEET_HEADERS.
    await assert.rejects(
      () => importer.preview('Title\nOnly two lines\n', undefined),
      E_SPREADSHEET_HEADERS
    )
    await assert.rejects(
      () => importer.preview('Title\nSubtitle\n\nname\nAda\n', undefined),
      E_SPREADSHEET_HEADERS
    )
    assert.throws(() => defineImporter({ columns, headerOnRow: 0 }), InvalidArgumentsException)

    // Custom driver that does not pre-filter preamble rows still works with headerOnRow.
    const customDriver = {
      extension: '.custom',
      contentType: 'text/plain',
      async *read() {
        yield { rowNumber: 1, cells: ['banner'] }
        yield { rowNumber: 2, cells: ['name'] }
        yield { rowNumber: 3, cells: ['Ada'] }
      },
      createEncoder() {
        throw new Error('unused')
      },
    }
    const customImporter = defineImporter({ columns, driver: customDriver, headerOnRow: 2 })
    const customPreview = await customImporter.preview('', undefined)
    assert.equal(customPreview.counts.create, 1)
  })

  test('supports opt-in CSV encoding in defineImporter() while keeping .xlsx UTF-8', async ({
    assert,
  }) => {
    const importer = defineImporter({
      encoding: 'windows-1252',
      columns: { name: { required: true } },
    })
    const win1252Csv = Uint8Array.from([
      ...Buffer.from('name\r\nCaf', 'ascii'),
      0xe9,
      ...Buffer.from('\r\n', 'ascii'),
    ])
    const csvPreview = await importer.preview(win1252Csv, undefined)
    assert.equal(csvPreview.counts.create, 1)
    assert.equal(csvPreview.rows[0].label, 'Café')

    // .xlsx workbooks still import normally when encoding is configured.
    const xlsxPreview = await importer.preview(xlsx, undefined)
    assert.equal(xlsxPreview.counts.create, 1)
    assert.equal(xlsxPreview.rows[0].label, 'Ada')

    assert.throws(
      () => defineImporter({ columns, encoding: 'invalid-encoding' }),
      InvalidArgumentsException
    )
  })

  test('refuses an invalid formats option', ({ assert }) => {
    for (const formats of [[], ['xls'], 'csv'] as unknown as ImporterFormat[][]) {
      assert.throws(() => defineImporter({ columns, formats }), InvalidArgumentsException)
    }
    assert.throws(
      () => defineImporter({ columns, formats: ['xlsx'], driver: xlsxDriver() }),
      InvalidArgumentsException
    )
  })

  test('loads the .xlsx code only when a workbook arrives', ({ assert }) => {
    const script = `
      import { registerHooks } from 'node:module'
      const loaded = []
      registerHooks({ load(url, context, next) { loaded.push(url); return next(url, context) } })
      const { defineImporter } = await import(${JSON.stringify(new URL('../index.ts', import.meta.url).href)})
      const importer = defineImporter({ columns: { name: {} } })
      const driver = ${JSON.stringify(new URL('../src/xlsx', import.meta.url).href)}
      const hasDriver = () => loaded.some((url) => url === driver + '.ts' || url.startsWith(driver + '/'))
      await importer.preview('name\\nAda\\n', undefined)
      const before = hasDriver()
      await importer.preview(Buffer.from('${xlsx.toString('base64')}', 'base64'), undefined)
      console.log(JSON.stringify([before, hasDriver()]))
    `
    const { stdout, stderr } = spawnSync(
      process.execPath,
      ['--import=@poppinss/ts-exec', '--input-type=module', '--eval', script],
      { cwd: fileURLToPath(new URL('../', import.meta.url)), encoding: 'utf8' }
    )
    assert.equal(stdout.trim(), '[false,true]', stderr)
  })
})
