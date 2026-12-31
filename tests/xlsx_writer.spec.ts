import { once } from 'node:events'
import { readFile } from 'node:fs/promises'
import { join } from 'node:path'
import { type Readable, Writable } from 'node:stream'
import { buffer } from 'node:stream/consumers'
import { finished } from 'node:stream/promises'
import { test } from '@japa/runner'
import { InvalidArgumentsException } from '@adonisjs/core/exceptions'
import {
  E_SPREADSHEET_FORMULA,
  E_SPREADSHEET_TOO_LARGE,
  E_SPREADSHEET_WRITER_STATE,
  SimpleSpreadsheetReader,
  SimpleSpreadsheetWriter,
  type CsvWriterOptions,
} from '../index.ts'
import { csvDriver } from '../src/csv_driver.ts'
import { resolveSpreadsheetLimits } from '../src/csv_parser.ts'
import { xlsxDriver } from '../src/xlsx.ts'
import { ZipArchive } from '../src/xlsx/zip_reader.ts'

const driver = xlsxDriver()
const toMemory = (options: CsvWriterOptions = {}) =>
  SimpleSpreadsheetWriter.toMemory({ driver, ...options })

function open(bytes: Buffer) {
  return SimpleSpreadsheetReader.fromBuffer(bytes, { driver })
}

async function part(bytes: Buffer, name: string): Promise<string> {
  const archive = new ZipArchive(bytes, resolveSpreadsheetLimits())
  return String(await buffer(archive.read(name)))
}

test.group('xlsx writer', () => {
  for (const format of [csvDriver, driver]) {
    test(`toReadable emits no ${format === csvDriver ? 'CSV' : 'XLSX'} bytes when the first keyed row is rejected`, async ({
      assert,
    }) => {
      const stream = SimpleSpreadsheetWriter.toReadable([{ name: '=1+1' }], {
        driver: format,
        formulaHandling: 'reject',
      })
      let bytes = 0
      stream.on('data', (chunk) => {
        bytes += Buffer.byteLength(chunk)
      })
      await assert.rejects(() => finished(stream), E_SPREADSHEET_FORMULA)
      assert.equal(bytes, 0)
    })
  }

  test('round-trips every cell type through toMemory()', async ({ assert }) => {
    const writer = toMemory()
    const awkward = ' <a> & "b"\r\n\t\u0001 _x0041_ _x005F_ job_x0041\u0001 😀 \uFFFF '
    await writer.addRow({
      text: awkward,
      number: -1.5,
      yes: true,
      no: false,
      nothing: null,
      missing: undefined,
      infinite: Number.POSITIVE_INFINITY,
      last: 'end',
    })
    await writer.close()
    const [row] = await open(writer.toBuffer()).toArray()
    assert.deepEqual(
      { ...row.data },
      {
        text: awkward,
        number: '-1.5',
        yes: 'true',
        no: 'false',
        nothing: '',
        missing: '',
        infinite: 'Infinity',
        last: 'end',
      }
    )
    const sheet = await part(writer.toBuffer(), 'xl/worksheets/sheet1.xml')
    // Readers other than Excel do not decode _x000D_.
    assert.include(sheet, '&#13;\n')
    assert.include(sheet, '<c r="B2"><v>-1.5</v></c><c r="C2" t="b"><v>1</v></c>')
  })

  test('never writes a formula cell', async ({ assert }) => {
    const headers = ['=HEADER()']
    const write = async (formulaHandling?: 'escape' | 'allow' | 'reject') => {
      const writer = toMemory({ formulaHandling })
      await writer.addHeader(headers)
      await writer.addRow(['=SUM(A1)'])
      await writer.close()
      const sheet = await part(writer.toBuffer(), 'xl/worksheets/sheet1.xml')
      assert.notInclude(sheet, '<f')
      return open(writer.toBuffer()).noHeaderRow().toArray()
    }
    const escaped = await write()
    assert.deepEqual(
      escaped.map((row) => row.data[0]),
      ["'=HEADER()", "'=SUM(A1)"]
    )
    const allowed = await write('allow')
    assert.equal(allowed[1].data[0], '=SUM(A1)')
    await assert.rejects(() => write('reject'), E_SPREADSHEET_FORMULA)
  })

  test('refuses NUL bytes without consuming a row or corrupting literal escape text', async ({
    assert,
  }) => {
    const writer = toMemory()
    await assert.rejects(() => writer.addHeader(['bad\0name']), InvalidArgumentsException)
    await writer.addHeader(['name'])
    await assert.rejects(() => writer.addRow({ name: 'A\0B' }), InvalidArgumentsException)
    await writer.addRow({ name: 'A_x0000_B' })
    await writer.close()

    const rows = await open(writer.toBuffer()).toArray()
    assert.lengthOf(rows, 1)
    assert.equal(rows[0].rowNumber, 2)
    assert.equal(rows[0].data.name, 'A_x0000_B')
  })

  test('a refused row leaves the file intact', async ({ assert }) => {
    const writer = toMemory({ formulaHandling: 'reject' })
    await writer.addHeader(['name'])
    await assert.rejects(() => writer.addRow(['=1']), E_SPREADSHEET_FORMULA)
    await assert.rejects(() => writer.addRow(['x'.repeat(32_768)]), E_SPREADSHEET_TOO_LARGE)
    await assert.rejects(
      () => writer.addRow(Array.from({ length: 16_385 }, () => null)),
      E_SPREADSHEET_TOO_LARGE
    )
    await writer.addRow(['x'.repeat(32_767)])
    await writer.close()
    await assert.rejects(() => writer.addRow(['late']), E_SPREADSHEET_WRITER_STATE)
    const rows = await open(writer.toBuffer()).toArray()
    assert.lengthOf(rows, 1)
    assert.equal(rows[0].rowNumber, 2)
    assert.lengthOf(rows[0].data.name, 32_767)
  })

  test('a rejected first keyed row does not fix inferred headers', async ({ assert }) => {
    const chunks: Buffer[] = []
    const sink = new Writable({
      write(chunk, _encoding, callback) {
        chunks.push(Buffer.from(chunk))
        callback()
      },
    })
    const writer = SimpleSpreadsheetWriter.toWritable(sink, {
      driver,
      formulaHandling: 'reject',
      headerStyle: { bold: true },
    })
    await assert.rejects(() => writer.addRow({ name: '=1' }), E_SPREADSHEET_FORMULA)
    assert.equal(Buffer.concat(chunks).length, 0)
    await writer.addRow({ name: 'Ada', email: 'ada@example.com' })
    await writer.close()

    const reader = open(Buffer.concat(chunks))
    assert.deepEqual(await reader.getHeaders(), ['name', 'email'])
    const [row] = await reader.toArray()
    assert.deepEqual({ ...row.data }, { name: 'Ada', email: 'ada@example.com' })
  })

  test('writes several sheets to a file', async ({ assert, fs }) => {
    const path = join(fs.basePath, 'export.xlsx')
    await fs.mkdir('.')
    const writer = SimpleSpreadsheetWriter.toFile(path, { driver, sheetName: "'A/B' & [C]'" })
    await writer.addRow({ name: 'Ada' })
    await writer.addNewSheet(`${'n'.repeat(30)}😀`)
    await writer.addHeader(['id', 'text'])
    // Enough rows for several separately compressed pieces.
    for (let id = 0; id < 3000; id += 1) await writer.addRow([id, `row ${id} ${id * 7919}`])
    assert.equal(writer.getNumberOfRows(), 3001)
    await writer.addNewSheet('History')
    await writer.close()

    const reader = SimpleSpreadsheetReader.fromFile(path, { driver })
    assert.deepEqual(await reader.getSheetNames(), ["A_B' & _C_", 'n'.repeat(30), 'History_'])
    const [first] = await reader.toArray()
    assert.equal(first.data.name, 'Ada')
    const rows = await reader.fromSheet(2).toArray()
    assert.lengthOf(rows, 3000)
    assert.deepEqual({ ...rows[2999].data }, { id: '2999', text: `row 2999 ${2999 * 7919}` })
    assert.deepEqual(await reader.fromSheet(3).toArray(), [])
  })

  test('keeps a first row on its sheet when addNewSheet() is not awaited after it', async ({
    assert,
  }) => {
    const writer = toMemory({ sheetName: 'A' })
    await Promise.all([writer.addRow({ name: 'Ada' }), writer.addNewSheet('B')])
    await writer.close()
    const rows = await open(writer.toBuffer()).fromSheetName('A').toArray()
    assert.equal(rows[0].data.name, 'Ada')
  })

  test('close() fails when the stream ended before the workbook was complete', async ({
    assert,
  }) => {
    const sink = new Writable({ write: (_chunk, _encoding, done) => done() })
    const writer = SimpleSpreadsheetWriter.toWritable(sink, { driver })
    await writer.addRow(['a'])
    await new Promise<void>((resolve) => void sink.end(resolve))
    await assert.rejects(() => writer.close(), E_SPREADSHEET_WRITER_STATE)
  })

  test('close() waits for a write that is still draining', async ({ assert }) => {
    const chunks: Buffer[] = []
    const slow = new Writable({
      highWaterMark: 1,
      write(chunk, _encoding, done) {
        assert.isNotEmpty(chunk)
        chunks.push(chunk)
        setImmediate(done)
      },
    })
    const writer = SimpleSpreadsheetWriter.toWritable(slow, { driver })
    const pending = writer.addRow({ name: 'Ada' })
    await writer.close()
    await pending
    const [row] = await open(Buffer.concat(chunks)).toArray()
    assert.equal(row.data.name, 'Ada')
  })

  test('a failed ending never passes for a complete file', async ({ assert }) => {
    const broken = {
      ...csvDriver,
      createEncoder: () => ({
        writeRow: () => 'row',
        finish(): string {
          throw new Error('no ending')
        },
      }),
    }
    const memory = SimpleSpreadsheetWriter.toMemory({ driver: broken })
    await memory.addRow(['a'])
    await assert.rejects(() => memory.close(), 'no ending')
    assert.throws(() => memory.toBuffer(), E_SPREADSHEET_WRITER_STATE)

    const sink = new Writable({ write: (_chunk, _encoding, done) => done() })
    const streaming = SimpleSpreadsheetWriter.toWritable(sink, { driver: broken })
    await assert.rejects(() => streaming.close(), 'no ending')
    assert.isTrue(sink.destroyed)
    assert.equal(sink.listenerCount('finish'), 0)
  })

  test('stops taking rows once the download is abandoned', async ({ assert }) => {
    let produced = 0
    let isCleanedUp = false
    async function* rows() {
      try {
        for (;;) {
          await new Promise((resolve) => setImmediate(resolve))
          produced += 1
          yield [produced]
        }
      } finally {
        isCleanedUp = true
      }
    }
    const stream = SimpleSpreadsheetWriter.toReadable(rows(), { driver })
    stream.on('data', () => {})
    await once(stream, 'data')
    // Leave while rows are being collected for the next piece.
    while (produced < 20) await new Promise((resolve) => setImmediate(resolve))
    const atDestroy = produced
    stream.destroy()
    // The stream closes only once the row source has been released.
    if (!stream.closed) await once(stream, 'close')
    assert.isTrue(isCleanedUp)
    assert.isAtMost(produced - atDestroy, 1)
  })

  test('refuses unusable sheet names', async ({ assert, fs }) => {
    assert.throws(() => toMemory({ sheetName: "''" }), InvalidArgumentsException)
    const writer = toMemory({ sheetName: " 'Data' " })
    await assert.rejects(() => writer.addNewSheet('data'), InvalidArgumentsException)
    await assert.rejects(() => writer.addNewSheet(' '), InvalidArgumentsException)
    await writer.close()
    assert.deepEqual(await open(writer.toBuffer()).getSheetNames(), ['Data'])

    const csv = SimpleSpreadsheetWriter.toMemory()
    await assert.rejects(() => csv.addNewSheet('x'), InvalidArgumentsException)
    // Invalid options must not truncate an existing file.
    await fs.create('kept.csv', 'kept')
    const path = join(fs.basePath, 'kept.csv')
    assert.throws(
      () => SimpleSpreadsheetWriter.toFile(path, { sheetName: 'x' }),
      InvalidArgumentsException
    )
    assert.equal(await readFile(path, 'utf8'), 'kept')
  })

  test('guards toString() and toBuffer()', async ({ assert, fs }) => {
    const writer = toMemory()
    await writer.addRow(['a'])
    assert.throws(() => writer.toBuffer(), E_SPREADSHEET_WRITER_STATE)
    await writer.close()
    await writer.close()
    assert.throws(() => writer.toString(), E_SPREADSHEET_WRITER_STATE)
    assert.lengthOf(await open(writer.toBuffer()).noHeaderRow().toArray(), 1)

    await fs.mkdir('.')
    const file = SimpleSpreadsheetWriter.toFile(join(fs.basePath, 'a.xlsx'), { driver })
    assert.throws(() => file.toBuffer(), E_SPREADSHEET_WRITER_STATE)
    await file.close()
  })

  test('streams downloads with the .xlsx type and filename', async ({ assert }) => {
    const headers: Record<string, string> = {}
    let streamed: Readable | undefined
    const response = {
      header: (key: string, value: string) => (headers[key] = value),
      stream: (stream: Readable) => (streamed = stream),
    }
    async function* rows() {
      for (let id = 0; id < 3000; id += 1) yield { id, name: `Client ${id}` }
    }
    SimpleSpreadsheetWriter.streamDownload(response, '../Client list', rows(), {
      driver,
      headers: ['id', 'name'],
      sheetName: 'Clients',
    })
    assert.equal(headers['Content-Disposition'], 'attachment; filename="Client_list.xlsx"')
    assert.equal(
      headers['Content-Type'],
      'application/vnd.openxmlformats-officedocument.spreadsheetml.sheet'
    )
    const reader = open(await buffer(streamed!))
    assert.deepEqual(await reader.getSheetNames(), ['Clients'])
    assert.lengthOf(await reader.toArray(), 3000)
  })

  test('writes identical bytes for identical rows', async ({ assert }) => {
    const write = () => buffer(SimpleSpreadsheetWriter.toReadable([['a', 1]], { driver }))
    assert.deepEqual(await write(), await write())
  })

  test('supports noHeaderRow() across sheets, nameCurrentSheet() and Symbol.asyncDispose', async ({
    assert,
    fs,
  }) => {
    const writer = toMemory().noHeaderRow().nameCurrentSheet('Clients')
    await writer.addRow({ name: 'Ada', role: 'Admin' })
    await writer.addRow({ role: 'User', name: 'Grace' })
    // Renaming the active sheet again (including changing case) succeeds.
    writer.nameCurrentSheet('clients')
    await writer.addNewSheet('Contacts')
    writer.nameCurrentSheet('People')
    await writer.addRow({ email: 'ops@acme.example', phone: '123' })
    await writer.addRow({ phone: '456', email: 'info@acme.example' })
    // Rejects renaming to another existing sheet's name (case-insensitively) and invalid names.
    assert.throws(() => writer.nameCurrentSheet('CLIENTS'), InvalidArgumentsException)
    assert.throws(() => writer.nameCurrentSheet('   '), InvalidArgumentsException)
    await writer.close()

    assert.throws(() => writer.nameCurrentSheet('Late'), E_SPREADSHEET_WRITER_STATE)

    const reader = open(writer.toBuffer())
    assert.deepEqual(await reader.getSheetNames(), ['clients', 'People'])
    const firstSheet = await open(writer.toBuffer())
      .fromSheetName('clients')
      .noHeaderRow()
      .toArray()
    assert.deepEqual(
      firstSheet.map((row) => [row.data['0'], row.data['1']]),
      [
        ['Ada', 'Admin'],
        ['Grace', 'User'],
      ]
    )
    const secondSheet = await open(writer.toBuffer())
      .fromSheetName('People')
      .noHeaderRow()
      .toArray()
    assert.deepEqual(
      secondSheet.map((row) => [row.data['0'], row.data['1']]),
      [
        ['ops@acme.example', '123'],
        ['info@acme.example', '456'],
      ]
    )

    // Concurrent nameCurrentSheet() while a write is draining throws E_SPREADSHEET_WRITER_STATE.
    const slow = new Writable({
      highWaterMark: 1,
      write(_chunk, _encoding, done) {
        setImmediate(done)
      },
    })
    const concurrent = SimpleSpreadsheetWriter.toWritable(slow, { driver })
    const bigRow = ['x'.repeat(20_000), 'y'.repeat(20_000), 'z'.repeat(20_000), 'w'.repeat(20_000)]
    const pending = concurrent.addRow(bigRow)
    assert.throws(() => concurrent.nameCurrentSheet('Busy'), E_SPREADSHEET_WRITER_STATE)
    await pending
    await concurrent.close()

    // await using (Symbol.asyncDispose) finalizes an .xlsx file cleanly.
    await fs.mkdir('.')
    const path = join(fs.basePath, 'disposed.xlsx')
    {
      await using fileWriter = SimpleSpreadsheetWriter.toFile(path, { driver }).nameCurrentSheet(
        'Export'
      )
      await fileWriter.addRow({ name: 'Ada' })
    }
    const readBack = open(await readFile(path))
    assert.deepEqual(await readBack.getSheetNames(), ['Export'])
    const disposedRows = await readBack.toArray()
    assert.deepEqual(
      disposedRows.map((r) => r.data.name),
      ['Ada']
    )
  })

  test('writes native Date cells as Excel serials with ISO round-trip and rejects invalid or out-of-range dates', async ({
    assert,
  }) => {
    const writer = toMemory()
    await writer.addHeader(['label', 'value'])
    await writer.addRow(['leap', new Date('2024-02-29T00:00:00.000Z')])
    await writer.addRow(['timestamp', new Date('2024-02-29T13:45:00.000Z')])
    await writer.addRow(['first', new Date('1900-01-01T00:00:00.000Z')])
    await writer.addRow(['pre-bug', new Date('1900-02-28T00:00:00.000Z')])
    await writer.addRow(['post-bug', new Date('1900-03-01T00:00:00.000Z')])
    await writer.addRow(['last', new Date('9999-12-31T00:00:00.000Z')])

    // Invalid and out-of-range dates throw InvalidArgumentsException without corrupting the workbook.
    await assert.rejects(
      () => writer.addRow(['bad', new Date('not-a-date')]),
      InvalidArgumentsException
    )
    await assert.rejects(
      () => writer.addRow(['too-early', new Date('1899-12-31T00:00:00.000Z')]),
      InvalidArgumentsException
    )
    await assert.rejects(
      () => writer.addRow(['too-late', new Date(Date.UTC(10_000, 0, 1))]),
      InvalidArgumentsException
    )
    await writer.close()

    const bytes = writer.toBuffer()
    const rows = await open(bytes).toArray()
    assert.deepEqual(
      rows.map((r) => [r.data.label, r.data.value]),
      [
        ['leap', '2024-02-29'],
        ['timestamp', '2024-02-29T13:45:00'],
        ['first', '1900-01-01'],
        ['pre-bug', '1900-02-28'],
        ['post-bug', '1900-03-01'],
        ['last', '9999-12-31'],
      ]
    )

    const sheetXml = await part(bytes, 'xl/worksheets/sheet1.xml')
    assert.include(sheetXml, '<c r="B4" s="1"><v>1</v></c>')
    assert.include(sheetXml, '<c r="B5" s="1"><v>59</v></c>')
    assert.include(sheetXml, '<c r="B6" s="1"><v>61</v></c>')
    const stylesXml = await part(bytes, 'xl/styles.xml')
    assert.include(stylesXml, 'formatCode="yyyy-mm-dd"')
    assert.include(stylesXml, 'formatCode="yyyy-mm-dd hh:mm:ss"')
  })

  test('omits xl/styles.xml when unstyled and emits ECMA-376 styles, column widths and freeze panes when configured', async ({
    assert,
  }) => {
    // Plain unstyled workbook (even with empty {} style) omits xl/styles.xml completely.
    const plain = toMemory({ headerStyle: {} })
    await plain.addHeader(['name'])
    await plain.addRow(['Ada'], { style: {} })
    await plain.close()
    const plainArchive = new ZipArchive(plain.toBuffer(), resolveSpreadsheetLimits())
    assert.isFalse(plainArchive.has('xl/styles.xml'))
    assert.notInclude(await part(plain.toBuffer(), '[Content_Types].xml'), 'styles.xml')

    // Full styled multi-sheet workbook with freeze panes, column widths (array & map), dates, and row styles.
    const writer = toMemory({
      sheetName: 'Orders',
      freezeHeaderRow: true,
      columnWidths: [24, undefined, 18],
    }).setHeaderStyle({
      bold: true,
      italic: true,
      fontColor: '#ffffff',
      backgroundColor: '1E293B',
      align: 'center',
      wrapText: true,
    })

    await writer.addHeader(['customer', 'amount', 'ordered_at', 'notes'])
    await writer.addRows(
      [
        ['Ada', 1234.5, new Date('2024-02-29T00:00:00.000Z'), null],
        ['Grace', 99.95, new Date('2024-02-29T13:45:00.000Z'), 'VIP'],
      ],
      {
        style: {
          backgroundColor: '#F8FAFC',
          align: 'right',
        },
      }
    )
    // Explicit custom numFmt on a styled number row and boolean cell.
    await writer.addRow(['Total', 1334.45, true, 'done'], {
      style: { bold: true, numFmt: '#,##0.00' },
    })

    // Second sheet with 1-based columnWidths map, no freeze pane, and its own headerStyle.
    await writer.addNewSheet('Summary', {
      columnWidths: { 3: 15, 1: 30 },
      freezeHeaderRow: false,
      headerStyle: { bold: true, fontColor: '#0F172A' },
    })
    await writer.addRow({ metric: 'Count', value: 2, active: true })
    await writer.close()

    const bytes = writer.toBuffer()
    const sheet1 = await part(bytes, 'xl/worksheets/sheet1.xml')
    const sheet2 = await part(bytes, 'xl/worksheets/sheet2.xml')
    const stylesXml = await part(bytes, 'xl/styles.xml')
    const relsXml = await part(bytes, 'xl/_rels/workbook.xml.rels')
    const contentTypesXml = await part(bytes, '[Content_Types].xml')

    // ECMA-376 worksheet element order: <sheetViews> -> <cols> -> <sheetData>.
    const viewsIndex = sheet1.indexOf('<sheetViews>')
    const colsIndex = sheet1.indexOf('<cols>')
    const dataIndex = sheet1.indexOf('<sheetData>')
    assert.isAbove(viewsIndex, 0)
    assert.isAbove(colsIndex, viewsIndex)
    assert.isAbove(dataIndex, colsIndex)
    assert.include(
      sheet1,
      '<pane ySplit="1" topLeftCell="A2" activePane="bottomLeft" state="frozen"/>'
    )
    assert.include(
      sheet1,
      '<cols><col min="1" max="1" width="24" customWidth="1"/><col min="3" max="3" width="18" customWidth="1"/></cols>'
    )
    // Sheet 2 sorts 1-based columnWidths ascending and omits <sheetViews>.
    assert.notInclude(sheet2, '<sheetViews>')
    assert.include(
      sheet2,
      '<cols><col min="1" max="1" width="30" customWidth="1"/><col min="3" max="3" width="15" customWidth="1"/></cols>'
    )

    // OOXML styles invariants: required none & gray125 fills at indices 0 and 1, ARGB colors, XML relationships.
    assert.include(
      stylesXml,
      '<fill><patternFill patternType="none"/></fill><fill><patternFill patternType="gray125"/></fill>'
    )
    assert.include(stylesXml, '<color rgb="FFFFFFFF"/>')
    assert.include(stylesXml, '<fgColor rgb="FF1E293B"/>')
    assert.include(stylesXml, '<fgColor rgb="FFF8FAFC"/>')
    assert.include(stylesXml, 'formatCode="#,##0.00"')
    assert.include(stylesXml, 'horizontal="center" wrapText="1"')
    assert.include(relsXml, 'Target="styles.xml"')
    assert.include(contentTypesXml, 'PartName="/xl/styles.xml"')

    // Styled Date cells and empty cells round-trip cleanly through SimpleSpreadsheetReader!
    const sheet1Rows = await open(bytes).fromSheetName('Orders').toArray()
    assert.equal(sheet1Rows.length, 3)
    assert.equal(sheet1Rows[0].data.customer, 'Ada')
    assert.equal(sheet1Rows[0].data.ordered_at, '2024-02-29')
    assert.equal(sheet1Rows[0].data.notes, '')
    assert.equal(sheet1Rows[1].data.ordered_at, '2024-02-29T13:45:00')
    assert.equal(sheet1Rows[2].data.ordered_at, 'true')

    // toReadable() honours headerStyle, columnWidths, and freezeHeaderRow.
    const streamed = await buffer(
      SimpleSpreadsheetWriter.toReadable(
        [{ name: 'Ada', when: new Date('2024-02-29T00:00:00Z') }],
        {
          driver,
          freezeHeaderRow: true,
          columnWidths: [20, 20],
          headerStyle: { bold: true },
        }
      )
    )
    const streamedSheet = await part(streamed, 'xl/worksheets/sheet1.xml')
    assert.include(streamedSheet, 'state="frozen"')
    assert.include(streamedSheet, '<c r="A1" t="inlineStr" s="1">')
    const streamedRows = await open(streamed).toArray()
    assert.equal(streamedRows[0].data.when, '2024-02-29')
  })

  test('deduplicates styles, enforces the style cap and validates style and layout inputs', async ({
    assert,
  }) => {
    // Identical styles across many rows deduplicate to a single <xf> entry.
    const dedup = toMemory()
    for (let i = 0; i < 20; i += 1) {
      await dedup.addRow([i], { style: { bold: true, backgroundColor: '#EEEEEE' } })
    }
    await dedup.close()
    const dedupStyles = await part(dedup.toBuffer(), 'xl/styles.xml')
    assert.include(dedupStyles, '<cellXfs count="2">')

    // Exceeding the 1,024 distinct style cap throws E_SPREADSHEET_TOO_LARGE without leaking unused entries.
    const capped = toMemory()
    for (let i = 0; i < 1_023; i += 1) {
      const hex = i.toString(16).padStart(6, '0')
      await capped.addRow([i], { style: { fontColor: hex } })
    }
    // Reusing an already-registered style at the cap still succeeds, while a new style is refused atomically.
    await capped.addRow([9999], { style: { fontColor: '000000' } })
    await assert.rejects(
      () => capped.addRow([1024], { style: { fontColor: 'FFFFFF', backgroundColor: '123456' } }),
      E_SPREADSHEET_TOO_LARGE
    )
    await capped.close()
    const cappedStyles = await part(capped.toBuffer(), 'xl/styles.xml')
    assert.include(cappedStyles, '<cellXfs count="1024">')
    assert.include(cappedStyles, '<fonts count="1024">')
    assert.include(cappedStyles, '<fills count="2">')
    assert.notInclude(cappedStyles, 'FF123456')

    // Style validation errors.
    for (const badStyle of [
      null,
      [],
      { bold: 'yes' },
      { italic: 1 },
      { wrapText: 'true' },
      { fontColor: 123 },
      { fontColor: '#FFF' },
      { backgroundColor: 'ZZZZZZ' },
      { align: 'justify' },
      { numFmt: '' },
      { numFmt: 'a\0b' },
      { numFmt: 'a'.repeat(257) },
    ]) {
      assert.throws(() => toMemory({ headerStyle: badStyle as never }), InvalidArgumentsException)
    }

    // Column width & freezeHeaderRow validation errors.
    for (const badWidths of [
      null,
      'wide',
      [0],
      [256],
      [Number.NaN],
      { 0: 10 },
      { '-1': 10 },
      { 16385: 10 },
      { 1: 0 },
      { 1: 300 },
    ]) {
      assert.throws(() => toMemory({ columnWidths: badWidths as never }), InvalidArgumentsException)
    }
    assert.throws(
      () => toMemory({ columnWidths: Object.assign([], { 16384: 20 }) }),
      InvalidArgumentsException
    )
    assert.throws(() => toMemory({ freezeHeaderRow: 'yes' as never }), InvalidArgumentsException)

    // setHeaderStyle() and noHeaderRow() lifecycle guards.
    const started = toMemory()
    await started.addHeader(['a'])
    assert.throws(() => started.setHeaderStyle({ bold: true }), E_SPREADSHEET_WRITER_STATE)
    await started.close()
    assert.throws(() => started.setHeaderStyle({ bold: true }), E_SPREADSHEET_WRITER_STATE)

    assert.throws(
      () => toMemory().noHeaderRow().setHeaderStyle({ bold: true }),
      E_SPREADSHEET_WRITER_STATE
    )
    assert.throws(
      () => toMemory().setHeaderStyle({ bold: true }).noHeaderRow(),
      E_SPREADSHEET_WRITER_STATE
    )
    assert.throws(
      () => toMemory({ headerStyle: { bold: true } }).noHeaderRow(),
      E_SPREADSHEET_WRITER_STATE
    )
    const noHeaderSheet = toMemory().noHeaderRow()
    await assert.rejects(
      () => noHeaderSheet.addNewSheet('Next', { headerStyle: { bold: true } }),
      E_SPREADSHEET_WRITER_STATE
    )
    await noHeaderSheet.close()
    assert.throws(
      () =>
        SimpleSpreadsheetWriter.toReadable([], {
          driver,
          noHeaderRow: true,
          headerStyle: { bold: true },
        }),
      InvalidArgumentsException
    )

    // addNewSheet() resets headerStyle instead of inheriting the previous sheet's headerStyle.
    const resetSheetStyle = toMemory({ headerStyle: { bold: true } })
    await resetSheetStyle.addHeader(['a'])
    await resetSheetStyle.addNewSheet('PlainSheet')
    await resetSheetStyle.addHeader(['b'])
    await resetSheetStyle.close()
    const resetSheet2 = await part(resetSheetStyle.toBuffer(), 'xl/worksheets/sheet2.xml')
    assert.include(resetSheet2, '<c r="A1" t="inlineStr">')
    assert.notInclude(resetSheet2, 's="1"')

    // Mixed Date + text row atomicity: hitting the style cap or a cell error leaves xl/styles.xml unchanged.
    const mixedCap = toMemory()
    for (let i = 0; i < 1_022; i += 1) {
      const hex = i.toString(16).padStart(6, '0')
      await mixedCap.addRow([i], { style: { fontColor: hex } })
    }
    // 1,023 styles registered (1 default + 1,022); this mixed row needs 2 new styles (base + date), exceeding 1,024.
    await assert.rejects(
      () =>
        mixedCap.addRow(['text', new Date('2024-02-29T00:00:00Z')], {
          style: { fontColor: 'FFFFFF', backgroundColor: 'ABCDEF' },
        }),
      E_SPREADSHEET_TOO_LARGE
    )
    await mixedCap.close()
    const mixedCapStyles = await part(mixedCap.toBuffer(), 'xl/styles.xml')
    assert.include(mixedCapStyles, '<cellXfs count="1023">')
    assert.notInclude(mixedCapStyles, 'FFABCDEF')

    const failedMidRow = toMemory()
    await assert.rejects(
      () =>
        failedMidRow.addRow([new Date('2024-02-29T00:00:00Z'), 'bad\0cell'], {
          style: { bold: true, backgroundColor: '#123456' },
        }),
      InvalidArgumentsException
    )
    await failedMidRow.addRow(['clean'])
    await failedMidRow.close()
    const failedMidRowArchive = new ZipArchive(failedMidRow.toBuffer(), resolveSpreadsheetLimits())
    assert.isFalse(failedMidRowArchive.has('xl/styles.xml'))

    // Custom sheet driver without supportsStyling rejects layout options on addNewSheet().
    const unstyledSheetDriver = {
      ...csvDriver,
      createEncoder: () => ({
        writeRow: () => '',
        addSheet: () => '',
      }),
    }
    const customSheetWriter = SimpleSpreadsheetWriter.toMemory({ driver: unstyledSheetDriver })
    await assert.rejects(
      () => customSheetWriter.addNewSheet('Next', { freezeHeaderRow: true }),
      InvalidArgumentsException
    )
  })
})
