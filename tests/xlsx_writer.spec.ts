import { once } from 'node:events'
import { readFile } from 'node:fs/promises'
import { join } from 'node:path'
import { type Readable, Writable } from 'node:stream'
import { buffer } from 'node:stream/consumers'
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
})
