import { once } from 'node:events'
import { createServer } from 'node:http'
import { readFile } from 'node:fs/promises'
import { join } from 'node:path'
import { Writable } from 'node:stream'
import { test } from '@japa/runner'
import { InvalidArgumentsException } from '@adonisjs/core/exceptions'
import { HttpContextFactory, ResponseFactory } from '@adonisjs/core/factories/http'
import {
  E_SPREADSHEET_FORMULA,
  E_SPREADSHEET_WRITER_STATE,
  SimpleSpreadsheetWriter,
  formatCsvCell,
  formatCsvRow,
} from '../index.ts'

test.group('SimpleSpreadsheetWriter & streaming downloads', () => {
  test('formatCsvCell and formatCsvRow honour escape, reject and allow formula handling', ({
    assert,
  }) => {
    assert.equal(formatCsvCell('=1+1'), "'=1+1")
    assert.equal(formatCsvCell('=1+1', { formulaHandling: 'allow' }), '=1+1')
    assert.equal(formatCsvCell('a, "b"'), '"a, ""b"""')
    assert.equal(formatCsvCell(null), '')
    assert.equal(formatCsvCell(undefined), '')
    assert.equal(formatCsvCell(42), '42')
    assert.equal(formatCsvRow(['Ada', '=SUM(A1)']), "Ada,'=SUM(A1)")

    try {
      formatCsvCell('=1+1', { formulaHandling: 'reject', rowNumber: 3, column: 'formula' })
      assert.fail('Expected E_SPREADSHEET_FORMULA')
    } catch (error) {
      assert.instanceOf(error, E_SPREADSHEET_FORMULA)
      assert.equal((error as InstanceType<typeof E_SPREADSHEET_FORMULA>).rowNumber, 3)
      assert.equal((error as InstanceType<typeof E_SPREADSHEET_FORMULA>).column, 'formula')
    }

    assert.throws(
      () => formatCsvRow(['ok', '+cmd'], { formulaHandling: 'reject' }),
      E_SPREADSHEET_FORMULA
    )
    assert.throws(() => formatCsvCell('a', { delimiter: '::' }), InvalidArgumentsException)
    assert.throws(() => formatCsvRow(['a'], { delimiter: '\n' }), InvalidArgumentsException)
  })

  test('overlapping addRow() calls never write a second header row', async ({ assert }) => {
    const writer = SimpleSpreadsheetWriter.toMemory({ bom: false })
    await Promise.all([1, 2, 3].map((a) => writer.addRow({ a })))
    assert.equal(writer.toString(), 'a\r\n1\r\n2\r\n3\r\n')

    // A sink that has to drain keeps the header and its first row together too.
    let output = ''
    const slow = new Writable({
      highWaterMark: 1,
      write(chunk, _encoding, done) {
        output += chunk
        setImmediate(done)
      },
    })
    const streaming = SimpleSpreadsheetWriter.toWritable(slow, { bom: false })
    const results = await Promise.allSettled([1, 2].map((a) => streaming.addRow({ a })))
    assert.equal(results[0].status, 'fulfilled')
    assert.instanceOf((results[1] as PromiseRejectedResult).reason, E_SPREADSHEET_WRITER_STATE)
    await streaming.close()
    assert.equal(output, 'a\r\n1\r\n')
  })

  test('writes memory CSV with BOM, formula escaping, prototype safety and strict lifecycle guards', async ({
    assert,
  }) => {
    const writer = SimpleSpreadsheetWriter.toMemory()
    await writer.addRow({ name: 'Ada', toString: 'literal' })
    await writer.addRow({ name: '=1+1' }) // toString is missing -> must NOT leak Object.prototype.toString!
    await writer.addRows([['Grace', 'ok']])
    assert.equal(writer.getNumberOfRows(), 3)
    await writer.close()
    await writer.close() // idempotent

    const text = writer.toString()
    assert.isTrue(text.startsWith('\uFEFF'))
    assert.equal(text, "\uFEFFname,toString\r\nAda,literal\r\n'=1+1,\r\nGrace,ok\r\n")
    assert.equal(writer.toBuffer().toString('utf8'), text)

    // Closed writer refuses further writes.
    await assert.rejects(() => writer.addRow(['late']), E_SPREADSHEET_WRITER_STATE)

    // addHeader after row throws E_SPREADSHEET_WRITER_STATE.
    const writer2 = SimpleSpreadsheetWriter.toMemory({ bom: false, lineEnding: '\n' })
    await writer2.addRow(['a', 'b'])
    await assert.rejects(() => writer2.addHeader(['x', 'y']), E_SPREADSHEET_WRITER_STATE)

    // formulaHandling: 'reject' rejects formula cells and formula headers.
    const strict = SimpleSpreadsheetWriter.toMemory({ formulaHandling: 'reject' })
    await assert.rejects(() => strict.addHeader(['=bad']), E_SPREADSHEET_FORMULA)
    await assert.rejects(() => strict.addRow(['=bad']), E_SPREADSHEET_FORMULA)
  })

  test('toFile writes files cleanly and surfaces ENOENT sink errors without unhandled crashes', async ({
    assert,
    fs,
  }) => {
    await fs.mkdir('.')
    const outPath = join(fs.basePath, 'export.csv')
    const writer = SimpleSpreadsheetWriter.toFile(outPath, { bom: false, lineEnding: '\n' })
    await writer.addHeader(['name', 'email'])
    await writer.addRow({ name: 'Ada', email: 'ada@example.com' })
    await writer.close()
    assert.equal(await readFile(outPath, 'utf8'), 'name,email\nAda,ada@example.com\n')
    assert.throws(() => writer.toString(), E_SPREADSHEET_WRITER_STATE)

    // Non-existent parent directory triggers async ENOENT on WriteStream.
    const broken = SimpleSpreadsheetWriter.toFile(join(fs.basePath, 'missing-dir', 'out.csv'))
    await assert.rejects(async () => {
      await broken.addRow(['hello'])
      await broken.close()
    }, /ENOENT/)
  })

  test('toWritable handles backpressure, concurrent-write rejection and premature sink close without hanging', async ({
    assert,
  }) => {
    const chunks: string[] = []
    let releaseWrite: (() => void) | null = null
    const slowSink = new Writable({
      highWaterMark: 4,
      write(chunk, _enc, cb) {
        chunks.push(chunk.toString('utf8'))
        releaseWrite = () => cb()
      },
    })

    const writer = SimpleSpreadsheetWriter.toWritable(slowSink, { bom: false, lineEnding: '\n' })
    const firstWrite = writer.addRow(['abcdefghij'])
    // Concurrent write while firstWrite awaits drain throws immediately.
    await assert.rejects(() => writer.addRow(['concurrent']), E_SPREADSHEET_WRITER_STATE)
    releaseWrite!()
    await firstWrite
    const closePromise = writer.close()
    // Second concurrent close awaits the same completion.
    const closePromise2 = writer.close()
    await Promise.all([closePromise, closePromise2])
    assert.equal(chunks.join(''), 'abcdefghij\n')

    // Premature destroy while awaiting drain rejects instead of hanging.
    const abortingSink = new Writable({
      highWaterMark: 4,
      write(_chunk, _enc, _cb) {
        setTimeout(() => abortingSink.destroy(), 10)
      },
    })
    const writer2 = SimpleSpreadsheetWriter.toWritable(abortingSink, { bom: false })
    await assert.rejects(() => writer2.addRow(['0123456789']), E_SPREADSHEET_WRITER_STATE)
    await assert.rejects(() => writer2.close(), E_SPREADSHEET_WRITER_STATE)

    // Writing to already-destroyed stream rejects immediately.
    const dead = new Writable({
      write(_c, _e, cb) {
        cb()
      },
    })
    dead.destroy()
    const writer3 = SimpleSpreadsheetWriter.toWritable(dead)
    await assert.rejects(() => writer3.addRow(['x']), E_SPREADSHEET_WRITER_STATE)
  })

  test('streamDownload streams >128 KiB through real AdonisJS HttpContext and Node HTTP server without deadlocking', async ({
    assert,
  }) => {
    async function* largeRows() {
      for (let i = 0; i < 2000; i++) {
        yield {
          id: i + 1,
          name: `Client ${i + 1}`,
          payload: 'x'.repeat(80),
        }
      }
    }

    const server = createServer(async (req, res) => {
      const ctx = new HttpContextFactory()
        .merge({ response: new ResponseFactory().merge({ req, res }).create() })
        .create()
      SimpleSpreadsheetWriter.streamDownload(
        ctx.response,
        `../../${'a'.repeat(250)}\r\nX-Injected: yes`,
        largeRows(),
        { bom: true }
      )
      ctx.response.finish()
    })

    await new Promise<void>((resolve) => server.listen(0, '127.0.0.1', resolve))
    try {
      const address = server.address()
      assert.isObject(address)
      const port = (address as { port: number }).port
      const response = await fetch(`http://127.0.0.1:${port}/export`)
      assert.equal(response.status, 200)
      assert.equal(response.headers.get('content-type'), 'text/csv; charset=utf-8')
      assert.equal(response.headers.get('x-content-type-options'), 'nosniff')
      assert.equal(response.headers.get('cache-control'), 'no-store')
      const disposition = response.headers.get('content-disposition') ?? ''
      assert.isTrue(disposition.startsWith('attachment; filename="'))
      assert.isFalse(disposition.includes('\r'))
      assert.isFalse(disposition.includes('..'))
      const match = /filename="([^"]+)"/.exec(disposition)
      assert.isNotNull(match)
      assert.isAtMost(match![1].length, 200)
      assert.isTrue(match![1].endsWith('.csv'))

      // Fetch's response.text() strips UTF-8 BOM per WHATWG spec; read raw bytes to verify BOM.
      const body = Buffer.from(await response.arrayBuffer()).toString('utf8')
      assert.isAbove(Buffer.byteLength(body, 'utf8'), 128 * 1024)
      assert.isTrue(body.startsWith('\uFEFFid,name,payload\r\n'))
      assert.isTrue(body.includes('2000,Client 2000,'))
    } finally {
      await new Promise<void>((resolve) => server.close(() => resolve()))
    }
  })

  test('toReadable cleans up async generator when consumer aborts early and handles positional arrays', async ({
    assert,
  }) => {
    let cleanedUp = false
    async function* infiniteRows() {
      try {
        let n = 0
        while (true) {
          n += 1
          yield [n, `row-${n}`]
        }
      } finally {
        cleanedUp = true
      }
    }

    const stream = SimpleSpreadsheetWriter.toReadable(infiniteRows(), {
      headers: ['id', 'label'],
      bom: false,
      lineEnding: '\n',
    })
    const received: string[] = []
    const closed = once(stream, 'close')
    for await (const chunk of stream) {
      received.push(String(chunk))
      if (received.length >= 3) {
        stream.destroy()
        break
      }
    }
    await closed
    assert.isTrue(cleanedUp)
    assert.equal(received[0], 'id,label\n')

    // Fallback filename when sanitized name is empty.
    const headers: Record<string, string> = {}
    SimpleSpreadsheetWriter.streamDownload(
      {
        header(k, v) {
          headers[k] = v
        },
        stream(s) {
          s.destroy()
        },
      },
      '...',
      []
    )
    assert.equal(headers['Content-Disposition'], 'attachment; filename="export.csv"')
  })

  test('rejects invalid writer options with InvalidArgumentsException', ({ assert }) => {
    assert.throws(
      () => SimpleSpreadsheetWriter.toMemory({ lineEnding: '\r' as '\n' }),
      InvalidArgumentsException
    )
    assert.throws(
      () => SimpleSpreadsheetWriter.toMemory({ formulaHandling: 'bad' as 'escape' }),
      InvalidArgumentsException
    )
    assert.throws(() => SimpleSpreadsheetWriter.toFile('  '), InvalidArgumentsException)
    assert.throws(
      () => SimpleSpreadsheetWriter.toReadable([], { delimiter: '"' }),
      InvalidArgumentsException
    )
  })

  test('supports noHeaderRow() on writer, toReadable() and streamDownload()', async ({
    assert,
    fs,
  }) => {
    const memory = SimpleSpreadsheetWriter.toMemory({ bom: false, lineEnding: '\n' }).noHeaderRow()
    await memory.addRow({ name: 'Ada', email: 'ada@example.com' })
    await memory.addRow({ email: 'grace@example.com', name: 'Grace', extra: 'ignored' })
    await memory.addRow(['Linus', 'linus@example.com'])
    await memory.close()
    assert.equal(
      memory.toString(),
      'Ada,ada@example.com\nGrace,grace@example.com\nLinus,linus@example.com\n'
    )
    assert.equal(memory.getNumberOfRows(), 3)

    // Invalid state transitions for noHeaderRow() and addHeader().
    await assert.rejects(() => memory.addHeader(['a']), E_SPREADSHEET_WRITER_STATE)
    assert.throws(() => memory.noHeaderRow(), E_SPREADSHEET_WRITER_STATE)

    const started = SimpleSpreadsheetWriter.toMemory({ bom: false })
    await started.addRow(['a'])
    assert.throws(() => started.noHeaderRow(), E_SPREADSHEET_WRITER_STATE)

    const withNoHeader = SimpleSpreadsheetWriter.toMemory({ bom: false }).noHeaderRow()
    await assert.rejects(() => withNoHeader.addHeader(['a']), E_SPREADSHEET_WRITER_STATE)

    // A failed first keyed row under noHeaderRow() leaves writer state intact.
    const strict = SimpleSpreadsheetWriter.toMemory({
      bom: false,
      lineEnding: '\n',
      formulaHandling: 'reject',
    }).noHeaderRow()
    await assert.rejects(() => strict.addRow({ name: '=EVIL' }), E_SPREADSHEET_FORMULA)
    await strict.addRow({ email: 'ada@example.com', name: 'Ada' })
    await strict.close()
    assert.equal(strict.toString(), 'ada@example.com,Ada\n')

    // toFile + await using (Symbol.asyncDispose).
    await fs.mkdir('.')
    const filePath = join(fs.basePath, 'no-header.csv')
    {
      await using fileWriter = SimpleSpreadsheetWriter.toFile(filePath, {
        bom: false,
        lineEnding: '\n',
      }).noHeaderRow()
      await fileWriter.addRow({ name: 'Ada', role: 'Admin' })
    }
    assert.equal(await readFile(filePath, 'utf8'), 'Ada,Admin\n')

    // toReadable with noHeaderRow + explicit headers (column order only) and inferred order.
    const withExplicitOrder = SimpleSpreadsheetWriter.toReadable(
      [{ email: 'ada@example.com', name: 'Ada' }],
      { bom: false, lineEnding: '\n', headers: ['name', 'email'], noHeaderRow: true }
    )
    let explicitOutput = ''
    for await (const chunk of withExplicitOrder) explicitOutput += String(chunk)
    assert.equal(explicitOutput, 'Ada,ada@example.com\n')

    const withInferredOrder = SimpleSpreadsheetWriter.toReadable(
      [
        { name: 'Ada', email: 'ada@example.com' },
        { email: 'grace@example.com', name: 'Grace' },
      ],
      { bom: false, lineEnding: '\n', noHeaderRow: true }
    )
    let inferredOutput = ''
    for await (const chunk of withInferredOrder) inferredOutput += String(chunk)
    assert.equal(inferredOutput, 'Ada,ada@example.com\nGrace,grace@example.com\n')

    // streamDownload with noHeaderRow.
    const downloaded: string[] = []
    let capturedStream: NodeJS.ReadableStream | undefined
    SimpleSpreadsheetWriter.streamDownload(
      {
        header() {},
        stream(s) {
          capturedStream = s
        },
      },
      'raw.csv',
      [{ name: 'Ada' }],
      { bom: false, lineEnding: '\n', noHeaderRow: true }
    )
    for await (const chunk of capturedStream!) downloaded.push(String(chunk))
    assert.equal(downloaded.join(''), 'Ada\n')

    // nameCurrentSheet() throws InvalidArgumentsException on CSV writers.
    assert.throws(
      () => SimpleSpreadsheetWriter.toMemory().nameCurrentSheet('Sheet1'),
      InvalidArgumentsException
    )
  })

  test('a rejected first keyed CSV row does not fix inferred headers', async ({ assert }) => {
    const writer = SimpleSpreadsheetWriter.toMemory({
      bom: false,
      lineEnding: '\n',
      formulaHandling: 'reject',
    })
    await assert.rejects(() => writer.addRow({ name: '=EVIL' }), E_SPREADSHEET_FORMULA)
    await writer.addRow({ name: 'Ada', email: 'ada@example.com' })
    await writer.addRow({ name: 'Grace' })
    await writer.close()

    assert.equal(writer.toString(), 'name,email\nAda,ada@example.com\nGrace,\n')
  })

  test('writes Date cells as UTC ISO-8601 in CSV and rejects invalid Dates and .xlsx-only styling options', async ({
    assert,
  }) => {
    const date = new Date('2024-02-29T13:45:00.000Z')
    assert.equal(formatCsvCell(date), '2024-02-29T13:45:00.000Z')
    assert.equal(formatCsvRow(['Ada', date]), 'Ada,2024-02-29T13:45:00.000Z')
    assert.throws(() => formatCsvCell(new Date('invalid')), InvalidArgumentsException)

    const writer = SimpleSpreadsheetWriter.toMemory({ bom: false, lineEnding: '\n' })
    await writer.addRow({ name: 'Ada', createdAt: date })
    await assert.rejects(
      () => writer.addRow({ name: 'Bad', createdAt: new Date(Number.NaN) }),
      InvalidArgumentsException
    )
    await writer.close()
    assert.equal(writer.toString(), 'name,createdAt\nAda,2024-02-29T13:45:00.000Z\n')

    // Styling & sheet layout options are rejected on CSV writers just like sheetName.
    assert.throws(
      () => SimpleSpreadsheetWriter.toMemory({ columnWidths: [20] }),
      InvalidArgumentsException
    )
    assert.throws(
      () => SimpleSpreadsheetWriter.toMemory({ freezeHeaderRow: true }),
      InvalidArgumentsException
    )
    assert.throws(
      () => SimpleSpreadsheetWriter.toMemory({ headerStyle: { bold: true } }),
      InvalidArgumentsException
    )
    assert.throws(
      () => SimpleSpreadsheetWriter.toMemory().setHeaderStyle({ bold: true }),
      InvalidArgumentsException
    )
    await assert.rejects(
      () => SimpleSpreadsheetWriter.toMemory().addRow(['Ada'], { style: { bold: true } }),
      InvalidArgumentsException
    )
    await assert.rejects(
      () => SimpleSpreadsheetWriter.toMemory().addRows([], { style: { bold: true } }),
      InvalidArgumentsException
    )
  })
})
