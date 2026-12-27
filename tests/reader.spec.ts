import { join } from 'node:path'
import { test } from '@japa/runner'
import { InvalidArgumentsException } from '@adonisjs/core/exceptions'
import {
  E_SPREADSHEET_FORMULA,
  E_SPREADSHEET_HEADERS,
  E_SPREADSHEET_MALFORMED,
  E_SPREADSHEET_TOO_LARGE,
  SimpleSpreadsheetReader,
  applyFormulaHandling,
  escapeFormulaCell,
  hasFormulaPrefix,
  normalizeHeader,
  parseCsvText,
} from '../index.ts'

test.group('SimpleSpreadsheetReader & CSV parser', () => {
  test('parses BOM, CRLF, quoted newlines, escaped quotes and preserves quoted empty cells', async ({
    assert,
  }) => {
    const csv =
      '\uFEFF"Full Name",Notes\r\n' +
      '"Ada ""The First""","Line 1\r\nLine 2"\r\n' +
      '\r\n' +
      '"",""\r\n' +
      'Grace,Plain\r\n'

    const rows = await SimpleSpreadsheetReader.fromString(csv)
      .normalizeHeaders()
      .trimValues()
      .toArray()

    assert.equal(rows.length, 3)
    assert.deepEqual(rows[0], {
      rowNumber: 2,
      data: Object.assign(Object.create(null), {
        full_name: 'Ada "The First"',
        notes: 'Line 1\nLine 2',
      }),
    })
    assert.deepEqual(rows[1], {
      rowNumber: 5,
      data: Object.assign(Object.create(null), { full_name: '', notes: '' }),
    })
    assert.equal(rows[2].rowNumber, 6)
    assert.equal(rows[2].data.full_name, 'Grace')
  })

  test('handles multi-byte UTF-8, CRLF and escaped quotes split across chunk boundaries', async ({
    assert,
  }) => {
    const raw = Buffer.from('name,emoji\r\n"A""B","🚀 café"\r\n', 'utf8')
    async function* singleByteStream() {
      for (let i = 0; i < raw.length; i++) {
        yield raw.subarray(i, i + 1)
      }
    }

    const rows = await SimpleSpreadsheetReader.fromStream(singleByteStream()).toArray()
    assert.equal(rows.length, 1)
    assert.equal(rows[0].data.name, 'A"B')
    assert.equal(rows[0].data.emoji, '🚀 café')
  })

  test('flushes decoder when switching from byte chunks to string chunks', async ({ assert }) => {
    async function* mixedStream() {
      yield Buffer.from('name\nAda', 'utf8')
      yield '\nGrace\n'
    }
    const rows = await SimpleSpreadsheetReader.fromStream(mixedStream()).toArray()
    assert.deepEqual(
      rows.map((r) => r.data.name),
      ['Ada', 'Grace']
    )

    // Broken trailing UTF-8 before switching to string fails cleanly.
    async function* brokenMixedStream() {
      yield Uint8Array.from([0xe2, 0x82]) // incomplete 3-byte sequence
      yield 'oops'
    }
    await assert.rejects(
      () => SimpleSpreadsheetReader.fromStream(brokenMixedStream()).toArray(),
      /not valid UTF-8/
    )
  })

  test('rejects invalid UTF-8 bytes and trailing incomplete UTF-8 sequences', async ({
    assert,
  }) => {
    await assert.rejects(
      () => SimpleSpreadsheetReader.fromBuffer(Uint8Array.from([0xff, 0xfe])).toArray(),
      /not valid UTF-8/
    )
    await assert.rejects(
      () => SimpleSpreadsheetReader.fromBuffer(Uint8Array.from([0x61, 0xe2, 0x82])).toArray(),
      /not valid UTF-8/
    )
  })

  test('fromFile opens lazily so getHeaders followed by toArray succeeds without FD leaks', async ({
    assert,
    fs,
  }) => {
    await fs.create('clients.csv', 'Client Name,Email\nAcme,ops@acme.example\n')
    const filePath = join(fs.basePath, 'clients.csv')

    const reader = SimpleSpreadsheetReader.fromFile(filePath).normalizeHeaders()
    assert.deepEqual(await reader.getHeaders(), ['client_name', 'email'])
    const rows = await reader.toArray()
    assert.equal(rows.length, 1)
    assert.equal(rows[0].data.client_name, 'Acme')

    const fromMultipart = SimpleSpreadsheetReader.fromMultipartFile({ tmpPath: filePath })
    const multipartRows = await fromMultipart.toArray()
    assert.equal(multipartRows.length, 1)
    const fromGenericFile = await SimpleSpreadsheetReader.from({ tmpPath: filePath }).toArray()
    assert.equal(fromGenericFile.length, 1)
    const fromGenericBuffer = await SimpleSpreadsheetReader.from(Buffer.from('a\n1\n')).toArray()
    assert.equal(fromGenericBuffer.length, 1)
  })

  test('take(n) stops immediately without reading row n+1 and take(0) yields nothing', async ({
    assert,
  }) => {
    let pulledAfterSecond = false
    async function* guardedStream() {
      yield 'name\n'
      yield 'row1\n'
      yield 'row2\n'
      pulledAfterSecond = true
      throw new Error('Should not have pulled row 3')
    }

    const rows = await SimpleSpreadsheetReader.fromStream(guardedStream()).take(2).toArray()
    assert.equal(rows.length, 2)
    assert.isFalse(pulledAfterSecond)

    const zeroRows = await SimpleSpreadsheetReader.fromString('name\nAda\nGrace\n')
      .take(0)
      .toArray()
    assert.deepEqual(zeroRows, [])

    const noHeaderZero = await SimpleSpreadsheetReader.fromString('Ada\nGrace\n')
      .noHeaderRow()
      .take(0)
      .toArray()
    assert.deepEqual(noHeaderZero, [])
  })

  test('checks formula prefixes before trimming and catches control, newline and full-width triggers', async ({
    assert,
  }) => {
    for (const payload of [
      '=1+1',
      '+cmd',
      '-2+3',
      '@SUM(1,2)',
      '  =1+1',
      '\tfoo',
      '\rfoo',
      '\nfoo',
      '\u200B=1+1',
      '\u0000+1',
      '＝SUM(A1)',
      '＋1',
      '－1',
      '＠SUM',
    ]) {
      assert.isTrue(hasFormulaPrefix(payload), `Expected trigger for ${JSON.stringify(payload)}`)
      assert.equal(escapeFormulaCell(payload), `'${payload}`)
    }
    assert.isFalse(hasFormulaPrefix('  Acme Corp'))
    assert.equal(escapeFormulaCell('Acme Corp'), 'Acme Corp')

    // Raw leading tab must still be caught even when trimValues() is enabled!
    try {
      await SimpleSpreadsheetReader.fromString('name\n"\tfoo"\n')
        .trimValues()
        .formulaHandling('reject')
        .toArray()
      assert.fail('Expected formula exception')
    } catch (error) {
      assert.instanceOf(error, E_SPREADSHEET_FORMULA)
      assert.equal(
        (error as InstanceType<typeof E_SPREADSHEET_FORMULA>).code,
        'E_SPREADSHEET_FORMULA'
      )
      assert.equal((error as InstanceType<typeof E_SPREADSHEET_FORMULA>).status, 400)
      assert.equal((error as InstanceType<typeof E_SPREADSHEET_FORMULA>).rowNumber, 2)
      assert.equal((error as InstanceType<typeof E_SPREADSHEET_FORMULA>).column, 'name')
    }

    // Header formula check under reject and escape.
    await assert.rejects(
      () =>
        SimpleSpreadsheetReader.fromString('=evil,ok\n1,2\n')
          .formulaHandling('reject')
          .getHeaders(),
      /looks like a spreadsheet formula/
    )
    assert.deepEqual(
      await SimpleSpreadsheetReader.fromString('=evil,ok\n1,2\n')
        .formulaHandling('escape')
        .getHeaders(),
      ["'=evil", 'ok']
    )

    assert.equal(applyFormulaHandling('=1', 'allow', { rowNumber: 1, column: 'a' }), '=1')
  })

  test('rejects duplicate or colliding headers in both rows() and getHeaders()', async ({
    assert,
  }) => {
    const csv = 'Full Name,full_name\nAda,Grace\n'
    for (const run of [
      () => SimpleSpreadsheetReader.fromString(csv).normalizeHeaders().toArray(),
      () => SimpleSpreadsheetReader.fromString(csv).normalizeHeaders().getHeaders(),
    ]) {
      try {
        await run()
        assert.fail('Expected duplicate header exception')
      } catch (error) {
        assert.instanceOf(error, E_SPREADSHEET_HEADERS)
        assert.equal((error as InstanceType<typeof E_SPREADSHEET_HEADERS>).status, 400)
      }
    }

    // Blank header row throws E_SPREADSHEET_HEADERS.
    await assert.rejects(
      () => SimpleSpreadsheetReader.fromString('"",""\n1,2\n').toArray(),
      /missing a header row/
    )
    assert.deepEqual(await SimpleSpreadsheetReader.fromString('').getHeaders(), [])
  })

  test('uses null-prototype objects for prototype-sensitive headers', async ({ assert }) => {
    const protoKey = '__proto__'
    const csv = `${protoKey},constructor,toString\na,b,c\n`
    const rows = await SimpleSpreadsheetReader.fromString(csv).toArray()
    assert.equal(Object.getPrototypeOf(rows[0].data), null)
    assert.equal(rows[0].data[protoKey], 'a')
    assert.equal(rows[0].data['constructor'], 'b')
    assert.equal(rows[0].data['toString'], 'c')
    assert.deepEqual(({} as Record<string, unknown>).polluted, undefined)
  })

  test('supports noHeaderRow, skipHeaderRow, useHeaders, delimiter, skip, mapValues and rawRecords', async ({
    assert,
  }) => {
    const custom = await SimpleSpreadsheetReader.fromString('ign1;ign2\na;b\nc;d\ne;f\n')
      .delimiter(';')
      .skipHeaderRow()
      .useHeaders(['first', 'second'])
      .skip(1)
      .take(1)
      .mapValues((v, h) => `${h}:${v}`)
      .toArray()
    assert.equal(custom.length, 1)
    assert.equal(custom[0].data.first, 'first:c')
    assert.equal(custom[0].data.second, 'second:d')

    const headerless = await SimpleSpreadsheetReader.fromString('a,b\nc,d\n')
      .noHeaderRow()
      .toArray()
    assert.equal(headerless.length, 2)
    assert.equal(headerless[0].data['0'], 'a')

    const customHeadersOnly = await SimpleSpreadsheetReader.fromString('1,2\n')
      .normalizeHeaders()
      .useHeaders(['First Name', 'Email'])
      .getHeaders()
    assert.deepEqual(customHeadersOnly, ['first_name', 'email'])

    const rawRecords = []
    for await (const rec of SimpleSpreadsheetReader.fromString('a,b\n1,2\n').rawRecords()) {
      rawRecords.push(rec)
    }
    assert.equal(rawRecords.length, 2)
    assert.deepEqual(parseCsvText('a,b\n1,2\n'), rawRecords)
    assert.equal(normalizeHeader('  Job--Title  '), 'job_title')
  })

  test('enforces byte, row, column limits and syntax errors with exact codes and statuses', async ({
    assert,
  }) => {
    try {
      await SimpleSpreadsheetReader.fromString('a\n1234567890\n').limits({ maxBytes: 5 }).toArray()
      assert.fail('Expected too large')
    } catch (error) {
      assert.instanceOf(error, E_SPREADSHEET_TOO_LARGE)
      assert.equal((error as InstanceType<typeof E_SPREADSHEET_TOO_LARGE>).status, 413)
    }

    await assert.rejects(
      () =>
        SimpleSpreadsheetReader.fromBuffer(Buffer.from('a\n1234567890\n'))
          .limits({ maxBytes: 5 })
          .toArray(),
      /byte limit/
    )

    await assert.rejects(
      () => SimpleSpreadsheetReader.fromString('a\n1\n2\n3\n').limits({ maxRows: 2 }).toArray(),
      /row limit/
    )

    await assert.rejects(
      () =>
        SimpleSpreadsheetReader.fromString('a,b,c\n1,2,3\n').limits({ maxColumns: 2 }).toArray(),
      /column limit/
    )

    // Syntax errors: unclosed quote, quote inside unquoted cell, trailing chars after closing quote, ragged row.
    for (const malformed of ['a\n"unclosed', 'a\nfoo"bar\n', 'a\n"ok"extra\n', 'a,b\n1,2,3\n']) {
      try {
        await SimpleSpreadsheetReader.fromString(malformed).toArray()
        assert.fail(`Expected malformed error for ${malformed}`)
      } catch (error) {
        assert.instanceOf(error, E_SPREADSHEET_MALFORMED)
        assert.equal((error as InstanceType<typeof E_SPREADSHEET_MALFORMED>).status, 400)
      }
    }

    // Trailing whitespace after closing quote is accepted, and EOF right after closing quote works.
    assert.deepEqual(parseCsvText('"a"  ,"b"\n"1","2"'), [
      { rowNumber: 1, cells: ['a', 'b'] },
      { rowNumber: 2, cells: ['1', '2'] },
    ])
    // Standalone CR line endings work.
    assert.deepEqual(parseCsvText('a,b\r1,2\r'), [
      { rowNumber: 1, cells: ['a', 'b'] },
      { rowNumber: 2, cells: ['1', '2'] },
    ])
  })

  test('rejects embedded NUL bytes across strings, byte streams, quoted cells and chunk boundaries', async ({
    assert,
  }) => {
    // Unquoted string input
    try {
      parseCsvText('name,role\nAda,admin\nGrace,user\0\n')
      assert.fail('Expected E_SPREADSHEET_MALFORMED for NUL byte')
    } catch (error) {
      assert.instanceOf(error, E_SPREADSHEET_MALFORMED)
      assert.equal((error as InstanceType<typeof E_SPREADSHEET_MALFORMED>).status, 400)
      assert.equal((error as InstanceType<typeof E_SPREADSHEET_MALFORMED>).rowNumber, 3)
    }

    // Quoted cell containing a NUL byte
    try {
      await SimpleSpreadsheetReader.fromString('name\n"Ada\0Lovelace"\n').toArray()
      assert.fail('Expected E_SPREADSHEET_MALFORMED for quoted NUL byte')
    } catch (error) {
      assert.instanceOf(error, E_SPREADSHEET_MALFORMED)
      assert.equal((error as InstanceType<typeof E_SPREADSHEET_MALFORMED>).rowNumber, 2)
    }

    // Binary buffer (e.g. UTF-16BE without BOM)
    await assert.rejects(
      () =>
        SimpleSpreadsheetReader.fromBuffer(
          Uint8Array.from([0x00, 0x6e, 0x00, 0x61, 0x00, 0x6d, 0x00, 0x65])
        ).toArray(),
      /NUL byte/
    )

    // Byte stream with NUL byte isolated on a chunk boundary after CR
    async function* splitNulStream() {
      yield Buffer.from('name\r', 'utf8')
      yield Uint8Array.from([0x00])
      yield Buffer.from('Ada\n', 'utf8')
    }
    try {
      await SimpleSpreadsheetReader.fromStream(splitNulStream()).toArray()
      assert.fail('Expected E_SPREADSHEET_MALFORMED for chunk-boundary NUL byte')
    } catch (error) {
      assert.instanceOf(error, E_SPREADSHEET_MALFORMED)
      assert.equal((error as InstanceType<typeof E_SPREADSHEET_MALFORMED>).rowNumber, 2)
    }

    assert.throws(
      () => SimpleSpreadsheetReader.fromString('a').delimiter('\0'),
      InvalidArgumentsException
    )
  })

  test('rejects invalid developer options with InvalidArgumentsException', async ({ assert }) => {
    assert.throws(
      () => SimpleSpreadsheetReader.fromString('a').delimiter('::'),
      InvalidArgumentsException
    )
    assert.throws(
      () => SimpleSpreadsheetReader.fromString('a').delimiter('"'),
      InvalidArgumentsException
    )
    assert.throws(
      () => SimpleSpreadsheetReader.fromString('a').limits({ maxBytes: 0 }),
      InvalidArgumentsException
    )
    assert.throws(
      () => SimpleSpreadsheetReader.fromString('a').limits({ maxRows: -1 }),
      InvalidArgumentsException
    )
    assert.throws(
      () => SimpleSpreadsheetReader.fromString('a').limits({ maxColumns: Number.NaN }),
      InvalidArgumentsException
    )
    assert.throws(() => SimpleSpreadsheetReader.fromString('a').skip(-1), InvalidArgumentsException)
    assert.throws(
      () => SimpleSpreadsheetReader.fromString('a').take(Number.POSITIVE_INFINITY),
      InvalidArgumentsException
    )
    assert.throws(
      () => SimpleSpreadsheetReader.fromString('a').useHeaders(['a', 'a']),
      InvalidArgumentsException
    )
    assert.throws(() => SimpleSpreadsheetReader.fromFile(''), InvalidArgumentsException)
    assert.throws(
      () => SimpleSpreadsheetReader.fromString('a').formulaHandling('bogus' as 'allow'),
      InvalidArgumentsException
    )
    assert.throws(() => SimpleSpreadsheetReader.from({} as never), InvalidArgumentsException)
    assert.throws(() => SimpleSpreadsheetReader.fromString(123 as never), InvalidArgumentsException)
    assert.throws(
      () => SimpleSpreadsheetReader.fromBuffer('not-buf' as never),
      InvalidArgumentsException
    )
    assert.throws(
      () => SimpleSpreadsheetReader.fromStream('not-stream' as never),
      InvalidArgumentsException
    )
    assert.throws(
      () => SimpleSpreadsheetReader.fromMultipartFile('not-file' as never),
      InvalidArgumentsException
    )
    assert.throws(() => parseCsvText(123 as never), InvalidArgumentsException)

    await assert.rejects(
      () => SimpleSpreadsheetReader.fromMultipartFile({ clientName: 'a.csv' }).toArray(),
      E_SPREADSHEET_MALFORMED
    )
  })

  test('headerOnRow discards preamble rows, enforces missing/blank row errors and respects limits', async ({
    assert,
  }) => {
    const csv =
      'Monthly Report\n\nGenerated 2026-01-01\nFull Name,Email\nAda,ada@example.com\nGrace,grace@example.com\n'
    const reader = SimpleSpreadsheetReader.fromString(csv)
      .headerOnRow(4)
      .normalizeHeaders()
      .limits({ maxRows: 2 })

    assert.deepEqual(await reader.getHeaders(), ['full_name', 'email'])
    assert.deepEqual(await reader.getOriginalHeaders(), ['full_name', 'email'])
    const rows = await reader.toArray()
    assert.equal(rows.length, 2)
    assert.equal(rows[0].rowNumber, 5)
    assert.equal(rows[0].data.full_name, 'Ada')
    assert.equal(rows[1].rowNumber, 6)
    assert.equal(rows[1].data.full_name, 'Grace')

    // Constructor option + skip + take + skipHeaderRow + useHeaders.
    const skipped = await SimpleSpreadsheetReader.fromString(csv, { headerOnRow: 4 })
      .skipHeaderRow()
      .useHeaders(['name', 'contact'])
      .skip(1)
      .take(1)
      .toArray()
    assert.equal(skipped.length, 1)
    assert.equal(skipped[0].rowNumber, 6)
    assert.equal(skipped[0].data.name, 'Grace')
    assert.equal(skipped[0].data.contact, 'grace@example.com')

    // maxRows still applies to data rows after headerOnRow.
    await assert.rejects(
      () => SimpleSpreadsheetReader.fromString(csv).headerOnRow(4).limits({ maxRows: 1 }).toArray(),
      E_SPREADSHEET_TOO_LARGE
    )

    // Preamble still enforces maxColumns and preamble cap.
    await assert.rejects(
      () =>
        SimpleSpreadsheetReader.fromString('a,b,c\nname\nAda\n')
          .headerOnRow(2)
          .limits({ maxColumns: 2 })
          .toArray(),
      E_SPREADSHEET_TOO_LARGE
    )
    await assert.rejects(
      () =>
        SimpleSpreadsheetReader.fromString('a\n')
          .headerOnRow(1_002)
          .limits({ maxRows: 5 })
          .toArray(),
      E_SPREADSHEET_TOO_LARGE
    )

    // Blank row at headerOnRow throws E_SPREADSHEET_HEADERS.
    await assert.rejects(
      () =>
        SimpleSpreadsheetReader.fromString('Banner\n\nname,email\nAda,a@b.c\n')
          .headerOnRow(2)
          .toArray(),
      E_SPREADSHEET_HEADERS
    )
    await assert.rejects(
      () =>
        SimpleSpreadsheetReader.fromString('Banner\n\nname,email\nAda,a@b.c\n')
          .headerOnRow(2)
          .getHeaders(),
      E_SPREADSHEET_HEADERS
    )

    // Stream ending before headerOnRow throws E_SPREADSHEET_HEADERS.
    await assert.rejects(
      () => SimpleSpreadsheetReader.fromString('Only one line\n').headerOnRow(3).toArray(),
      E_SPREADSHEET_HEADERS
    )
    await assert.rejects(
      () =>
        SimpleSpreadsheetReader.fromString('Only one line\n').headerOnRow(3).getOriginalHeaders(),
      E_SPREADSHEET_HEADERS
    )

    // Custom driver that does not pre-filter preamble rows still works in SimpleSpreadsheetReader.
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
    const fromCustom = SimpleSpreadsheetReader.fromString('', { driver: customDriver }).headerOnRow(
      2
    )
    assert.deepEqual(await fromCustom.getOriginalHeaders(), ['name'])
    const customRows = await fromCustom.toArray()
    assert.equal(customRows.length, 1)
    assert.equal(customRows[0].data.name, 'Ada')

    // Validation & noHeaderRow incompatibility.
    assert.throws(
      () => SimpleSpreadsheetReader.fromString('a').headerOnRow(0),
      InvalidArgumentsException
    )
    assert.throws(
      () => SimpleSpreadsheetReader.fromString('a').headerOnRow(1.5),
      InvalidArgumentsException
    )
    assert.throws(
      () => SimpleSpreadsheetReader.fromString('a', { headerOnRow: -1 }),
      InvalidArgumentsException
    )
    assert.throws(
      () => SimpleSpreadsheetReader.fromString('a').headerOnRow(2).noHeaderRow(),
      InvalidArgumentsException
    )
    assert.throws(
      () => SimpleSpreadsheetReader.fromString('a').noHeaderRow().headerOnRow(2),
      InvalidArgumentsException
    )
  })

  test('formatHeadersUsing, getOriginalHeaders, hasSheet refusal and chunks()', async ({
    assert,
  }) => {
    const csv =
      '  First Name , Email \nAda,ada@example.com\nGrace,grace@example.com\nLinus,linus@example.com\n'

    // formatHeadersUsing runs after trim/normalizeHeaders and catches post-format duplicates.
    const formatted = SimpleSpreadsheetReader.fromString(csv)
      .normalizeHeaders()
      .formatHeadersUsing((header) => `col_${header}`)
    assert.deepEqual(await formatted.getHeaders(), ['col_first_name', 'col_email'])
    const formattedRows = await formatted.toArray()
    assert.equal(formattedRows[0].data.col_first_name, 'Ada')

    // Colliding formatted headers throw E_SPREADSHEET_HEADERS for both file and useHeaders().
    await assert.rejects(
      () =>
        SimpleSpreadsheetReader.fromString('A,B\n1,2\n')
          .formatHeadersUsing(() => 'same')
          .toArray(),
      E_SPREADSHEET_HEADERS
    )
    await assert.rejects(
      () =>
        SimpleSpreadsheetReader.fromString('A,B\n1,2\n')
          .useHeaders(['First', 'Second'])
          .formatHeadersUsing(() => 'same')
          .getHeaders(),
      E_SPREADSHEET_HEADERS
    )
    assert.throws(
      () => SimpleSpreadsheetReader.fromString('a').formatHeadersUsing('nope' as never),
      InvalidArgumentsException
    )

    // getOriginalHeaders returns file headers even when useHeaders() is set, and [] under noHeaderRow().
    const withCustom = SimpleSpreadsheetReader.fromString(csv)
      .normalizeHeaders()
      .formatHeadersUsing((h) => h.toUpperCase())
      .useHeaders(['a', 'b'])
    assert.deepEqual(await withCustom.getHeaders(), ['A', 'B'])
    assert.deepEqual(await withCustom.getOriginalHeaders(), ['FIRST_NAME', 'EMAIL'])
    assert.deepEqual(
      await SimpleSpreadsheetReader.fromString(csv).noHeaderRow().getOriginalHeaders(),
      []
    )
    assert.deepEqual(await SimpleSpreadsheetReader.fromString(csv).noHeaderRow().getHeaders(), [])

    // hasSheet rejects on CSV and rejects non-string names.
    await assert.rejects(
      () => SimpleSpreadsheetReader.fromString(csv).hasSheet('Sheet1'),
      InvalidArgumentsException
    )
    await assert.rejects(
      () => SimpleSpreadsheetReader.fromString(csv).hasSheet(123 as never),
      InvalidArgumentsException
    )

    // chunks(size): exact multiple, remainder, size=1, empty input, early break cleanup.
    const remainderBatches = []
    for await (const batch of SimpleSpreadsheetReader.fromString(csv).chunks(2)) {
      remainderBatches.push(batch.map((r) => r.rowNumber))
    }
    assert.deepEqual(remainderBatches, [[2, 3], [4]])

    const exactBatches = []
    for await (const batch of SimpleSpreadsheetReader.fromString('a\n1\n2\n3\n4\n').chunks(2)) {
      exactBatches.push(batch.map((r) => r.data.a))
    }
    assert.deepEqual(exactBatches, [
      ['1', '2'],
      ['3', '4'],
    ])

    const singleBatches = []
    for await (const batch of SimpleSpreadsheetReader.fromString('a\n1\n2\n').chunks(1)) {
      singleBatches.push(batch.map((r) => r.data.a))
    }
    assert.deepEqual(singleBatches, [['1'], ['2']])

    const emptyBatches = []
    for await (const batch of SimpleSpreadsheetReader.fromString('a\n').chunks(2)) {
      emptyBatches.push(batch)
    }
    assert.deepEqual(emptyBatches, [])

    let cleanedUp = false
    async function* trackedStream() {
      try {
        yield 'a\n1\n2\n3\n4\n'
        yield '5\n6\n'
      } finally {
        cleanedUp = true
      }
    }
    const stopped: string[][] = []
    for await (const batch of SimpleSpreadsheetReader.fromStream(trackedStream()).chunks(2)) {
      stopped.push(batch.map((r) => r.data.a))
      break
    }
    assert.deepEqual(stopped, [['1', '2']])
    assert.isTrue(cleanedUp)

    for (const invalidSize of [0, -1, 1.5, Number.NaN]) {
      assert.throws(
        () => SimpleSpreadsheetReader.fromString('a\n1\n').chunks(invalidSize),
        InvalidArgumentsException
      )
    }
  })

  test('decodes opt-in CSV encodings (windows-1252, iso-8859-1, utf-16le, utf-16be) safely', async ({
    assert,
  }) => {
    // Windows-1252 bytes: "item,price,note\r\nCafé,£10 / €12,A—B\r\n"
    const win1252 = Uint8Array.from([
      ...Buffer.from('item,price,note\r\nCaf', 'ascii'),
      0xe9, // é
      ...Buffer.from(',', 'ascii'),
      0xa3, // £
      ...Buffer.from('10 / ', 'ascii'),
      0x80, // €
      ...Buffer.from('12,A', 'ascii'),
      0x97, // —
      ...Buffer.from('B\r\n', 'ascii'),
    ])

    // Default UTF-8 still rejects Windows-1252 bytes.
    await assert.rejects(
      () => SimpleSpreadsheetReader.fromBuffer(win1252).toArray(),
      /not valid UTF-8/
    )

    for (const enc of ['windows-1252', 'iso-8859-1']) {
      const rows = await SimpleSpreadsheetReader.fromBuffer(win1252).encoding(enc).toArray()
      assert.equal(rows.length, 1)
      assert.equal(rows[0].data.item, 'Café')
      assert.equal(rows[0].data.price, '£10 / €12')
      assert.equal(rows[0].data.note, 'A—B')
    }

    // Excel "Unicode Text" UTF-16LE with BOM FF FE and tab delimiter, split 1 byte at a time.
    const utf16lePayload = Buffer.concat([
      Buffer.from([0xff, 0xfe]),
      Buffer.from('name\tcity\r\nAda\tCafé\r\n', 'utf16le'),
    ])
    async function* singleByteUtf16() {
      for (let i = 0; i < utf16lePayload.length; i += 1) {
        yield utf16lePayload.subarray(i, i + 1)
      }
    }
    const utf16leRows = await SimpleSpreadsheetReader.fromStream(singleByteUtf16(), {
      encoding: 'utf-16le',
      delimiter: '\t',
    }).toArray()
    assert.equal(utf16leRows.length, 1)
    assert.deepEqual(Object.keys(utf16leRows[0].data), ['name', 'city'])
    assert.equal(utf16leRows[0].data.name, 'Ada')
    assert.equal(utf16leRows[0].data.city, 'Café')

    // UTF-16BE with BOM FE FF.
    const utf16beBody = Buffer.from('name\nAda\n', 'utf16le')
    utf16beBody.swap16()
    const utf16bePayload = Buffer.concat([Buffer.from([0xfe, 0xff]), utf16beBody])
    const utf16beRows = await SimpleSpreadsheetReader.fromBuffer(utf16bePayload)
      .encoding('utf-16be')
      .toArray()
    assert.equal(utf16beRows.length, 1)
    assert.equal(utf16beRows[0].data.name, 'Ada')

    // Genuine embedded NUL (\u0000 = 0x00 0x00) in UTF-16LE is still rejected.
    const utf16WithNul = Buffer.from('name\nA\0B\n', 'utf16le')
    await assert.rejects(
      () => SimpleSpreadsheetReader.fromBuffer(utf16WithNul).encoding('utf-16le').toArray(),
      /NUL byte.*utf-16le/
    )

    // Invalid UTF-16LE byte stream (lone surrogate or truncated odd trailing byte) reports encoding name.
    await assert.rejects(
      () =>
        SimpleSpreadsheetReader.fromBuffer(Uint8Array.from([0x00, 0xd8]))
          .encoding('utf-16le')
          .toArray(),
      /not valid utf-16le/
    )
    await assert.rejects(
      () =>
        SimpleSpreadsheetReader.fromBuffer(Uint8Array.from([0x61]))
          .encoding('utf-16le')
          .toArray(),
      /not valid utf-16le/
    )

    // Invalid encoding names throw InvalidArgumentsException eagerly.
    assert.throws(
      () => SimpleSpreadsheetReader.fromString('a').encoding(''),
      InvalidArgumentsException
    )
    assert.throws(
      () => SimpleSpreadsheetReader.fromString('a').encoding('not-a-real-encoding'),
      InvalidArgumentsException
    )
    assert.throws(
      () => SimpleSpreadsheetReader.fromString('a', { encoding: 'bogus-encoding' }),
      InvalidArgumentsException
    )
  })

  test('preserveEmptyRows() keeps interior CSV blank lines, avoids bogus EOF row and enforces maxRows', async ({
    assert,
  }) => {
    const csv = 'name,email\r\nAda,ada@example.com\r\n\r\nGrace,grace@example.com\r\n'
    const rows = await SimpleSpreadsheetReader.fromString(csv)
      .preserveEmptyRows()
      .mapValues((value, header) => (value === '' ? `<empty:${header}>` : value))
      .toArray()
    assert.equal(rows.length, 3)
    assert.equal(rows[0].rowNumber, 2)
    assert.equal(rows[0].data.name, 'Ada')
    assert.equal(rows[1].rowNumber, 3)
    assert.equal(rows[1].data.name, '<empty:name>')
    assert.equal(rows[1].data.email, '<empty:email>')
    assert.equal(rows[2].rowNumber, 4)
    assert.equal(rows[2].data.name, 'Grace')

    // Trailing newline at EOF does not emit a bogus extra row; a second newline does.
    const singleTrailing = await SimpleSpreadsheetReader.fromString('a\n1\n', {
      preserveEmptyRows: true,
    }).toArray()
    assert.deepEqual(
      singleTrailing.map((r) => [r.rowNumber, r.data.a]),
      [[2, '1']]
    )
    const doubleTrailing = await SimpleSpreadsheetReader.fromString('a\n1\n\n')
      .preserveEmptyRows()
      .toArray()
    assert.deepEqual(
      doubleTrailing.map((r) => [r.rowNumber, r.data.a]),
      [
        [2, '1'],
        [3, ''],
      ]
    )

    // Blank rows count toward limits.maxRows to prevent empty-line DoS.
    await assert.rejects(
      () =>
        SimpleSpreadsheetReader.fromString(`a\n${'\n'.repeat(20)}`)
          .preserveEmptyRows()
          .limits({ maxRows: 5 })
          .toArray(),
      E_SPREADSHEET_TOO_LARGE
    )

    // Interaction with headerOnRow().
    const withPreamble = 'Banner\n\nname,email\n\nAda,ada@example.com\n'
    const preambleRows = await SimpleSpreadsheetReader.fromString(withPreamble)
      .headerOnRow(3)
      .preserveEmptyRows()
      .toArray()
    assert.deepEqual(
      preambleRows.map((r) => [r.rowNumber, r.data.name, r.data.email]),
      [
        [4, '', ''],
        [5, 'Ada', 'ada@example.com'],
      ]
    )
    await assert.rejects(
      () =>
        SimpleSpreadsheetReader.fromString(withPreamble)
          .headerOnRow(2)
          .preserveEmptyRows()
          .toArray(),
      E_SPREADSHEET_HEADERS
    )
  })
})
