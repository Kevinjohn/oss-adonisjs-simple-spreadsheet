import { createReadStream } from 'node:fs'
import { readFile } from 'node:fs/promises'
import { fileURLToPath } from 'node:url'
import { setFlagsFromString } from 'node:v8'
import { runInNewContext } from 'node:vm'
import { test } from '@japa/runner'
import { InvalidArgumentsException } from '@adonisjs/core/exceptions'
import {
  E_SPREADSHEET_FORMULA,
  E_SPREADSHEET_HEADERS,
  E_SPREADSHEET_MALFORMED,
  E_SPREADSHEET_TOO_LARGE,
  SimpleSpreadsheetReader,
  defineImporter,
  type SpreadsheetLimits,
} from '../index.ts'
import { resolveSpreadsheetLimits } from '../src/csv_parser.ts'
import { xlsxDriver } from '../src/xlsx.ts'
import { type SharedFormula, columnName, moveFormula } from '../src/xlsx/cell_references.ts'
import { readXml } from '../src/xlsx/xml.ts'
import { ZipArchive } from '../src/xlsx/zip_reader.ts'
import {
  type TestWorkbook,
  buildWorkbook,
  buildZip,
  text,
  workbookEntries,
} from './helpers/xlsx.ts'

const driver = xlsxDriver()
// Written by the Python libraries XlsxWriter 3.3 and openpyxl 3.1, not by this package.
const xlsxWriterFile = fileURLToPath(new URL('fixtures/xlsxwriter.xlsx', import.meta.url))
const openpyxlFile = fileURLToPath(new URL('fixtures/openpyxl.xlsx', import.meta.url))

function read(bytes: Buffer, limits?: SpreadsheetLimits) {
  return SimpleSpreadsheetReader.fromBuffer(bytes, { driver, limits }).noHeaderRow()
}

/** Raw cells of every row in the sheet. */
async function cellsOf(workbook: TestWorkbook, limits?: SpreadsheetLimits): Promise<string[][]> {
  const rows: string[][] = []
  for await (const record of read(buildWorkbook(workbook), limits).rawRecords()) {
    rows.push(record.cells)
  }
  return rows
}

async function catchError(action: () => Promise<unknown>): Promise<any> {
  try {
    await action()
  } catch (error) {
    return error
  }
  throw new Error('Expected the action to fail')
}

test.group('xlsx reader', () => {
  test('reads a workbook written by XlsxWriter', async ({ assert }) => {
    const reader = SimpleSpreadsheetReader.fromFile(xlsxWriterFile, { driver })
    assert.deepEqual(await reader.getSheetNames(), ['Clients', 'Second & last'])
    const rows = await reader.toArray()
    assert.deepEqual(
      rows.map(({ rowNumber, data }) => ({ rowNumber, data: { ...data } })),
      [
        {
          rowNumber: 2,
          data: {
            Name: 'Zoë & <Co> "é" 😀',
            Joined: '2024-02-29',
            Seen: '2024-02-29T13:45:30',
            Opens: '09:00:00',
            Hours: '1.5',
            Balance: '0.3',
            Active: 'true',
            Total: '42',
            Note: 'plain bold',
          },
        },
        {
          rowNumber: 4,
          data: {
            Name: 'Gap',
            Joined: '',
            Seen: '',
            Opens: '',
            Hours: '',
            Balance: '',
            Active: '',
            Total: '',
            Note: ' spaced\nline ',
          },
        },
      ]
    )
  })

  test('reads a 1904-calendar workbook written by openpyxl', async ({ assert }) => {
    const [row] = await SimpleSpreadsheetReader.fromFile(openpyxlFile, { driver }).toArray()
    assert.deepEqual(
      { ...row.data },
      {
        Name: 'Ada',
        Day: '2024-02-29',
        Moment: '2024-02-29T13:45:30',
        Clock: '09:00:00',
        // openpyxl stores no result for a formula, so the formula text is all there is.
        Total: '=1+1',
        Flag: 'false',
      }
    )
  })

  test('reads buffers, streams and multipart files', async ({ assert }) => {
    const bytes = await readFile(xlsxWriterFile)
    const readers = [
      SimpleSpreadsheetReader.fromBuffer(bytes, { driver }),
      SimpleSpreadsheetReader.fromStream(createReadStream(xlsxWriterFile, { highWaterMark: 7 }), {
        driver,
      }),
      SimpleSpreadsheetReader.fromMultipartFile(
        { tmpPath: xlsxWriterFile, clientName: 'clients.csv' },
        { driver }
      ),
      SimpleSpreadsheetReader.from(bytes, { driver }),
    ]
    for (const reader of readers) {
      const rows = await reader.toArray()
      assert.deepEqual(
        rows.map((row) => row.data.Name),
        ['Zoë & <Co> "é" 😀', 'Gap']
      )
    }
  })

  test('selects sheets by position and by name', async ({ assert }) => {
    const open = () => SimpleSpreadsheetReader.fromFile(xlsxWriterFile, { driver })
    assert.deepEqual(await open().fromSheet(1).fromSheet(2).getHeaders(), ['Code'])
    const rows = await open().fromSheetName('Second & last').toArray()
    assert.equal(rows[0].data.Code, 'X1')

    const missingNumber = await catchError(() => open().fromSheet(3).toArray())
    assert.instanceOf(missingNumber, E_SPREADSHEET_MALFORMED)
    assert.match(missingNumber.message, /no sheet number 3/)
    const missingName = await catchError(() => open().fromSheetName('clients').toArray())
    assert.instanceOf(missingName, E_SPREADSHEET_MALFORMED)
    assert.match(missingName.message, /no sheet named "clients"/)

    for (const invalid of [0, -1, 1.5, Number.NaN, '1' as unknown as number]) {
      assert.throws(() => open().fromSheet(invalid), InvalidArgumentsException)
    }
    assert.throws(() => open().fromSheetName(''), InvalidArgumentsException)
    assert.throws(() => open().fromSheetName(1 as unknown as string), InvalidArgumentsException)
  })

  test('refuses sheet selection for CSV', async ({ assert }) => {
    const csv = SimpleSpreadsheetReader.fromString('a\n1\n')
    assert.throws(() => csv.fromSheet(1), InvalidArgumentsException)
    assert.throws(() => csv.fromSheetName('a'), InvalidArgumentsException)
    assert.instanceOf(await catchError(() => csv.getSheetNames()), InvalidArgumentsException)
    assert.throws(
      () => defineImporter({ columns: { a: {} }, formats: ['csv'], sheet: 'a' }),
      InvalidArgumentsException
    )
  })

  test('leaves chart sheets out of the sheet list', async ({ assert }) => {
    const entries = workbookEntries({ rows: `<row>${text('A1', 'x')}</row>` })
    entries[0].content =
      '<workbook><sheets><sheet name="Chart" r:id="rId9"/><sheet name="Data" r:id="rId1"/></sheets></workbook>'
    entries[1].content = String(entries[1].content).replace(
      '</Relationships>',
      '<Relationship Id="rId9" Type="http://x/chartsheet" Target="chartsheets/sheet1.xml"/></Relationships>'
    )
    const reader = read(buildZip(entries))
    assert.deepEqual(await reader.getSheetNames(), ['Data'])

    // Skipping a sheet that cannot be found would silently import the next one.
    const orphan = entries.map((entry) => ({ ...entry }))
    orphan[0].content =
      '<workbook><sheets><sheet name="Lost" r:id="rId8"/><sheet name="Data" r:id="rId1"/></sheets></workbook>'
    const error = await catchError(() => read(buildZip(orphan)).toArray())
    assert.instanceOf(error, E_SPREADSHEET_MALFORMED)
    assert.match(error.message, /where sheet "Lost" is/)
    const [row] = await reader.toArray()
    assert.equal(row.data[0], 'x')
  })

  test('finds a main part with another name and reads ZIP64 sizes', async ({ assert }) => {
    const entries = workbookEntries({ rows: `<row>${text('A1', 'x')}</row>` })
    entries[0].name = 'office/book2.xml'
    entries[1].name = 'office/_rels/book2.xml.rels'
    entries[2].name = 'office/worksheets/sheet1.xml'
    entries.push({
      name: '_rels/.rels',
      content:
        '<Relationships><Relationship Id="a" Type="http://x/officeDocument" Target="/office/./book2.xml"/></Relationships>',
    })
    const zip64 = entries.map((entry) => ({ ...entry, zip64: true }))
    for (const bytes of [buildZip(entries), buildZip(zip64)]) {
      const [row] = await read(bytes).toArray()
      assert.equal(row.data[0], 'x')
    }
  })

  test('keeps long identifiers exact and skips rows of blank formulas', async ({ assert }) => {
    const blank = '<row><c t="str"><f>IF(A1="","",A1)</f><v></v></c></row>'
    assert.deepEqual(
      await cellsOf({
        rows: `<row><c><v>1234567890123456789</v></c><c><v>-9007199254740993</v></c><c><v>12</v></c></row>${blank}`,
      }),
      [['1234567890123456789', '-9007199254740993', '12']]
    )
  })

  test('keeps sparse cells in their columns and skips blank rows', async ({ assert }) => {
    const reader = read(
      buildWorkbook({
        rows: `<row r="2">${text('A2', 'a')}${text('D2', 'd')}</row><row r="3"><c r="A3" s="1"/>${text('B3', ' ')}</row><row r="7">${text('B7', 'b')}<c r="ZZ7" s="1"/></row><row><c t="b"><v>0</v></c><c><v>7</v></c></row>`,
      })
    )
    const records = []
    for await (const record of reader.rawRecords()) records.push(record)
    assert.deepEqual(records, [
      { rowNumber: 2, cells: ['a', '', '', 'd'] },
      { rowNumber: 7, cells: ['', 'b'] },
      { rowNumber: 8, cells: ['false', '7'] },
    ])
  })

  test('decodes every cell type', async ({ assert }) => {
    const rows = await cellsOf({
      strings:
        '<si><t>one</t></si><si><r><t>ri</t></r><r><t>ch</t></r><rPh><t>phonetic</t></rPh></si>',
      rows: `<row>
        <c t="s"><v>0</v></c><c t="s"><v>1</v></c><c t="str"><v>a &lt;&#x26;&#38; b</v></c>
        <c><v>1.1000000000000001</v></c><c><v>1E+20</v></c><c t="e"><v>#N/A</v></c>
        <c t="d"><v>2024-01-02</v></c><c t="inlineStr"><is><r><t>_x0041_</t></r><rPh><t>no</t></rPh></is></c>
        <c><v><![CDATA[5]]></v></c><c t="s"><v/></c><c><v>8</v></c>
      </row>`,
    })
    assert.deepEqual(rows, [
      [
        'one',
        'rich',
        'a <&& b',
        '1.1',
        '100000000000000000000',
        '#N/A',
        '2024-01-02',
        'A',
        '5',
        '',
        '8',
      ],
    ])
  })

  test('decodes escapes within one text run, not across two', async ({ assert }) => {
    const runs = '<r><t>job_x00</t></r><r><t>41_id_x0042_ _X0043_</t></r>'
    assert.deepEqual(
      await cellsOf({
        strings: `<si>${runs}</si>`,
        rows: `<row><c t="s"><v>0</v></c><c t="inlineStr"><is>${runs}</is></c></row>`,
      }),
      [['job_x0041_idB _X0043_', 'job_x0041_idB _X0043_']]
    )
  })

  test('reads a stream that reuses its buffer', async ({ assert }) => {
    const bytes = await readFile(openpyxlFile)
    async function* reused() {
      const shared = Buffer.alloc(500)
      for (let at = 0; at < bytes.length; at += shared.length) {
        const size = bytes.copy(shared, 0, at)
        yield shared.subarray(0, size)
      }
    }
    const [row] = await SimpleSpreadsheetReader.fromStream(reused(), { driver }).toArray()
    assert.equal(row.data.Name, 'Ada')
  })

  test('accepts namespace prefixes, comments and split carriage returns', async ({ assert }) => {
    const padding = 'x'.repeat(16 * 1024 - 97)
    const rows = await cellsOf(
      {
        sheet: `\uFEFF<?xml version="1.0"?>\r\n<!-- ${'-'.repeat(40_000)} --><x:worksheet xmlns:x="a>b"><x:sheetData><x:row><x:c t='str'><x:v>${padding}\r\n${padding}\r\n${padding}&amp;</x:v></x:c></x:row></x:sheetData></x:worksheet>\n`,
      },
      { maxCompressionRatio: 5000 }
    )
    assert.deepEqual(rows, [[`${padding}\n${padding}\n${padding}&`]])
  })

  test('reads XML the same way however it is split into chunks', async ({ assert }) => {
    const document = Buffer.from(
      `<?xml version="1.0"?><!-- a > b --><a x="1 > 0" y='&lt;"'>é&#x1F600;&#00000000000000000000065;\r\n<![CDATA[<&]]]><b/></a>`
    )
    const eventsFor = async (size: number) => {
      const events: string[] = []
      let pending = ''
      async function* chunks() {
        for (let at = 0; at < document.length; at += size) yield document.subarray(at, at + size)
      }
      await readXml(chunks(), {
        open(name, attributes, parent) {
          events.push(pending, `<${parent}/${name} ${JSON.stringify([...attributes])}`)
          pending = ''
        },
        text: (value) => void (pending += value),
        close(name) {
          events.push(pending, `>${name}`)
          pending = ''
        },
      })
      return events
    }
    const expected = [
      '',
      '</a [["x","1 > 0"],["y","<\\""]]',
      'é😀A\n<&]',
      '<a/b []',
      '',
      '>b',
      '',
      '>a',
    ]
    for (const size of [1, 2, 3, 5, 1000]) assert.deepEqual(await eventsFor(size), expected)
  })

  test('converts date serials in both calendars', async ({ assert }) => {
    const styles =
      '<numFmts><numFmt numFmtId="164" formatCode="&quot;d&quot;0.00"/><numFmt numFmtId="165" formatCode="[$-409]mmm\\ yyyy;@"/><numFmt numFmtId="166" formatCode="[hh]:mm"/><numFmt numFmtId="167" formatCode="mmmm"/><numFmt numFmtId="168" formatCode="h:mm AM/PM"/><numFmt numFmtId="169" formatCode="[&gt;=40000]yyyy-mm-dd;0"/><numFmt numFmtId="170" formatCode="[Red]yyyy;[h]:mm"/></numFmts>' +
      '<cellStyleXfs><xf numFmtId="14"/></cellStyleXfs>' +
      `<cellXfs>${[0, 14, 22, 20, 164, 165, 166, 167, 168, 169, 170].map((id) => `<xf numFmtId="${id}"/>`).join('')}</cellXfs>`
    const cell = (style: number, serial: number) => `<c s="${style}"><v>${serial}</v></c>`
    const row = (cells: Array<[number, number]>) =>
      `<row>${cells.map(([style, serial]) => cell(style, serial)).join('')}</row>`

    const cases: Array<[number, number, string, string]> = [
      // style, serial, 1900 calendar, 1904 calendar
      [0, 45351, '45351', '45351'],
      [1, 45351, '2024-02-29', '2028-03-01'],
      [2, 45351.573264, '2024-02-29T13:45:30.010', '2028-03-01T13:45:30.010'],
      [3, 0.5, '12:00:00', '12:00:00'],
      [3, 0.999999999, '00:00:00', '00:00:00'],
      [3, 45351.5, '2024-02-29T12:00:00', '2028-03-01T12:00:00'],
      [4, 45351, '45351', '45351'],
      [5, 45351, '2024-02-29', '2028-03-01'],
      [6, 1.5, '1.5', '1.5'],
      [7, 45351, '2024-02-29', '2028-03-01'],
      [8, 0.75, '18:00:00', '18:00:00'],
      [9, 42, '42', '42'],
      [10, 45351, '2024-02-29', '2028-03-01'],
      [1, 1, '1900-01-01', '1904-01-02'],
      [1, 59, '1900-02-28', '1904-02-29'],
      // Excel's 29 February 1900 is not a real date.
      [1, 60, '60', '1904-03-01'],
      [1, 61, '1900-03-01', '1904-03-02'],
      [1, 0, '00:00:00', '1904-01-01'],
      [1, -1, '-1', '-1'],
      [1, 2958465, '9999-12-31', '2958465'],
      [1, 2958466, '2958466', '2958466'],
    ]
    const rows = row(cases.map(([style, serial]) => [style, serial]))
    assert.deepEqual(await cellsOf({ styles, rows }), [cases.map((entry) => entry[2])])
    assert.deepEqual(await cellsOf({ styles, rows, date1904: true }), [
      cases.map((entry) => entry[3]),
    ])
  })

  test('never evaluates formulas and applies formulaHandling to them', async ({ assert }) => {
    const bytes = buildWorkbook({
      rows: `<row>${text('A1', 'total')}${text('B1', 'text')}</row><row><c r="A2"><f>SUM(A3:A4)</f><v>3</v></c>${text('B2', '=SUM(A1)')}</row>`,
    })
    const open = () => SimpleSpreadsheetReader.fromBuffer(bytes, { driver })

    const [allowed] = await open().toArray()
    assert.deepEqual({ ...allowed.data }, { total: '3', text: '=SUM(A1)' })
    const [escaped] = await open().formulaHandling('escape').toArray()
    assert.deepEqual({ ...escaped.data }, { total: "'=SUM(A3:A4)", text: "'=SUM(A1)" })
    const rejected = await catchError(() => open().formulaHandling('reject').toArray())
    assert.instanceOf(rejected, E_SPREADSHEET_FORMULA)
    assert.equal(rejected.rowNumber, 2)
    assert.equal(rejected.column, 'total')

    // A formula that shares its text with another cell is still a formula.
    const shared = buildWorkbook({
      rows: `<row>${text('A1', 'total')}</row><row><c r="A2"><f t="shared" si="0"/><v>3</v></c></row>`,
    })
    const sharedError = await catchError(() =>
      SimpleSpreadsheetReader.fromBuffer(shared, { driver, formulaHandling: 'reject' }).toArray()
    )
    assert.instanceOf(sharedError, E_SPREADSHEET_FORMULA)
  })

  test('shows the full formula in cells it was filled into', async ({ assert }) => {
    const bytes = buildWorkbook({
      rows: `<row>${text('A1', 'a')}${text('B1', 'b')}${text('C1', 'c')}</row>
        <row><c r="B2"><f t="shared" ref="B2:C3" si="0">A2*$A$2</f><v>1</v></c><c r="C2"><f t="shared" si="0"/><v>2</v></c></row>
        <row><c r="A3"><f t="shared" si="7"/><v>5</v></c><c r="B3"><f t="shared" si="0"/><v>3</v></c><c r="C3"><f t="shared" si="0"/><v>4</v></c></row>
        <row><c r="A4"><v>9</v></c><c r="B4"><f t="shared" si="0"/></c></row>`,
    })
    const valuesWith = async (formulaHandling: 'allow' | 'escape') => {
      const rows = await SimpleSpreadsheetReader.fromBuffer(bytes, {
        driver,
        formulaHandling,
      }).toArray()
      return rows.map(({ data }) => Object.values(data))
    }
    assert.deepEqual(await valuesWith('escape'), [
      ['', "'=A2*$A$2", "'=B2*$A$2"],
      // Nothing in the file says what formula 7 is.
      ["'=", "'=A3*$A$2", "'=B3*$A$2"],
      ['9', "'=A4*$A$2", ''],
    ])
    assert.deepEqual(await valuesWith('allow'), [
      ['', '1', '2'],
      ['5', '3', '4'],
      // Without a stored result, the formula is all there is to return.
      ['9', '=A4*$A$2', ''],
    ])
  })

  test('takes a filled formula from the cell that starts its group', async ({ assert }) => {
    const shared = (reference: string, attributes: string, formula = '') =>
      `<row><c r="${reference}"><f t="shared" ${attributes}>${formula}</f></c></row>`
    const rows = [
      shared('A1', 'ref="A1:A3" si="0"', 'B1+1'),
      shared('A2', 'si="0"', 'Z2+10'),
      shared('A3', 'si="0"'),
      // An ordinary cell beside the first one does not end the group.
      shared('A4', 'ref="A4:A5" si="1"', 'C4').replace('</row>', '<c r="B4"><v>1</v></c></row>'),
      shared('A5', 'si="1"'),
      shared('A6', 'si="0"'),
      // A new group reuses the number, first with a formula and then without one.
      shared('A7', 'ref="A7:A8" si="0"', 'D7'),
      shared('A8', 'si="0"'),
      shared('A9', 'ref="A9:A10" si="0"'),
      shared('A10', 'si="0"'),
    ].join('')
    const result = await read(buildWorkbook({ rows })).toArray()
    assert.deepEqual(
      result.map(({ data }) => data['0']),
      ['=B1+1', '=Z2+10', '=B3+1', '=C4', '=C5', '=B6+1', '=D7', '=D8', '=', '=']
    )
  })

  test('moves only the relative references of a filled formula', ({ assert }) => {
    const cases: Array<[string, string]> = [
      // Moved one column right and two rows down.
      ['A1+$A1+A$1+$A$1', 'B3+$A3+B$1+$A$1'],
      ['SUM(A1:Z9)', 'SUM(B3:AA11)'],
      ['SUM(A:B,$A:B,1:3,$1:3)', 'SUM(B:C,$A:C,3:5,$1:5)'],
      ['LOG10(A1)+ATAN2(A1,B1)', 'LOG10(B3)+ATAN2(B3,C3)'],
      ['"A1 ""B1"" A1"&A1', '"A1 ""B1"" A1"&B3'],
      ["'A1 it''s B1'!A1", "'A1 it''s B1'!B3"],
      ['Q1!A1+Sheet1!A1:Sheet1!B2', 'Q1!B3+Sheet1!B3:Sheet1!C4'],
      ['SUM(Jan:Mar!A1)', 'SUM(Jan:Mar!B3)'],
      [
        '[1]Data!A1+Sales[A1]+Sales[[#This Row],[B1]]*A1',
        '[1]Data!B3+Sales[A1]+Sales[[#This Row],[B1]]*B3',
      ],
      ["T[a'[A1]+A1", "T[a'[A1]+B3"],
      [
        'Rate_A1+A1.x+étéA1+ABCD1+XFE1+A1048577+1E5+2.5',
        'Rate_A1+A1.x+étéA1+ABCD1+XFE1+A1048577+1E5+2.5',
      ],
      ['IF(A1=#N/A,TRUE,#REF!)', 'IF(B3=#N/A,TRUE,#REF!)'],
      ['XFD1+A1048576+XFD:XFD+A1', '#REF!+#REF!+#REF!:#REF!+B3'],
      ['SUM(YTD:YTG)+SUM(JAN:YTD)', 'SUM(YTD:YTG)+SUM(JAN:YTD)'],
      ['[1]Q1:Q4!A1+Q1・東京!A1+Q1・東京', '[1]Q1:Q4!B3+Q1・東京!B3+Q1・東京'],
      ['a1+SUM(a:$b)', 'B3+SUM(B:$b)'],
    ]
    for (const [formula, expected] of cases) {
      assert.equal(
        moveFormula({ text: formula, position: { column: 3, row: 5 } }, { column: 4, row: 7 }),
        expected,
        formula
      )
    }
    assert.equal(
      moveFormula({ text: 'B3+A1', position: { column: 1, row: 3 } }, { column: 0, row: 1 }),
      'A1+#REF!'
    )
  })

  test('reads a damaged filled formula in one pass', ({ assert }) => {
    for (const piece of ['[', "'[", '["', 'A', 'A$', 'A1:', '[[a]', "T['"]) {
      const formula = piece.repeat(200_000 / piece.length)
      const start = performance.now()
      moveFormula({ text: formula, position: { column: 0, row: 1 } }, { column: 0, row: 2 })
      assert.isBelow(performance.now() - start, 2000, piece)
    }
  })

  test('builds filled formulas only when their text is returned', async ({ assert }) => {
    // 60 KB of workbook that can ask for 20 million characters.
    const pieces = Array.from({ length: 70_000 }, (_, at) => `${columnName((at * 7919) % 676)}1,`)
    const bytes = buildWorkbook({
      rows: `<row>${text('A1', 'name')}</row><row><c><f t="shared" si="0">${pieces.join('').slice(0, 220_000)}</f><v>1</v></c></row>${'<row><c><f t="shared" si="0"/><v>1</v></c></row>'.repeat(99)}`,
    })
    const preview = (formulaHandling: 'reject' | 'allow' | 'escape') =>
      defineImporter({ formulaHandling, columns: { name: {} } }).preview(bytes, undefined)

    const rejected = await preview('reject')
    assert.deepEqual(rejected.counts, { create: 0, skip: 0, error: 100 })
    assert.equal(rejected.rows[1].label, '=')
    const allowed = await preview('allow')
    assert.deepEqual(allowed.counts, { create: 100, skip: 0, error: 0 })
    const error = await catchError(() => preview('escape'))
    assert.instanceOf(error, E_SPREADSHEET_TOO_LARGE)
    // The row whose text passed the limit, not the last one read from the file.
    assert.equal(error.rowNumber, 79)
  })

  test('keeps no more than the text of the formulas it builds', ({ assert }) => {
    setFlagsFromString('--expose-gc')
    const collectGarbage: () => void = runInNewContext('gc')
    const formula = { text: 'X1,'.repeat(70_000), position: { column: 0, row: 1 } }
    collectGarbage()
    const before = process.memoryUsage().heapUsed
    const built = Array.from({ length: 30 }, (_, at) =>
      moveFormula(formula, { column: 0, row: at + 2 })
    )
    collectGarbage()
    // About 7 MB of text, which took over 150 MB when it was kept in pieces.
    assert.isBelow(process.memoryUsage().heapUsed - before, 40_000_000)
    assert.lengthOf(built, 30)
  })

  test('splits a filled formula once for all its cells', ({ assert }) => {
    const formula: SharedFormula = { text: 'A1+B$1', position: { column: 2, row: 1 } }
    assert.equal(moveFormula(formula, { column: 2, row: 2 }), 'A2+B$1')
    const { references } = formula
    assert.exists(references)
    assert.equal(moveFormula(formula, { column: 3, row: 3 }), 'B3+C$1')
    assert.strictEqual(formula.references, references)
  })

  test('delivers the rows before a fault to a caller that stops there', async ({ assert }) => {
    const bytes = buildWorkbook({
      rows: `<row>${text('A1', 'a')}</row><row>${text('A2', '1')}</row><row>${text('B9', 'x')}</row>`,
    })
    const reader = SimpleSpreadsheetReader.fromBuffer(bytes, { driver })
    const [row] = await reader.take(1).toArray()
    assert.equal(row.data.a, '1')
    assert.deepEqual(await reader.getHeaders(), ['a'])
  })
})

test.group('xlsx importer', () => {
  const importer = defineImporter({
    driver,
    sheet: 'Data',
    columns: { name: { required: true, aliases: ['Full Name'] }, total: {} },
  })
  const header = `<row r="1">${text('A1', 'Full Name')}${text('C1', 'Total')}</row>`

  test('previews and applies rows', async ({ assert }) => {
    const bytes = buildWorkbook({
      rows: `${header}<row r="2">${text('A2', 'Ada')}<c r="C2"><v>3</v></c></row>`,
    })
    const preview = await importer.preview(bytes, undefined)
    assert.deepEqual(preview.counts, { create: 1, skip: 0, error: 0 })
    let committed: unknown
    const result = await importer.apply(bytes, undefined, async (rows) => {
      committed = rows.map((row) => ({ ...row }))
    })
    assert.equal(result.created, 1)
    assert.deepEqual(committed, [{ name: 'Ada', total: '3' }])
  })

  test('reports formulas as row errors by default', async ({ assert }) => {
    const bytes = buildWorkbook({
      rows: `${header}<row r="2">${text('A2', 'Ada')}<c r="C2"><f>1+2</f><v>3</v></c></row>`,
    })
    const preview = await importer.preview(bytes, undefined)
    assert.equal(preview.rows[0].outcome, 'error')
    assert.match(
      preview.rows[0].reason!,
      /Column "total" on row 2 looks like a spreadsheet formula/
    )
  })

  test('uses the stored result where a column allows formulas', async ({ assert }) => {
    const lenient = defineImporter({
      driver,
      columns: { name: {}, total: { formulaHandling: 'allow' } },
      labelFor: (raw) => raw.total,
    })
    const bytes = buildWorkbook({
      rows: `<row>${text('A1', 'total')}</row><row><c r="A2"><f>1+2</f><v>3</v></c></row>`,
    })
    const preview = await lenient.preview(bytes, undefined)
    assert.equal(preview.rows[0].label, '3')
  })

  test('maps a formula header by its stored result where formulas are allowed', async ({
    assert,
  }) => {
    const definition = { driver, columns: { name: { required: true }, age: {} } }
    const bytes = buildWorkbook({
      rows: `<row><c r="A1" t="str"><f>"na"&amp;"me"</f><v>name</v></c>${text('B1', 'age')}</row><row>${text('A2', 'Ada')}${text('B2', '25')}</row>`,
    })
    let committed: unknown
    await defineImporter({ ...definition, formulaHandling: 'allow' }).apply(
      bytes,
      undefined,
      async (rows) => {
        committed = rows.map((row) => ({ ...row }))
      }
    )
    assert.deepEqual(committed, [{ name: 'Ada', age: '25' }])
    const refused = await catchError(() => defineImporter(definition).preview(bytes, undefined))
    assert.instanceOf(refused, E_SPREADSHEET_HEADERS)
  })

  test('imports the selected sheet and gives no CSV advice', async ({ assert }) => {
    const second = defineImporter({ driver, sheet: 2, columns: { code: { required: true } } })
    const preview = await second.preview(await readFile(xlsxWriterFile), undefined)
    assert.equal(preview.rows[0].label, 'X1')
    const error = await catchError(() =>
      importer.preview(buildWorkbook({ rows: `<row>${text('A1', 'Name;Total')}</row>` }), undefined)
    )
    assert.instanceOf(error, E_SPREADSHEET_HEADERS)
    assert.notMatch(error.message, /semicolon/)
  })

  test('rejects values beyond the headers and an empty sheet', async ({ assert }) => {
    const shifted = await catchError(() =>
      importer.preview(
        buildWorkbook({ rows: `${header}<row r="2">${text('D2', 'extra')}</row>` }),
        undefined
      )
    )
    assert.instanceOf(shifted, E_SPREADSHEET_MALFORMED)
    assert.equal(shifted.rowNumber, 2)
    assert.throws(() => importer.buildTemplate(), InvalidArgumentsException)
    const empty = await catchError(() => importer.preview(buildWorkbook(), undefined))
    assert.instanceOf(empty, E_SPREADSHEET_HEADERS)
  })
})

test.group('xlsx resource limits', () => {
  const oneRow = `<row>${text('A1', 'a')}</row>`

  test('enforces row, column and file size limits', async ({ assert }) => {
    const twoRows = `${oneRow}<row>${text('A2', 'b')}</row>`
    assert.lengthOf(await cellsOf({ rows: twoRows }, { maxRows: 2 }), 2)
    const rows = await catchError(() => cellsOf({ rows: twoRows }, { maxRows: 1 }))
    assert.instanceOf(rows, E_SPREADSHEET_TOO_LARGE)
    assert.equal(rows.rowNumber, 2)

    // The header row does not count.
    const withHeader = SimpleSpreadsheetReader.fromBuffer(buildWorkbook({ rows: twoRows }), {
      driver,
      limits: { maxRows: 1 },
    })
    assert.lengthOf(await withHeader.toArray(), 1)

    const wide = { rows: `<row>${text('C1', 'c')}</row>` }
    assert.deepEqual(await cellsOf(wide, { maxColumns: 3 }), [['', '', 'c']])
    assert.instanceOf(
      await catchError(() => cellsOf(wide, { maxColumns: 2 })),
      E_SPREADSHEET_TOO_LARGE
    )

    const { length } = buildWorkbook({ rows: oneRow })
    assert.lengthOf(await cellsOf({ rows: oneRow }, { maxBytes: length }), 1)
    assert.instanceOf(
      await catchError(() => cellsOf({ rows: oneRow }, { maxBytes: length - 1 })),
      E_SPREADSHEET_TOO_LARGE
    )
  })

  test('stops a zip bomb while it decompresses', async ({ assert }) => {
    const bomb = Buffer.alloc(30 * 1024 * 1024, ' ')
    const ratio = await catchError(() =>
      cellsOf({ sheet: bomb }, { maxUncompressedBytes: 2 ** 40 })
    )
    assert.instanceOf(ratio, E_SPREADSHEET_TOO_LARGE)
    assert.match(ratio.message, /100:1 compression ratio/)
    assert.equal(ratio.status, 413)

    const declared = await catchError(() => cellsOf({ sheet: bomb }))
    assert.instanceOf(declared, E_SPREADSHEET_TOO_LARGE)
    assert.match(declared.message, /decompressed limit/)

    // An archive that lies about its size is caught by the bytes it actually produces.
    const entries = workbookEntries()
    entries[2] = { name: entries[2].name, content: bomb, declaredSize: 10 }
    const lying = await catchError(() =>
      read(buildZip(entries), { maxCompressionRatio: 5000 }).toArray()
    )
    assert.instanceOf(lying, E_SPREADSHEET_TOO_LARGE)
    assert.match(lying.message, /decompressed limit/)
  })

  test('decompresses in small pieces and never beyond the limit', async ({ assert }) => {
    const bytes = buildZip([
      { name: 'a', content: Buffer.alloc(10 * 1024 * 1024), declaredSize: 1 },
    ])
    const limits = resolveSpreadsheetLimits({
      maxUncompressedBytes: 1024 * 1024,
      maxCompressionRatio: 5000,
    })
    let total = 0
    const error = await catchError(async () => {
      for await (const chunk of new ZipArchive(bytes, limits).read('a')) {
        assert.isAtMost(chunk.length, 64 * 1024)
        total += chunk.length
      }
    })
    assert.instanceOf(error, E_SPREADSHEET_TOO_LARGE)
    assert.isAbove(total, 512 * 1024)
    assert.isAtMost(total, 1024 * 1024)
  })

  test('padding an entry does not raise its compression allowance', async ({ assert }) => {
    const bytesOf = (size: number) =>
      buildZip([{ name: 'a', content: Buffer.alloc(size), padding: 60_000 }])
    const readAll = async (bytes: Buffer) => {
      const limits = resolveSpreadsheetLimits({ maxCompressionRatio: 10 })
      for await (const chunk of new ZipArchive(bytes, limits).read('a')) assert.isNotEmpty(chunk)
    }
    const bomb = await catchError(() => readAll(bytesOf(500_000)))
    assert.instanceOf(bomb, E_SPREADSHEET_TOO_LARGE)
    assert.match(bomb.message, /10:1 compression ratio/)
    const small = await catchError(() => readAll(bytesOf(1000)))
    assert.instanceOf(small, E_SPREADSHEET_MALFORMED)
    assert.match(small.message, /data after its end/)
  })

  test('hands on uncompressed entries in pieces', async ({ assert }) => {
    const bytes = buildZip([{ name: 'a', content: Buffer.alloc(100_000), method: 0 }])
    let total = 0
    for await (const chunk of new ZipArchive(bytes, resolveSpreadsheetLimits()).read('a')) {
      assert.isAtMost(chunk.length, 16 * 1024)
      total += chunk.length
    }
    assert.equal(total, 100_000)
  })

  test('refuses text longer than a cell before decoding it', async ({ assert }) => {
    const escapes = '_x0041_'.repeat(32_768)
    const limits = { maxCompressionRatio: 5000 }
    const sources: TestWorkbook[] = [
      { rows: `<row><c t="str"><v>${escapes}</v></c></row>` },
      { rows: `<row><c><f>${escapes}</f></c></row>` },
      { strings: `<si><t>${escapes}</t></si>` },
    ]
    for (const source of sources) {
      const error = await catchError(() => cellsOf(source, limits))
      assert.instanceOf(error, E_SPREADSHEET_TOO_LARGE)
      assert.match(error.message, /32767-character limit/)
    }
    const longest = `<row><c t="str"><v>${escapes.slice(7)}</v></c></row>`
    const [[cell]] = await cellsOf({ rows: longest }, limits)
    assert.lengthOf(cell, 32_767)
  })

  test('counts decompressed bytes across entries', async ({ assert }) => {
    const entries = workbookEntries({ sheet: `<worksheet>${' '.repeat(1000)}</worksheet>` })
    // The sheet alone fits; together with the parts read before it, it does not.
    entries[2].declaredSize = 0
    const error = await catchError(() =>
      read(buildZip(entries), { maxUncompressedBytes: 1100 }).toArray()
    )
    assert.instanceOf(error, E_SPREADSHEET_TOO_LARGE)
  })

  test('allows high compression in small entries', async ({ assert }) => {
    const sheet = `<worksheet>${' '.repeat(60_000)}<sheetData>${oneRow}</sheetData></worksheet>`
    assert.lengthOf(await cellsOf({ sheet }), 1)
  })

  test('limits archive entries and shared strings', async ({ assert }) => {
    const extra = Array.from({ length: 254 }, (_, index) => ({ name: `f${index}`, content: '' }))
    const entries = await catchError(() => cellsOf({ rows: oneRow, extra }))
    assert.instanceOf(entries, E_SPREADSHEET_TOO_LARGE)
    assert.match(entries.message, /256-entry limit/)
    assert.lengthOf(await cellsOf({ rows: oneRow, extra: extra.slice(1) }), 1)

    const strings = '<si><t>x</t></si>'.repeat(3)
    assert.lengthOf(await cellsOf({ rows: oneRow, strings }, { maxSharedStrings: 3 }), 1)
    const tooMany = await catchError(() =>
      cellsOf({ rows: oneRow, strings }, { maxSharedStrings: 2 })
    )
    assert.instanceOf(tooMany, E_SPREADSHEET_TOO_LARGE)
  })

  test('limits text multiplied by repeating one shared string', async ({ assert }) => {
    const error = await catchError(() =>
      cellsOf(
        {
          strings: `<si><t>${'x'.repeat(5000)}</t></si>`,
          rows: `<row>${'<c t="s"><v>0</v></c>'.repeat(10)}</row>`,
        },
        { maxUncompressedBytes: 40_000 }
      )
    )
    assert.instanceOf(error, E_SPREADSHEET_TOO_LARGE)
    assert.match(error.message, /Cell text exceeds/)

    // Each character counts once: 7 x 5000 fits within 40,000.
    const [cells] = await cellsOf(
      {
        strings: `<si><t>${'x'.repeat(5000)}</t></si>`,
        rows: `<row>${'<c t="s"><v>0</v></c>'.repeat(7)}</row>`,
      },
      { maxUncompressedBytes: 40_000 }
    )
    assert.lengthOf(cells, 7)
  })

  test('limits text multiplied by filling one formula down', async ({ assert }) => {
    const rows = (count: number) =>
      `<row><c><f t="shared" si="0">"${'x'.repeat(4998)}"</f><v>1</v></c>${'<c><f t="shared" si="0"/><v>1</v></c>'.repeat(count - 1)}</row>`
    const readAll = (count: number, formulaHandling: 'allow' | 'escape') =>
      read(buildWorkbook({ rows: rows(count) }), { maxUncompressedBytes: 40_000 })
        .formulaHandling(formulaHandling)
        .toArray()
    const error = await catchError(() => readAll(8, 'escape'))
    assert.instanceOf(error, E_SPREADSHEET_TOO_LARGE)
    assert.match(error.message, /Cell text exceeds/)
    assert.equal(error.rowNumber, 1)
    assert.lengthOf(await readAll(7, 'escape'), 1)
    // Stored results do not need the formula's text, however many cells share it.
    assert.lengthOf(await readAll(60, 'allow'), 1)
  })

  test('validates the archive limits', async ({ assert }) => {
    for (const key of [
      'maxUncompressedBytes',
      'maxCompressionRatio',
      'maxEntries',
      'maxSharedStrings',
    ]) {
      assert.throws(() => read(buildWorkbook(), { [key]: -1 }), InvalidArgumentsException)
    }
  })
})

test.group('xlsx hostile input', () => {
  async function assertMalformed(assert: any, bytes: Buffer, message?: RegExp) {
    const error = await catchError(() => read(bytes).toArray())
    assert.instanceOf(error, E_SPREADSHEET_MALFORMED)
    assert.equal(error.status, 400)
    if (message) assert.match(error.message, message)
  }

  test('rejects files that are not .xlsx', async ({ assert }) => {
    const ole2 = Buffer.concat([Buffer.from('d0cf11e0a1b11ae1', 'hex'), Buffer.alloc(600)])
    await assertMalformed(assert, ole2, /legacy \.xls or password-protected.*CSV UTF-8/)
    await assertMalformed(assert, Buffer.from('name\nAda\n'), /not an \.xlsx workbook/)
    await assertMalformed(assert, Buffer.alloc(0), /not an \.xlsx workbook/)
    await assertMalformed(
      assert,
      buildZip([{ name: 'content.xml', content: '<x/>' }]),
      /not an \.xlsx workbook/
    )
    const string = SimpleSpreadsheetReader.fromString('name\nAda\n', { driver })
    assert.instanceOf(await catchError(() => string.toArray()), InvalidArgumentsException)
  })

  test('rejects document types and entities in every part', async ({ assert }) => {
    const bomb =
      '<!DOCTYPE lolz [<!ENTITY lol "lol"><!ENTITY lol2 "&lol;&lol;&lol;">]><worksheet>&lol2;</worksheet>'
    const external = '<!DOCTYPE x SYSTEM "file:///etc/passwd"><worksheet><sheetData/></worksheet>'
    for (const document of [bomb, external, '<worksheet><!ENTITY a "b"></worksheet>']) {
      for (const part of [0, 1, 2, 3, 4]) {
        const entries = workbookEntries({ strings: '', styles: '' })
        entries[part].content = document
        await assertMalformed(assert, buildZip(entries), /declarations are not allowed/)
      }
    }
    await assertMalformed(assert, buildWorkbook({ sheet: '<a>&lol;</a>' }), /unknown entity/)
  })

  test('rejects unsafe entry names', async ({ assert }) => {
    for (const name of ['../evil', 'a/../../b', '/etc/passwd', 'a\\b', 'a\0b', '']) {
      await assertMalformed(
        assert,
        buildWorkbook({ extra: [{ name, content: 'x' }] }),
        /unsafe entry name/
      )
    }
    await assertMalformed(
      assert,
      buildWorkbook({ extra: [{ name: 'XL/Workbook.xml', content: '<x/>' }] }),
      /same entry twice/
    )
  })

  test('rejects encrypted, damaged and unsupported archives', async ({ assert }) => {
    await assertMalformed(
      assert,
      buildWorkbook({ extra: [{ name: 'x', content: 'x', flags: 1 }] }),
      /Password-protected/
    )

    const withSheet = (change: object) => {
      const entries = workbookEntries({ rows: `<row>${text('A1', 'a')}</row>` })
      Object.assign(entries[2], change)
      return buildZip(entries)
    }
    assert.lengthOf(await read(withSheet({ method: 0 })).toArray(), 1)
    await assertMalformed(assert, withSheet({ method: 12 }), /unsupported compression/)
    await assertMalformed(assert, withSheet({ crc: 1 }), /checksum/)
    await assertMalformed(assert, withSheet({ declaredSize: 1 }), /checksum/)

    const good = buildWorkbook({ rows: `<row>${text('A1', 'a')}</row>` })
    await assertMalformed(assert, good.subarray(0, good.length - 1), /no central directory/)
    await assertMalformed(assert, good.subarray(0, 10), /no central directory/)
    const zip64 = buildZip([{ name: 'a', content: 'x', zip64: true }])
    zip64.writeUInt16LE(0x99, zip64.indexOf(Buffer.from([1, 0, 24, 0])))
    await assertMalformed(assert, zip64, /no readable size/)
    const missing = workbookEntries()
    await assertMalformed(assert, buildZip([missing[0]]), /workbook\.xml\.rels" is missing/)

    const change = (at: number, value: number) => {
      const bytes = Buffer.from(good)
      bytes.writeUInt32LE(value, at)
      return bytes
    }
    const directory = good.readUInt32LE(good.length - 6)
    await assertMalformed(assert, change(good.length - 6, 0xffffffff), /directory is damaged/)
    await assertMalformed(assert, change(directory + 46 - 18, 0xffff), /directory is damaged/)
    await assertMalformed(assert, change(directory + 42, 0xfffffff0), /is damaged/)
    await assertMalformed(assert, change(directory + 20, 0x7fffffff), /is truncated/)
    // Break the first deflate block of the first entry.
    await assertMalformed(assert, change(45, 0xffffffff), /cannot be decompressed/)
  })

  test('rejects invalid XML', async ({ assert }) => {
    const documents: Array<string | Buffer> = [
      '',
      '<a>',
      '<a></b>',
      '</a>',
      '<a/><b/>',
      '<a/>text',
      'text<a/>',
      '<![CDATA[x]]><a/>',
      '<a',
      '<a><!-- unfinished',
      '<a><!',
      '<a>&amp</a>',
      '<a>& </a>',
      '<a>&#0;</a>',
      '<a>&#xD800;</a>',
      '<a>&#x110000;</a>',
      '<a>\0</a>',
      '<a b="1" b="2"/>',
      '<a b=1/>',
      '<a b="<"/>',
      '< a/>',
      '<a/',
      `${'<a>'.repeat(65)}${'</a>'.repeat(65)}`,
      Buffer.from('<a>\xff</a>', 'latin1'),
      Buffer.from('<a>\xc3', 'latin1'),
    ]
    for (const sheet of documents) {
      await assertMalformed(assert, buildWorkbook({ sheet }), /invalid XML/)
    }
    const longTag = `<a b="${Buffer.from(
      Array.from({ length: 1_100_000 }, (_, index) => 97 + ((index * index) % 23))
    )}"/>`
    const error = await catchError(() => cellsOf({ sheet: longTag }, { maxCompressionRatio: 5000 }))
    assert.match(error.message, /tag is too long/)
  })

  test('rejects misplaced rows and unreadable cells', async ({ assert }) => {
    const rows = [
      '<row r="0"/>',
      '<row r="x"/>',
      '<row r="1048577"/>',
      '<row r="2"/><row r="2"/>',
      '<row r="3"/><row r="2"/>',
      `<row r="2">${text('A3', 'x')}</row>`,
      `<row r="1">${text('B1', 'x')}${text('A1', 'x')}</row>`,
      `<row r="1">${text('XFE1', 'x')}</row>`,
      `<row r="1">${text('1A', 'x')}</row>`,
      '<row><c><v>abc</v></c></row>',
      '<row><c><v>1e999</v></c></row>',
      '<row><c t="b"><v>2</v></c></row>',
      '<row><c t="s"><v>0</v></c></row>',
      '<row><c t="s"><v>-1</v></c></row>',
      '<row><c t="zz"><v>1</v></c></row>',
    ]
    for (const row of rows) await assertMalformed(assert, buildWorkbook({ rows: row }))
    await assertMalformed(
      assert,
      buildWorkbook({ rows: `<row>${text('A1', 'a_x0000_b')}</row>` }),
      /NUL byte/
    )
  })

  test('supports headerOnRow, hasSheet, formatHeadersUsing, getOriginalHeaders and chunks on .xlsx', async ({
    assert,
  }) => {
    const multiSheet = buildZip([
      {
        name: 'xl/workbook.xml',
        content:
          '<workbook><sheets>' +
          '<sheet name="Report" sheetId="1" r:id="rId1"/>' +
          '<sheet name="Archive" sheetId="2" r:id="rId2"/>' +
          '</sheets></workbook>',
      },
      {
        name: 'xl/_rels/workbook.xml.rels',
        content:
          '<Relationships>' +
          '<Relationship Id="rId1" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/worksheet" Target="worksheets/sheet1.xml"/>' +
          '<Relationship Id="rId2" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/worksheet" Target="worksheets/sheet2.xml"/>' +
          '</Relationships>',
      },
      {
        name: 'xl/worksheets/sheet1.xml',
        content:
          '<worksheet><sheetData>' +
          `<row r="1">${text('A1', 'Quarterly Report')}</row>` +
          `<row r="3">${text('A3', 'Full Name')}${text('B3', 'Email')}</row>` +
          `<row r="4">${text('A4', 'Ada')}${text('B4', 'ada@example.com')}</row>` +
          `<row r="5">${text('A5', 'Grace')}${text('B5', 'grace@example.com')}</row>` +
          `<row r="6">${text('A6', 'Linus')}${text('B6', 'linus@example.com')}</row>` +
          '</sheetData></worksheet>',
      },
      {
        name: 'xl/worksheets/sheet2.xml',
        content: `<worksheet><sheetData><row r="1">${text('A1', 'id')}</row></sheetData></worksheet>`,
      },
    ])

    const reader = SimpleSpreadsheetReader.fromBuffer(multiSheet, { driver })
    assert.isTrue(await reader.hasSheet('Report'))
    assert.isTrue(await reader.hasSheet('Archive'))
    assert.isFalse(await reader.hasSheet('Missing'))
    assert.isFalse(await reader.hasSheet(''))

    const configured = SimpleSpreadsheetReader.fromBuffer(multiSheet, { driver })
      .fromSheetName('Report')
      .headerOnRow(3)
      .normalizeHeaders()
      .formatHeadersUsing((header) => `x_${header}`)
      .limits({ maxRows: 3 })

    assert.deepEqual(await configured.getHeaders(), ['x_full_name', 'x_email'])
    assert.deepEqual(
      await SimpleSpreadsheetReader.fromBuffer(multiSheet, { driver })
        .headerOnRow(3)
        .useHeaders(['a', 'b'])
        .getOriginalHeaders(),
      ['Full Name', 'Email']
    )

    const batches = []
    for await (const batch of configured.chunks(2)) {
      batches.push(batch.map((r) => [r.rowNumber, r.data.x_full_name]))
    }
    assert.deepEqual(batches, [
      [
        [4, 'Ada'],
        [5, 'Grace'],
      ],
      [[6, 'Linus']],
    ])

    // Blank/missing headerOnRow throws E_SPREADSHEET_HEADERS.
    await assert.rejects(
      () => SimpleSpreadsheetReader.fromBuffer(multiSheet, { driver }).headerOnRow(2).toArray(),
      E_SPREADSHEET_HEADERS
    )
    // Exceeding maxRows after headerOnRow throws E_SPREADSHEET_TOO_LARGE.
    await assert.rejects(
      () =>
        SimpleSpreadsheetReader.fromBuffer(multiSheet, { driver })
          .headerOnRow(3)
          .limits({ maxRows: 2 })
          .toArray(),
      E_SPREADSHEET_TOO_LARGE
    )
    // Exceeding preamble cap throws E_SPREADSHEET_TOO_LARGE.
    await assert.rejects(
      () =>
        SimpleSpreadsheetReader.fromBuffer(multiSheet, { driver })
          .headerOnRow(1_002)
          .limits({ maxRows: 5 })
          .toArray(),
      E_SPREADSHEET_TOO_LARGE
    )
  })

  test('preserveEmptyRows() emits empty rows and sparse row gaps in .xlsx while enforcing maxRows', async ({
    assert,
  }) => {
    const sparse = buildWorkbook({
      rows:
        `<row r="1">${text('A1', 'name')}${text('B1', 'email')}</row>` +
        `<row r="2">${text('A2', 'Ada')}${text('B2', 'ada@example.com')}</row>` +
        `<row r="3"/>` +
        `<row r="6">${text('A6', 'Grace')}${text('B6', 'grace@example.com')}</row>`,
    })

    // encoding is CSV-only and ignored on .xlsx (XML is always UTF-8).
    const rows = await SimpleSpreadsheetReader.fromBuffer(sparse, { driver })
      .encoding('windows-1252')
      .preserveEmptyRows()
      .mapValues((v, h) => (v === '' ? `-${h}-` : v))
      .toArray()

    assert.deepEqual(
      rows.map((r) => [r.rowNumber, r.data.name, r.data.email]),
      [
        [2, 'Ada', 'ada@example.com'],
        [3, '-name-', '-email-'],
        [4, '-name-', '-email-'],
        [5, '-name-', '-email-'],
        [6, 'Grace', 'grace@example.com'],
      ]
    )

    // Interaction with headerOnRow(): preamble gap rows before headerOnRow are not emitted.
    const preambleSparse = buildWorkbook({
      rows: `<row r="3">${text('A3', 'name')}</row>` + `<row r="5">${text('A5', 'Ada')}</row>`,
    })
    const preambleRows = await SimpleSpreadsheetReader.fromBuffer(preambleSparse, { driver })
      .headerOnRow(3)
      .preserveEmptyRows()
      .toArray()
    assert.deepEqual(
      preambleRows.map((r) => [r.rowNumber, r.data.name]),
      [
        [4, ''],
        [5, 'Ada'],
      ]
    )

    // DoS protection: sparse jump to row 100,000 fails immediately at maxRows without allocating 100k rows.
    const hugeGap = buildWorkbook({
      rows:
        `<row r="1">${text('A1', 'name')}</row>` +
        `<row r="100000">${text('A100000', 'DoS')}</row>`,
    })
    await assert.rejects(
      () =>
        SimpleSpreadsheetReader.fromBuffer(hugeGap, { driver })
          .preserveEmptyRows()
          .limits({ maxRows: 10 })
          .toArray(),
      E_SPREADSHEET_TOO_LARGE
    )
  })
})
