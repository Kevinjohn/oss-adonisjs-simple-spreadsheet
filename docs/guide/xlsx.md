# Excel workbooks (.xlsx)

Importers accept `.xlsx` files as well as CSV without any setup. For the reader and writer, pass
`xlsxDriver()` from its own entry point. Applications that only handle CSV never load the `.xlsx` code,
and it has no dependencies of its own.

## Import an upload

```ts
import type { HttpContext } from '@adonisjs/core/http'
import { defineImporter } from '@kevinjohn/adonisjs-simple-spreadsheet'

const clientsImporter = defineImporter({
  columns: {
    name: { required: true, aliases: ['Company Name'] },
    balance: { formulaHandling: 'allow' },
  },
})

export default class ClientImportsController {
  async store({ request, response }: HttpContext) {
    const file = request.file('clients', { size: '2mb', extnames: ['csv', 'xlsx', 'zip'] })
    if (!file || !file.isValid) return response.badRequest({ errors: file?.errors })

    return clientsImporter.preview(file, undefined)
  }
}
```

Keep `'zip'` in `extnames`. An `.xlsx` file is a ZIP archive, and AdonisJS decides an upload's type from
the first piece of it to arrive. When that piece is small, as it can be on a slow connection, a genuine
workbook is reported as `zip`. Other ZIP files still fail in the importer.

The importer recognises the format from the file's content, not its name. An older `.xls` file or a
password-protected workbook fails with `E_SPREADSHEET_MALFORMED` and a message that tells the user what
to save instead.

To accept only one format, set `formats`:

```ts
const csvOnly = defineImporter({ formats: ['csv'], columns: { name: { required: true } } })
const xlsxOnly = defineImporter({ formats: ['xlsx'], columns: { name: { required: true } } })
```

The other format then fails with `E_SPREADSHEET_MALFORMED`. Set `extnames` on the upload to match: `['csv']`,
or `['xlsx', 'zip']`.

`buildTemplate()` writes CSV and throws on an importer that does not accept CSV. Use
`await importer.buildXlsxTemplate()` (or standalone `buildXlsxTemplate()`) to generate a
formula-safe `.xlsx` starter template; it loads the `.xlsx` driver lazily and throws when the
importer does not accept `.xlsx`.

## Read rows

```ts
import { SimpleSpreadsheetReader } from '@kevinjohn/adonisjs-simple-spreadsheet'
import { xlsxDriver } from '@kevinjohn/adonisjs-simple-spreadsheet/xlsx'

const reader = SimpleSpreadsheetReader.fromFile('/path/to/clients.xlsx', { driver: xlsxDriver() })

await reader.getSheetNames() // ['Clients', 'Archive']
await reader.hasSheet('Clients') // true

for await (const row of reader.fromSheetName('Clients').headerOnRow(2).rows()) {
  console.log(row.rowNumber, row.data)
}
```

The first worksheet is read by default. `fromSheet(2)` selects by position, starting at 1; an importer
takes the same choice as `sheet: 2` or `sheet: 'Clients'`, and ignores it for CSV files. Hidden worksheets count, chart sheets do not. Call `preserveEmptyRows()` to emit empty `<row>` elements and skipped row gaps instead of dropping them (every emitted empty row counts toward `limits.maxRows`).

Every value arrives as a string, as it does from CSV. A number whose date format depends on a condition,
such as `[>=100]yyyy;0`, stays a number.

| Cell               | Value                                                             |
| ------------------ | ----------------------------------------------------------------- |
| Text               | The text, without formatting                                      |
| Number             | `'1234.5'`, without currency symbols, separators or percent signs |
| Date               | `'2024-02-29'`, or `'2024-02-29T13:45:00'` when it has a time     |
| Time of day        | `'13:45:00'`                                                      |
| Elapsed (`[h]:mm`) | The number of days, such as `'1.5'`                               |
| Boolean            | `'true'` or `'false'`                                             |
| Error              | `'#N/A'`, `'#REF!'` and so on                                     |
| Empty              | `''`; later cells keep their columns                              |

A value to the right of the last header fails with `E_SPREADSHEET_MALFORMED`, because no column could
receive it. Excel's own CSV export pads the header row, so the same note beside a table passes there.

## Formulas

Formulas are never evaluated. `formulaHandling` decides what a formula cell returns:

| Handling   | `=SUM(A1:A2)` with a stored result of `3`                        |
| ---------- | ---------------------------------------------------------------- |
| `'reject'` | `E_SPREADSHEET_FORMULA`, or a row error in an importer's preview |
| `'escape'` | `"'=SUM(A1:A2)"`                                                 |
| `'allow'`  | `'3'`, or `'=SUM(A1:A2)'` when the file has no stored result     |

When a formula is filled down, Excel can store its text once. The cells below still return their own
formula, such as `=A3*B3` under `=A2*B2`. If the file is missing the text, `'escape'` returns only
`'=`. Text built for these cells counts towards `maxUncompressedBytes` only when it is returned, so it
does not hold back stored results. A row whose formulas all show nothing is skipped like any other blank row.

As with CSV, importers reject by default and the raw reader allows. The same check covers any text that
starts like a formula, including negative numbers, so set `formulaHandling: 'allow'` on signed numeric
columns.

## Send a download

```ts
import type { HttpContext } from '@adonisjs/core/http'
import { SimpleSpreadsheetWriter } from '@kevinjohn/adonisjs-simple-spreadsheet'
import { xlsxDriver } from '@kevinjohn/adonisjs-simple-spreadsheet/xlsx'

export default class ExportsController {
  async index({ response }: HttpContext) {
    SimpleSpreadsheetWriter.streamDownload(response, 'clients.xlsx', streamRows(), {
      driver: xlsxDriver(),
      headers: ['name', 'email', 'created_at'],
      sheetName: 'Clients',
      columnWidths: [24, 32, 20],
      freezeHeaderRow: true,
      headerStyle: { bold: true, backgroundColor: '#1E293B', fontColor: '#FFFFFF' },
    })
  }
}
```

Numbers, booleans, and `Date` instances keep their native Excel types (`Date` values become Excel
1900-calendar date serials formatted as `yyyy-mm-dd` for UTC midnight or `yyyy-mm-dd hh:mm:ss` for
timestamps, round-tripping back to matching ISO-8601 strings on read; invalid or out-of-range dates
outside `1900-01-01..9999-12-31` throw `InvalidArgumentsException`). Text goes through
`formulaHandling`, which escapes by default. No formula cell is ever written. The writer refuses NUL
bytes in headers and cells because the reader rejects them.

For several sheets with per-sheet widths, freeze panes, and declarative styling, use a writer:

```ts
const writer = SimpleSpreadsheetWriter.toFile('/tmp/report.xlsx', {
  driver: xlsxDriver(),
  sheetName: 'Clients',
  columnWidths: [24, 32],
  freezeHeaderRow: true,
}).setHeaderStyle({ bold: true, backgroundColor: '#F1F5F9' })

writer.nameCurrentSheet('Active Clients')
await writer.addRows(clients)
await writer.addNewSheet('Contacts', {
  columnWidths: { 1: 28, 2: 20 },
  freezeHeaderRow: true,
  headerStyle: { bold: true },
})
await writer.addRows(contacts, { style: { wrapText: true } })
await writer.close()
```

Plain unstyled workbooks without `Date` cells omit `xl/styles.xml`. When dates or styles are used,
unique `<cellXfs>` entries are deduplicated and bounded at `1,024` distinct styles per workbook, and
a failed `addRow()` leaves the stylesheet unchanged. Style and sheet-layout options
(`columnWidths`, `freezeHeaderRow`, `headerStyle`, `setHeaderStyle()`, and per-row `style`) are
`.xlsx`-only and throw `InvalidArgumentsException` on CSV writers.

`addNewSheet()` starts the new sheet without inheriting the previous sheet's `headerStyle`; pass
`headerStyle` in `addNewSheet(name, options)` or call `setHeaderStyle()` before writing rows to the
new sheet. Combining `noHeaderRow()` with `headerStyle` or `setHeaderStyle()` throws
`E_SPREADSHEET_WRITER_STATE` (or `InvalidArgumentsException` on `toReadable()` / `streamDownload()`).

Characters Excel forbids in a sheet name become `_`, and names are cut to 31 characters. A workbook is
only complete after `close()`, so `toBuffer()` throws before it. Use `toBuffer()` for workbook bytes.
An in-memory writer's `toString()` returns an empty string before any output and throws once the
writer has produced binary data.

## Limits

A small `.xlsx` file can expand into a very large one. Reading stops with `E_SPREADSHEET_TOO_LARGE` as
soon as any of these is passed:

| Limit                  | Default | Applies to                                                            |
| ---------------------- | ------- | --------------------------------------------------------------------- |
| `maxBytes`             | 2 MiB   | The uploaded file                                                     |
| `maxUncompressedBytes` | 20 MiB  | The decompressed archive, and separately the text its cells expand to |
| `maxCompressionRatio`  | 100     | Each archive entry, once it has produced more than 64 KiB             |
| `maxEntries`           | 256     | Files inside the archive                                              |
| `maxSharedStrings`     | 100,000 | Entries in the workbook's shared text table                           |
| `maxRows`              | 10,000  | Data rows in the sheet                                                |
| `maxColumns`           | 64      | Columns holding a value                                               |

```ts
reader.limits({ maxBytes: 5 * 1024 * 1024, maxUncompressedBytes: 60 * 1024 * 1024 })
```

The reader holds up to `maxBytes` of the file in memory and reads rows in small pieces. Document type and entity
declarations, unsafe entry names, encrypted entries and damage to the parts being read fail with
`E_SPREADSHEET_MALFORMED`.

As with CSV, a fault near the end of a file is found after `rows()` has delivered the rows before it.
`importer.apply()` reads the selected sheet before it commits anything. It does not validate the contents
of other sheets.

## Not supported

Legacy `.xls`, `.ods`, macros, password-protected workbooks, formula evaluation, images, charts,
pivot tables, and reading visual cell formatting from `.xlsx` (declarative write-side header/row
styles, number formats, column widths and header freeze panes are supported on export).
