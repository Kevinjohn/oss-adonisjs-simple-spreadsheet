# Simple Spreadsheet for AdonisJS

[![coverage](https://codecov.io/gh/Kevinjohn/oss-adonisjs-simple-spreadsheet/branch/main/graph/badge.svg)](https://app.codecov.io/gh/Kevinjohn/oss-adonisjs-simple-spreadsheet)
[![checks](https://github.com/Kevinjohn/oss-adonisjs-simple-spreadsheet/actions/workflows/checks.yml/badge.svg?branch=main)](https://github.com/Kevinjohn/oss-adonisjs-simple-spreadsheet/actions/workflows/checks.yml)
[![Node.js 24.11.1+](https://img.shields.io/badge/node-%3E%3D24.11.1-339933)](package.json)
[![AdonisJS 7](https://img.shields.io/badge/AdonisJS-7-5a45ff)](https://adonisjs.com)

> Pre-release (`0.1.1`). Installed from GitHub releases; not published to npm.

Streaming, bounded, formula-safe CSV and `.xlsx` reading, writing and dry-run importing for AdonisJS 7
applications (inspired by Laravel's `spatie/simple-excel` and `maatwebsite/excel`):

- Lazy RFC 4180 streaming reader (`SimpleSpreadsheetReader`) with `chunks()`, `headerOnRow()`, `formatHeadersUsing()`, opt-in CSV `encoding()`, `preserveEmptyRows()` and strict byte, row and column bounds
- Pull-driven HTTP download streaming (`SimpleSpreadsheetWriter.streamDownload`) that never deadlocks on large exports, plus `noHeaderRow()` and `Symbol.asyncDispose`
- OWASP CSV formula-injection protection on both read and write (`reject`, `escape`, `allow`)
- `.xlsx` support with zip-bomb, XML and sheet limits, `hasSheet()`, `nameCurrentSheet()`, native `Date` cells, column widths, freeze panes, bounded declarative styles, and lazy `.xlsx` template generation (`buildXlsxTemplate()`), loaded only when used
- Declarative dry-run `preview()` and pre-validated `apply()` importer (`defineImporter` / `CsvImporter`)

## Why use it

- **Zero runtime dependencies.** Strict RFC 4180 parser and writer with fatal UTF-8 decoding,
  BOM handling, chunk-boundary safety, and null-prototype row records.
- **No controller stream deadlocks.** `SimpleSpreadsheetWriter.streamDownload` yields a pull-driven
  `Readable` stream backed by an async generator, honouring HTTP socket backpressure and cleaning up
  producers on client disconnect.
- **Formula safety by default.** Rejects formula triggers on import (`=`, `+`, `-`, `@`, full-width
  variants, leading tab/CR/LF and Unicode control/format prefixes) before trimming, and escapes them
  on export.
- **Dry-run preview before mutation.** `defineImporter` maps header aliases, validates rows with
  optional `@vinejs/vine` or custom callbacks, classifies duplicates, and refuses `apply()` with
  `E_SPREADSHEET_VALIDATION` (carrying `error.preview`) if any row fails.

## Install

Requires Node.js 24.11.1+, `@adonisjs/core ^7.0.0`, and optionally `@vinejs/vine ^4.0.0`
([0.1.1 release notes](https://github.com/Kevinjohn/oss-adonisjs-simple-spreadsheet/releases/tag/v0.1.1)):

```sh
pnpm add https://github.com/Kevinjohn/oss-adonisjs-simple-spreadsheet/releases/download/v0.1.1/kevinjohn-adonisjs-simple-spreadsheet-0.1.1.tgz
```

## Stream CSV reads

```ts
import { SimpleSpreadsheetReader } from '@kevinjohn/adonisjs-simple-spreadsheet'

const reader = SimpleSpreadsheetReader.fromFile('/path/to/clients.csv')
  .normalizeHeaders()
  .trimValues()
  .formulaHandling('reject')
  .limits({ maxBytes: 2 * 1024 * 1024, maxRows: 10_000, maxColumns: 64 })

for await (const row of reader.rows()) {
  console.log(row.rowNumber, row.data.company_name)
}
```

`fromFile()` opens lazily per iteration and closes the handle in `finally`. Readers created with
`fromStream()` wrap a single-pass async iterable; use `fromFile()`, `fromBuffer()`, `fromString()`
or `fromMultipartFile()` when reading headers before iterating rows.

## Stream CSV downloads

```ts
import type { HttpContext } from '@adonisjs/core/http'
import { SimpleSpreadsheetWriter } from '@kevinjohn/adonisjs-simple-spreadsheet'

export default class ExportsController {
  async index({ response }: HttpContext) {
    SimpleSpreadsheetWriter.streamDownload(response, 'clients.csv', streamClientsFromDatabase(), {
      headers: ['name', 'email'],
      bom: true,
      formulaHandling: 'escape',
    })
  }
}
```

`streamDownload` sets `Content-Type: text/csv; charset=utf-8`, sanitized `Content-Disposition`,
`X-Content-Type-Options: nosniff` and `Cache-Control: no-store`.

## Excel workbooks

Importers accept CSV and `.xlsx` files, recognised by content; `formats: ['csv']` restricts them. For the
reader and writer, pass `xlsxDriver()`. Available from the first release after 0.1.1:

```ts
import {
  SimpleSpreadsheetReader,
  SimpleSpreadsheetWriter,
} from '@kevinjohn/adonisjs-simple-spreadsheet'
import { xlsxDriver } from '@kevinjohn/adonisjs-simple-spreadsheet/xlsx'

const reader = SimpleSpreadsheetReader.fromFile('/path/to/clients.xlsx', { driver: xlsxDriver() })
  .fromSheetName('Clients')
  .formulaHandling('reject')

SimpleSpreadsheetWriter.streamDownload(response, 'clients.xlsx', streamClientsFromDatabase(), {
  driver: xlsxDriver(),
  sheetName: 'Clients',
})
```

The [`.xlsx` guide](docs/guide/xlsx.md) covers uploads, dates, formulas and limits.

## Declarative dry-run importer

```ts
import vine from '@vinejs/vine'
import { defineImporter } from '@kevinjohn/adonisjs-simple-spreadsheet'

const clientsImporter = defineImporter({
  columns: {
    name: { required: true, aliases: ['Company Name'], example: 'Acme Ltd' },
    phone: { formulaHandling: 'allow', example: '+44 20 7946 0000' },
    email: { required: true, aliases: ['Contact Email'], example: 'ops@acme.example' },
  },
  rowValidator: vine.create(
    vine.object({
      name: vine.string().trim().minLength(1),
      phone: vine.string().trim().optional(),
      email: vine.string().trim().email(),
    })
  ),
  classify(validated, existingEmails: Set<string>) {
    if (existingEmails.has(validated.email.toLowerCase())) {
      return { kind: 'skip', reason: 'Already exists.' }
    }
    return { kind: 'create', value: validated }
  },
})

const preview = await clientsImporter.preview(csvSource, existingEmails)
const result = await clientsImporter.apply(csvSource, existingEmails, async (rows) => {
  await db.transaction(async (trx) => {
    await Client.createMany(rows, { client: trx })
  })
})
```

## Errors

Import typed exceptions individually or through the `errors` namespace:

| Export alias                   | Status | When raised                                                                                                                 |
| ------------------------------ | ------ | --------------------------------------------------------------------------------------------------------------------------- |
| `E_SPREADSHEET_TOO_LARGE`      | `413`  | Input exceeds a configured limit, or a written cell or row exceeds what Excel accepts                                       |
| `E_SPREADSHEET_MALFORMED`      | `400`  | Malformed quotes, invalid UTF-8, ragged rows with unexpected extra cells, or a file that is not a readable `.xlsx` workbook |
| `E_SPREADSHEET_HEADERS`        | `400`  | Missing header row, duplicate/colliding headers, missing required column, or zero matched columns                           |
| `E_SPREADSHEET_FORMULA`        | `400`  | Cell or header begins with a formula trigger under `'reject'` handling                                                      |
| `E_SPREADSHEET_ROW_VALIDATION` | `400`  | Thrown inside custom `validateRow` to record a row-level validation error                                                   |
| `E_SPREADSHEET_VALIDATION`     | `400`  | `importer.apply()` called when one or more rows failed validation (includes `.preview`)                                     |
| `E_SPREADSHEET_WRITER_STATE`   | `500`  | Writer lifecycle misuse (writing after `close()`, concurrent writes, or `addHeader()` after rows)                           |

Invalid developer configuration (for example multi-character delimiters, negative limits, or
colliding column aliases) throws `InvalidArgumentsException` from `@adonisjs/core/exceptions`.

## Supported versions

- Node.js `>=24.11.1`
- `@adonisjs/core` `^7.0.0`
- `@vinejs/vine` `^4.0.0` (optional)
- TypeScript `^5.9.3 || ^6.0.3` (optional)

## Where to go next

- [Searchable documentation](https://kevinjohn.github.io/oss-adonisjs-simple-spreadsheet/) and [documentation on GitHub](docs/README.md) cover streaming reads, pull-driven downloads, dry-run importers and the generated API reference.
- **User stories**: [user-stories/README.md](user-stories/README.md) — source-reviewed contracts for reading, writing and importing.
- **Design decisions**: [DECISIONS.md](DECISIONS.md) — streaming semantics, formula protection and `.xlsx` support.
- **Project files**: [CHANGELOG.md](CHANGELOG.md), [CONTRIBUTING.md](.github/CONTRIBUTING.md), [SECURITY.md](.github/SECURITY.md).

## License

[MIT](LICENSE.md)
