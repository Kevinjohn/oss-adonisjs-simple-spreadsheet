# Getting started

## Install

```sh
pnpm add https://github.com/Kevinjohn/oss-adonisjs-simple-spreadsheet/releases/download/v0.2.1/kevinjohn-adonisjs-simple-spreadsheet-0.2.1.tgz
```

## Streaming reads

```ts
import { SimpleSpreadsheetReader } from '@kevinjohn/adonisjs-simple-spreadsheet'

const reader = SimpleSpreadsheetReader.fromFile('/tmp/import.csv')
  .encoding('utf-8')
  .headerOnRow(1)
  .preserveEmptyRows()
  .normalizeHeaders()
  .formatHeadersUsing((header) => header.trim())
  .trimValues()
  .formulaHandling('reject')
  .limits({ maxBytes: 2 * 1024 * 1024, maxRows: 10_000, maxColumns: 64 })

for await (const batch of reader.chunks(100)) {
  console.log(batch.length, batch[0].rowNumber, batch[0].data)
}
```

UTF-8 with fatal decoding is the default. Call `.encoding('windows-1252')`, `.encoding('iso-8859-1')`,
or `.encoding('utf-16le')` when reading legacy CSV exports (ignored for `.xlsx`, whose XML is always
UTF-8). Call `.preserveEmptyRows()` to keep blank lines in CSV files and empty or skipped rows in
`.xlsx` sheets; preserved empty rows map every header to `''` and count toward `limits.maxRows`.

Use `getOriginalHeaders()` to inspect the file's headers even when `useHeaders()` is configured.
`SimpleSpreadsheetWriter` accepts `string`, `number`, `boolean`, `Date`, `null`, and `undefined`
cell values (formatting `Date` values as UTC ISO-8601 in CSV, or native date serials in `.xlsx`,
and rejecting invalid `Date` instances with `InvalidArgumentsException`).
On writers, call `noHeaderRow()` (or pass `{ noHeaderRow: true }` to `toReadable()` /
`streamDownload()`) to omit header lines while keeping keyed column order (`noHeaderRow` cannot be
combined with `addHeader()`, `headerStyle`, or `setHeaderStyle()`), and use `await using` with
`SimpleSpreadsheetWriter` to finalise files automatically via `Symbol.asyncDispose`.

## Pull-driven HTTP downloads

```ts
import type { HttpContext } from '@adonisjs/core/http'
import { SimpleSpreadsheetWriter } from '@kevinjohn/adonisjs-simple-spreadsheet'

export default class ExportsController {
  async index({ response }: HttpContext) {
    SimpleSpreadsheetWriter.streamDownload(response, 'clients.csv', streamRows(), {
      headers: ['name', 'email'],
      formulaHandling: 'escape',
    })
  }
}
```
