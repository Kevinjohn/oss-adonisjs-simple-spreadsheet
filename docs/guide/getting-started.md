# Getting started

## Install

```sh
pnpm add https://github.com/Kevinjohn/oss-adonisjs-simple-spreadsheet/releases/download/v0.1.1/kevinjohn-adonisjs-simple-spreadsheet-0.1.1.tgz
```

## Streaming reads

```ts
import { SimpleSpreadsheetReader } from '@kevinjohn/adonisjs-simple-spreadsheet'

const reader = SimpleSpreadsheetReader.fromFile('/tmp/import.csv')
  .headerOnRow(1)
  .normalizeHeaders()
  .formatHeadersUsing((header) => header.trim())
  .trimValues()
  .formulaHandling('reject')
  .limits({ maxBytes: 2 * 1024 * 1024, maxRows: 10_000, maxColumns: 64 })

for await (const batch of reader.chunks(100)) {
  console.log(batch.length, batch[0].rowNumber, batch[0].data)
}
```

Use `getOriginalHeaders()` to inspect the file's headers even when `useHeaders()` is configured.
On writers, call `noHeaderRow()` (or pass `{ noHeaderRow: true }` to `toReadable()` /
`streamDownload()`) to omit header lines while keeping keyed column order, and use `await using`
with `SimpleSpreadsheetWriter` to finalise files automatically via `Symbol.asyncDispose`.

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
