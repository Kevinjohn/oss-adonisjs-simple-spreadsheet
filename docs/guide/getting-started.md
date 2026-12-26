# Getting started

## Install

```sh
pnpm add https://github.com/Kevinjohn/oss-adonisjs-simple-spreadsheet/releases/download/v0.1.1/kevinjohn-adonisjs-simple-spreadsheet-0.1.1.tgz
```

## Streaming reads

```ts
import { SimpleSpreadsheetReader } from '@kevinjohn/adonisjs-simple-spreadsheet'

const reader = SimpleSpreadsheetReader.fromFile('/tmp/import.csv')
  .normalizeHeaders()
  .trimValues()
  .formulaHandling('reject')
  .limits({ maxBytes: 2 * 1024 * 1024, maxRows: 10_000, maxColumns: 64 })

for await (const row of reader.rows()) {
  console.log(row.rowNumber, row.data)
}
```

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
