# Declarative importer

Use `defineImporter` to declare column aliases, formula handling, row validation and duplicate
classification once, then reuse the `CsvImporter` across preview, apply and template endpoints.

```ts
import vine from '@vinejs/vine'
import { defineImporter } from '@kevinjohn/adonisjs-simple-spreadsheet'

export const clientsImporter = defineImporter({
  columns: {
    name: { required: true, aliases: ['Company Name'], example: 'Acme Ltd' },
    phone: { formulaHandling: 'allow', example: '+44 20 7946 0000' },
    email: { required: true, aliases: ['Contact Email'], example: 'ops@acme.example' },
  },
  rowValidator: vine.compile(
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
```

## Accepted formats

An importer accepts CSV and `.xlsx` files, and recognises each from its content. Strings are always CSV.
Use `formats` to accept only one:

```ts
const csvOnly = defineImporter({ formats: ['csv'], columns: { name: { required: true } } })
```

The other format then fails with `E_SPREADSHEET_MALFORMED` and a message that says how to save the file.
Anything that is not a workbook is read as CSV, so an image or a PDF fails with an ordinary CSV or header
error; use `extnames` on the upload to refuse those first. The [`.xlsx` guide](xlsx.md) covers uploads,
sheets, dates and formulas.

## Strict CSV rows

Two CSV settings are off by default. They do not affect `.xlsx` files or a custom `driver`.

```ts
const strict = defineImporter({
  columns: { name: { required: true }, role: {} },
  rejectExtraCells: true,
  skipQuotedBlankRows: true,
})
```

- `rejectExtraCells` refuses any row with more cells than the header. By default a row is refused only
  when an extra cell has a value, which lets `Doe, Jane,` import as the name `Doe` with the role `Jane`.
  The `E_SPREADSHEET_MALFORMED` message gives the row number and how to fix the row. Spreadsheet
  programs often write empty cells at the end of a row, and this setting refuses those rows too.
- `skipQuotedBlankRows` skips rows such as `"",""`, above the header as well as below it. By default
  only unquoted blank rows are skipped.

## Preamble rows, encoding and starter templates

Set `headerOnRow` (1-based physical row number) when uploaded reports contain title or metadata lines
above the column headers. Set `encoding` (for example `'windows-1252'` or `'utf-16le'`) to accept
non-UTF-8 CSV uploads. `.xlsx` workbooks always decode as UTF-8 regardless of `encoding`.

Generate starter files with `importer.buildTemplate()` (CSV) or `await importer.buildXlsxTemplate()`
(Excel). Each places the headers on `headerOnRow` and respects the reader's preamble limit. The CSV
template returns text. When serving it as a download, encode the bytes using the importer's encoding.

For a numeric worksheet selection, the template includes blank worksheets before the selected one.
Use the `sheetName` option to name the selected worksheet. If Excel would change the importer's
configured worksheet name, template generation fails unless you supply an override. For example,
`await importer.buildXlsxTemplate({ sheetName: 'Clients' })` names the worksheet `Clients`.
Configure the importer that reads the file to select that name or the worksheet's position.
