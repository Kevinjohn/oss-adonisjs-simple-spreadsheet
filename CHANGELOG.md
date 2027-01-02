# Changelog

## Unreleased

## 0.2.5 - 2027-01-02

### Changed

- Build and test with patched `minimatch` and `glob` releases. Applications never install them
  through this package, and its published code is unchanged.

## 0.2.4 - 2027-01-01

### Added

- `rejectExtraCells` on `defineImporter()` refuses a CSV row with more cells than the header, even when the extra cells are empty. `skipQuotedBlankRows` skips CSV rows whose cells are all blank, even when they are quoted. Both are off by default.

## 0.2.3 - 2026-12-31

### Fixed

- A rejected first keyed row no longer locks inferred headers or emits a partial header before CSV or `.xlsx` row validation completes.
- Importer templates honor `headerOnRow`. Excel templates also honor numeric sheet selection and report configured names that Excel would change.

## 0.2.2 - 2026-12-29

- Use the existing VineJS dependency floor in importer tests and reject skipped tests.
- Remove an unused development dependency. The package API is unchanged.

## 0.2.1 - 2026-12-27

### Fixed

- Reject combining `noHeaderRow` with `headerStyle` or `setHeaderStyle()` (`E_SPREADSHEET_WRITER_STATE` on `SimpleSpreadsheetWriter` instances and `addNewSheet()`, `InvalidArgumentsException` on `toReadable()` and `streamDownload()`).
- Make `XlsxEncoder.writeRow()` row-level atomic across cell validation and style-cap preflighting (`StyleTable.assertCanRegister()`), so a mid-row failure (for example hitting the 1,024-style limit on a mixed `Date` + styled row, or a NUL byte, formula rejection, or invalid `Date` later in the row) leaves `xl/styles.xml` unchanged.

## 0.2.0 - 2026-12-27

### Added

- Importers accept `.xlsx` workbooks as well as CSV, recognised by content. The `formats` option restricts them, for example `formats: ['csv']`.
- Read and write `.xlsx` workbooks with `xlsxDriver()` from the new `./xlsx` entry point, passed as `driver` to `SimpleSpreadsheetReader` or `SimpleSpreadsheetWriter`. It has no runtime dependencies, and applications that only handle CSV do not load it. See the [`.xlsx` guide](docs/guide/xlsx.md).
- A formula that was filled down is returned in full for every cell, with its references moved, wherever a formula's text is returned: under `'escape'`, or under `'allow'` when the file has no stored result. `rawRecords()` offers it through `sharedFormulas`.
- Choose a sheet with `fromSheet()`, `fromSheetName()` or the importer's `sheet` option, inspect sheets with `getSheetNames()` and `hasSheet()`, write several with `sheetName` and `addNewSheet()`, and rename the active sheet with `nameCurrentSheet()`.
- `headerOnRow(row)` on `SimpleSpreadsheetReader` and `headerOnRow` on `defineImporter()` / `CsvReaderOptions` / `CsvParserOptions` to read headers from a 1-based physical row while discarding bounded preamble rows across CSV and `.xlsx`.
- `noHeaderRow()` on `SimpleSpreadsheetWriter` and `noHeaderRow` on `CsvStreamOptions` (`toReadable()` and `streamDownload()`), plus `Symbol.asyncDispose` on `SimpleSpreadsheetWriter` for `await using`.
- `formatHeadersUsing(formatter)`, `getOriginalHeaders()`, and lazy batch iteration `chunks(size)` on `SimpleSpreadsheetReader`.
- `importer.buildXlsxTemplate()` and standalone `buildXlsxTemplate()` to generate formula-safe `.xlsx` starter templates while keeping `./xlsx` lazily loaded.
- Opt-in CSV character `encoding` (via Node.js `TextDecoder` with `fatal: true`, supporting encodings such as `'windows-1252'`, `'iso-8859-1'`, `'utf-16le'`, and `'utf-16be'`) on `SimpleSpreadsheetReader` and `defineImporter()`.
- `preserveEmptyRows()` across CSV and `.xlsx` (including sparse `.xlsx` row gaps), bounded by `limits.maxRows`.
- Native `Date` cell writing in `CsvCellInput` (UTC ISO-8601 in CSV, Excel 1900-calendar date serials with `yyyy-mm-dd` / `yyyy-mm-dd hh:mm:ss` formats in `.xlsx` that round-trip cleanly back to ISO-8601 strings).
- `.xlsx` column widths (`columnWidths`), header freeze pane (`freezeHeaderRow`), and bounded declarative styling (`headerStyle`, `setHeaderStyle()`, per-row `style`, and per-sheet options on `addNewSheet()`) backed by a lazy, deduplicated `xl/styles.xml` capped at 1,024 distinct styles.
- `SpreadsheetLimits` accepts `maxUncompressedBytes`, `maxCompressionRatio`, `maxEntries` and `maxSharedStrings`, which apply to `.xlsx` only.
- `./types` exports `TabularFormatDriver`, `TabularEncoderOptions`, `SpreadsheetCellStyle`, `SpreadsheetSheetOptions`, `SpreadsheetRowWriteOptions`, and `XlsxTemplateFile`.

### Changed

- **Existing importers now accept `.xlsx` files too.** Set `formats: ['csv']` to keep refusing them.
- `SimpleSpreadsheetWriter.toFile()` checks its options before it opens the file, so an invalid option no longer truncates an existing file.
- Header and writer error messages that apply to every format no longer say "CSV". Error codes are unchanged.
- `SimpleSpreadsheetWriter.close()` waits for a write that is still draining. That write's promise previously never settled.
- `addRow()` on a closed writer always throws `E_SPREADSHEET_WRITER_STATE`, even when the row would also fail the formula check.
- Move the guides and generated API reference to Astro Starlight. The documentation build checks
  local links, assets and heading anchors in the downloadable site.

## 0.1.1 - 2026-12-26

First published release. Version 0.1.0 was prepared but never published. Its
[changelog entry](https://github.com/Kevinjohn/oss-adonisjs-simple-spreadsheet/blob/v0.1.1/CHANGELOG.md) lists what the
package contains.

### Fixed

- `CsvImporter.preview()` and `CsvImporter.apply()` reject a row that has values beyond the declared headers with `E_SPREADSHEET_MALFORMED` and its `rowNumber`, as `SimpleSpreadsheetReader` already does. Such a row was previously imported with its values in the wrong columns. Trailing blank cells and quoted commas are still accepted.
- Reading a CSV that contains a NUL byte fails with `E_SPREADSHEET_MALFORMED`, and a NUL delimiter is refused.

### Changed

- `mapHeaders` accepts an optional `{ delimiter }`. When a comma-delimited import receives a semicolon-delimited header row, `E_SPREADSHEET_HEADERS` now says so.

## 0.1.0 - 2026-12-25

- Initial release of `@kevinjohn/adonisjs-simple-spreadsheet`.
- Streaming RFC 4180 CSV parser (`parseCsvText`, `SimpleSpreadsheetReader`) with fatal UTF-8 decoding, chunk-boundary safety, lazy `fromFile()` handles, prototype-safe null-prototype row objects, duplicate header detection, and strict byte/row/column bounds.
- OWASP CSV formula-injection protection (`hasFormulaPrefix`, `escapeFormulaCell`, `applyFormulaHandling`) detecting ASCII, full-width and control/format-prefixed triggers before trimming.
- Pull-driven HTTP download streaming (`SimpleSpreadsheetWriter.streamDownload`, `SimpleSpreadsheetWriter.toReadable`) and push-based `toMemory()` / `toFile()` / `toWritable()` writers with persistent stream error and close handling.
- Declarative dry-run `CsvImporter` / `defineImporter` supporting header aliases, optional VineJS row validation, per-column `formulaHandling`, duplicate classification, pre-validated `apply()` with attached `.preview`, and starter CSV template generation.
