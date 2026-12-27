# Changelog

## Unreleased

### Added

- Importers accept `.xlsx` workbooks as well as CSV, recognised by content. The `formats` option restricts them, for example `formats: ['csv']`.
- Read and write `.xlsx` workbooks with `xlsxDriver()` from the new `./xlsx` entry point, passed as `driver` to `SimpleSpreadsheetReader` or `SimpleSpreadsheetWriter`. It has no runtime dependencies, and applications that only handle CSV do not load it. See the [`.xlsx` guide](docs/guide/xlsx.md).
- A formula that was filled down is returned in full for every cell, with its references moved, wherever a formula's text is returned: under `'escape'`, or under `'allow'` when the file has no stored result. `rawRecords()` offers it through `sharedFormulas`.
- Choose a sheet with `fromSheet()`, `fromSheetName()` or the importer's `sheet` option, and list them with `getSheetNames()`. Write several with `sheetName` and `addNewSheet()`.
- `SpreadsheetLimits` accepts `maxUncompressedBytes`, `maxCompressionRatio`, `maxEntries` and `maxSharedStrings`, which apply to `.xlsx` only.
- `./types` exports `TabularFormatDriver`, the contract behind the built-in CSV format and `xlsxDriver()`.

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
