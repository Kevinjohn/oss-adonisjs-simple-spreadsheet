# Changelog

## 0.1.0 - 2026-12-25

- Initial release of `@kevinjohn/adonisjs-simple-spreadsheet`.
- Streaming RFC 4180 CSV parser (`parseCsvText`, `SimpleSpreadsheetReader`) with fatal UTF-8 decoding, chunk-boundary safety, lazy `fromFile()` handles, prototype-safe null-prototype row objects, duplicate header detection, and strict byte/row/column bounds.
- OWASP CSV formula-injection protection (`hasFormulaPrefix`, `escapeFormulaCell`, `applyFormulaHandling`) detecting ASCII, full-width and control/format-prefixed triggers before trimming.
- Pull-driven HTTP download streaming (`SimpleSpreadsheetWriter.streamDownload`, `SimpleSpreadsheetWriter.toReadable`) and push-based `toMemory()` / `toFile()` / `toWritable()` writers with persistent stream error and close handling.
- Declarative dry-run `CsvImporter` / `defineImporter` supporting header aliases, optional VineJS row validation, per-column `formulaHandling`, duplicate classification, pre-validated `apply()` with attached `.preview`, and starter CSV template generation.
