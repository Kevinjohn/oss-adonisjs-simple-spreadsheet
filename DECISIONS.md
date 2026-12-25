# Simple Spreadsheet architecture decisions

- **Zero runtime dependencies in v0.1.** RFC 4180 CSV reading, writing and dry-run importing need
  no third-party runtime dependencies. Spreadsheet formats such as `.xlsx` are deferred to a
  separate optional driver in v0.2 once the streaming contract is battle-tested in production; no
  premature driver interface is locked into v0.1.
- **Pull-driven HTTP download streaming.** AdonisJS 7 `response.stream(readable)` begins consuming
  the readable stream after the controller returns. `SimpleSpreadsheetWriter.streamDownload()` uses
  `Readable.from(asyncGenerator)` so rows are generated on demand with socket backpressure and
  automatic generator cleanup on client disconnect, avoiding the 16 KiB `PassThrough` deadlock.
- **Formula checks precede trimming.** `SimpleSpreadsheetReader` and `CsvImporter` evaluate
  `formulaHandling` against raw decoded cells before `trimValues()` so leading tabs, newlines and
  control characters cannot bypass formula detection. Per-column `formulaHandling` overrides allow
  explicitly safe signed numeric or international telephone columns while keeping `'reject'` as the
  default across all other columns.
- **Only known validation errors become row errors.** `CsvImporter` converts only VineJS
  `E_VALIDATION_ERROR` and `E_SPREADSHEET_ROW_VALIDATION` into row-level preview errors. Unexpected
  database or programming exceptions abort the import immediately.
- **Pre-validated apply, caller-owned transactions.** `importer.apply()` validates every row before
  invoking the caller's `commit(rows)` callback. Applications wrap their persistence writes in a
  database transaction inside `commit(rows)` for atomic storage commits.
- **Single-pass vs replayable sources.** `fromFile()`, `fromMultipartFile()`, `fromString()` and
  `fromBuffer()` open fresh streams per iteration so `getHeaders()` followed by `rows()` works
  reliably. `fromStream()` wraps a caller-owned single-pass `AsyncIterable`.
