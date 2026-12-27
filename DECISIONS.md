# Simple Spreadsheet architecture decisions

- **Zero runtime dependencies.** CSV and `.xlsx` are both read and written with Node.js built-ins.
  The `.xlsx` code covers tabular data only (values, sheet names and date formats), which keeps every
  limit on decompression and XML under this package's control instead of behind a third-party parser.
- **Formats are drivers.** `TabularFormatDriver` is the only thing the reader, writer and importer know
  about a file format. CSV is the default driver; `xlsxDriver()` lives in the `./xlsx` entry point, so
  CSV-only applications never load it. File extensions are ignored.
- **Importers recognise the format; readers and writers are told it.** People upload either format to the
  same form, so an importer accepts both unless `formats` says otherwise. It decides from the first four
  bytes, which no text file shares with a workbook, and imports the `.xlsx` code when the first workbook
  arrives. A reader or writer belongs to code that already knows the format, so it takes a `driver`.
- **Workbooks are buffered compressed, streamed decompressed.** A ZIP directory is at the end of the
  file, so up to `maxBytes` of compressed input is held in memory. Entries are decompressed in small
  chunks and limited by the bytes they really produce. The sizes an archive declares are only used to
  refuse it sooner.
- **Formula cells keep both sides.** A driver returns the formula text as the cell and its stored result
  beside it. `'reject'` and `'escape'` act on the formula, as they do for CSV; `'allow'` returns the
  stored result. Nothing is ever evaluated. A filled-down formula's text is only built when it is
  returned, because a small file can ask for a very large amount of it.
- **Dates are text.** Date cells become ISO-8601 strings, because Excel dates have no time zone. Elapsed
  times (`[h]:mm`) and serials that are not real dates, such as Excel's 29 February 1900, stay numbers.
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
- **1-based physical `headerOnRow` with bounded preambles.** `headerOnRow(n)` matches
  `row.rowNumber` and `fromSheet(1)`. Records before row `n` are discarded as preamble without
  counting against `limits.maxRows`, while still enforcing `maxBytes`, `maxColumns`,
  `maxUncompressedBytes` and a preamble cap of `Math.max(limits.maxRows, 1_000)` skipped rows so
  oversized preambles cannot bypass resource bounds. Missing or blank row `n` fails with
  `E_SPREADSHEET_HEADERS`, and combining `headerOnRow()` with `noHeaderRow()` is rejected.
- **Lazy `.xlsx` starter templates.** `importer.buildXlsxTemplate()` and `buildXlsxTemplate()`
  load `./xlsx.js` dynamically on demand, keeping CSV-only applications free of `.xlsx` code.
- **Opt-in CSV character encodings.** UTF-8 with `fatal: true` remains the default so silent
  mojibake never slips through. Callers may opt into any Node.js `TextDecoder` encoding (such as
  `'windows-1252'`, `'iso-8859-1'`, or `'utf-16le'`) on CSV readers and importers; NUL-byte checks
  run on decoded characters after streaming BOM handling, and `encoding` is ignored for `.xlsx`
  because OOXML parts are always UTF-8.
- **Bounded `preserveEmptyRows()`.** Empty CSV lines and empty or sparse gap rows in `.xlsx`
  worksheets count toward `limits.maxRows` as each row is emitted, so large sparse jumps (such as
  `<row r="1048576">`) fail immediately with `E_SPREADSHEET_TOO_LARGE` instead of allocating
  unbounded empty records.
- **Native `Date` writes and bounded `xl/styles.xml`.** Valid `Date` cells serialise as UTC
  ISO-8601 in CSV and Excel 1900-calendar date serials (`yyyy-mm-dd` or `yyyy-mm-dd hh:mm:ss`) in
  `.xlsx` so writing and reading back round-trips cleanly. Invalid `Date` values (and dates outside
  Excel's `1900-01-01..9999-12-31` range for `.xlsx`) throw `InvalidArgumentsException`.
  `xl/styles.xml` is emitted lazily only when dates or styles are used, includes Excel's required
  `none` and `gray125` base fills, deduplicates identical formats, and caps distinct `<cellXfs>`
  entries at `1,024` (`E_SPREADSHEET_TOO_LARGE`) to prevent unbounded style memory growth. Every
  `writeRow()` call validates all cells and preflights style capacity before mutating the stylesheet
  so a rejected row leaves `xl/styles.xml` unchanged. Style and sheet-layout options are rejected
  with `InvalidArgumentsException` on CSV writers, matching `sheetName`, and combining
  `noHeaderRow` with `headerStyle` or `setHeaderStyle()` is rejected. `addNewSheet()` does not
  inherit the previous sheet's `headerStyle`.
