import type { Readable } from 'node:stream'

/**
 * Strategy for handling cells that begin with spreadsheet formula triggers (`=`, `+`, `-`, `@`,
 * their full-width equivalents, or leading tab, carriage return, line feed or control characters).
 *
 * - `'reject'`: throw or report `E_SPREADSHEET_FORMULA` when a trigger is encountered.
 * - `'escape'`: prefix the cell with a single quote (`'`) so spreadsheets render it as literal text.
 * - `'allow'`: leave the cell untouched. An `.xlsx` formula cell gives its stored result, or its
 *   formula text when the file has none.
 */
export type FormulaHandling = 'reject' | 'escape' | 'allow'

/** Byte, row, column and archive bounds enforced while reading a spreadsheet. */
export interface SpreadsheetLimits {
  /** Maximum byte count accepted across the entire input (compressed, for `.xlsx`). Defaults to 2 MiB. */
  maxBytes?: number
  /** Maximum number of data rows (excluding the header row when present). Defaults to 10_000. */
  maxRows?: number
  /** Maximum number of columns per row. Defaults to 64. */
  maxColumns?: number
  /**
   * `.xlsx` only: maximum decompressed bytes across the archive, and separately the maximum
   * characters of cell text one sheet may expand to. Defaults to 20 MiB.
   */
  maxUncompressedBytes?: number
  /**
   * `.xlsx` only: maximum decompressed-to-compressed ratio of one archive entry, checked once the
   * entry has produced more than 64 KiB. Defaults to 100.
   */
  maxCompressionRatio?: number
  /** `.xlsx` only: maximum number of archive entries. Defaults to 256. */
  maxEntries?: number
  /** `.xlsx` only: maximum number of entries in the shared string table. Defaults to 100_000. */
  maxSharedStrings?: number
}

/** Raw cell types accepted when serialising rows. */
export type CsvCellInput = string | number | boolean | Date | null | undefined

/** Declarative cell and row formatting options for `.xlsx` exports. */
export interface SpreadsheetCellStyle {
  /** Bold font weight. */
  bold?: boolean
  /** Italic font style. */
  italic?: boolean
  /** 6-digit hex RGB font color (optional leading `#`, for example `'#FFFFFF'` or `'1E293B'`). */
  fontColor?: string
  /** 6-digit hex RGB solid fill background color (optional leading `#`). */
  backgroundColor?: string
  /** Wrap cell text onto multiple lines. */
  wrapText?: boolean
  /** Horizontal cell alignment. */
  align?: 'left' | 'center' | 'right'
  /** Optional simple Excel number format code (for example `'#,##0.00'` or `'0.0%'`). */
  numFmt?: string
}

/** Per-sheet layout and header styling options for `.xlsx` exports. */
export interface SpreadsheetSheetOptions {
  /**
   * Column widths in Excel character units (`1..255`). Accepts either a 0-based array
   * (`[20, undefined, 30]`) or a 1-based column-index map (`{ 1: 20, 3: 30 }`).
   */
  columnWidths?: readonly (number | undefined)[] | Readonly<Record<number, number>>
  /** Freeze row 1 (`ySplit="1"`, `topLeftCell="A2"`) so headers stay visible while scrolling. */
  freezeHeaderRow?: boolean
  /**
   * Declarative style applied to the sheet's header row (`.xlsx` only). Not inherited across
   * `addNewSheet()`, and cannot be combined with `noHeaderRow`.
   */
  headerStyle?: SpreadsheetCellStyle
}

/** Optional per-row write options accepted by `addRow()` and `addRows()`. */
export interface SpreadsheetRowWriteOptions {
  /** Declarative style applied to cells in this row (`.xlsx` only). */
  style?: SpreadsheetCellStyle
}

/** Input shape accepted by `SimpleSpreadsheetReader` and `CsvImporter`. */
export type CsvSourceInput =
  string | Uint8Array | Buffer | Readable | AsyncIterable<string | Uint8Array> | MultipartFileLike

/** Minimal structural shape matching an AdonisJS `MultipartFile`. */
export interface MultipartFileLike {
  tmpPath?: string
  clientName?: string
}

/** One parsed raw record from the CSV parser with its 1-based physical starting line number. */
export interface RawCsvRecord {
  rowNumber: number
  cells: string[]
}

/** One raw record yielded by a `TabularFormatDriver`. */
export interface RawTabularRecord extends RawCsvRecord {
  /**
   * Results stored next to formula cells, by 0-based cell index. `cells` holds the formula text
   * (`=SUM(A1:A2)`); readers use the stored result instead only under `formulaHandling: 'allow'`.
   */
  cachedValues?: ReadonlyMap<number, string>
  /**
   * Builds the full text of formulas that `cells` holds only as `=`, by 0-based cell index. A
   * workbook can store the text of a filled-down formula once, in the first cell. Each call counts
   * towards `maxUncompressedBytes`.
   */
  sharedFormulas?: ReadonlyMap<number, () => string>
}

/** One structured row yielded by `SimpleSpreadsheetReader.rows()`. */
export interface CsvRowRecord {
  rowNumber: number
  data: Record<string, string>
}

/** Options for `SimpleSpreadsheetReader`. */
export interface CsvReaderOptions {
  /** File format driver, such as `xlsxDriver()` from the `./xlsx` entry point. Defaults to CSV. */
  driver?: TabularFormatDriver
  /** CSV only. Single-character field delimiter. Defaults to `','`. */
  delimiter?: string
  /**
   * CSV only. Character encoding accepted by Node.js `TextDecoder` (for example `'windows-1252'`,
   * `'iso-8859-1'`, or `'utf-16le'`). Ignored for `.xlsx` files, whose XML is always UTF-8.
   * Defaults to `'utf-8'`.
   */
  encoding?: string
  /**
   * 1-based physical row number containing the header row. Records before this row are discarded
   * as preamble. Defaults to the first non-blank record.
   */
  headerOnRow?: number
  /**
   * Emit blank lines (CSV) and empty or skipped rows (`.xlsx`) instead of dropping them. Emitted
   * empty rows count toward `limits.maxRows`. Defaults to `false`.
   */
  preserveEmptyRows?: boolean
  /** Resource bounds enforced during streaming parse. */
  limits?: SpreadsheetLimits
  /** Formula handling on read. Defaults to `'allow'` on raw reader, `'reject'` on importer. */
  formulaHandling?: FormulaHandling
}

/** Options for `SimpleSpreadsheetWriter`. */
export interface CsvWriterOptions extends SpreadsheetSheetOptions {
  /** File format driver, such as `xlsxDriver()` from the `./xlsx` entry point. Defaults to CSV. */
  driver?: TabularFormatDriver
  /**
   * Name of the first sheet, for formats that have sheets. Characters Excel forbids become `_` and
   * the name is cut to 31 characters. Defaults to `'Sheet1'`.
   */
  sheetName?: string
  /** CSV only. Single-character field delimiter. Defaults to `','`. */
  delimiter?: string
  /** CSV only. Emit a leading UTF-8 BOM (`\uFEFF`) for Excel compatibility. Defaults to `true`. */
  bom?: boolean
  /** CSV only. Line terminator. Defaults to `'\r\n'` per RFC 4180. */
  lineEnding?: '\r\n' | '\n'
  /** Formula protection when writing cells. Defaults to `'escape'`. */
  formulaHandling?: FormulaHandling
}

/** Resolved options passed to `TabularFormatDriver.createEncoder()`. */
export interface TabularEncoderOptions extends SpreadsheetSheetOptions {
  /** Name of the first sheet. */
  sheetName: string
  /** Single-character field delimiter for delimited formats. */
  delimiter: string
  /** Whether to emit a leading UTF-8 BOM for text formats. */
  bom: boolean
  /** Line terminator for text formats. */
  lineEnding: '\r\n' | '\n'
  /** Formula handling strategy for written cells. */
  formulaHandling: FormulaHandling
}

/** Options for pull-driven streams (`toReadable` and `streamDownload`). */
export interface CsvStreamOptions extends CsvWriterOptions {
  /**
   * Explicit header row emitted before any data rows. When `noHeaderRow` is `true`, used solely
   * for column extraction order on keyed records without emitting a header line.
   */
  headers?: readonly string[]
  /**
   * Omit the header row while preserving keyed record column ordering. Cannot be combined with
   * `headerStyle`. Defaults to `false`.
   */
  noHeaderRow?: boolean
}

/** Options a reader or importer passes to `TabularFormatDriver.read()`. */
export interface TabularReadOptions extends CsvParserOptions {
  /** Sheet to read: a 1-based position or an exact name. Defaults to the first sheet. */
  sheet?: number | string
}

/** Position details used in error messages while a row is written. */
export interface TabularRowContext {
  /** 1-based row number within the current sheet. */
  rowNumber: number
  /** Column names, when a header row is known. */
  columns?: readonly string[]
  /** Optional declarative style applied to cells in this row (`.xlsx` only). */
  style?: SpreadsheetCellStyle
}

/**
 * Writes one file. Each method returns the output that is ready, which may be empty. Returned bytes
 * belong to the writer from then on, so an encoder must not reuse their buffer.
 */
export interface TabularEncoder {
  /**
   * Whether this encoder supports declarative cell/header styles and sheet layout options
   * (`columnWidths`, `freezeHeaderRow`, `headerStyle`, per-row `style`). Absent or `false` on
   * plain text formats such as CSV, for which the writer rejects those options.
   */
  readonly supportsStyling?: boolean
  /** Validates a declarative cell style eagerly when styling is supported. */
  validateStyle?(style: SpreadsheetCellStyle): void
  /**
   * Encodes one row. The encoder applies `formulaHandling` to every text cell itself, with
   * `applyFormulaHandling()`: the writer passes cells on unchecked. It must be unchanged after it
   * throws.
   */
  writeRow(cells: readonly CsvCellInput[], context: TabularRowContext): string | Uint8Array
  /**
   * Ends the current sheet and starts another. Absent for formats without sheets, for which the
   * writer refuses both `addNewSheet()` and the `sheetName` option.
   */
  addSheet?(name: string, options?: SpreadsheetSheetOptions): string | Uint8Array
  /**
   * Renames the currently active sheet. Absent for formats without sheets, for which the writer
   * refuses `nameCurrentSheet()`.
   */
  renameCurrentSheet?(name: string): void
  /** Completes the file. Absent for formats that are complete after every row. */
  finish?(): string | Uint8Array
}

/** File format used by `SimpleSpreadsheetReader`, `SimpleSpreadsheetWriter` and `defineImporter`. */
export interface TabularFormatDriver {
  /** File extension including the dot, such as `'.xlsx'`. */
  readonly extension: string
  /** `Content-Type` used by `SimpleSpreadsheetWriter.streamDownload()`. */
  readonly contentType: string
  /**
   * Streams raw records. The driver enforces `options.limits`, which readers and importers pass with
   * every default filled in.
   */
  read(source: CsvSourceInput, options?: TabularReadOptions): AsyncIterable<RawTabularRecord>
  /**
   * Lists sheet names in workbook order. Absent for formats without sheets, for which readers and
   * importers refuse every sheet selection.
   */
  getSheetNames?(source: CsvSourceInput, limits?: SpreadsheetLimits): Promise<string[]>
  /** Starts one output file. */
  createEncoder(options: TabularEncoderOptions): TabularEncoder
}

/** Minimal HTTP response interface compatible with AdonisJS `HttpContext['response']`. */
export interface HttpResponseLike {
  /** Sets an HTTP response header before streaming begins. */
  header(key: string, value: string): unknown
  /** Streams a readable body to the HTTP client. */
  stream(stream: Readable): unknown
}

/** Declarative specification for one column in `defineImporter`. */
export interface ColumnDefinition {
  /** Whether the column header must exist in the file. */
  required?: boolean
  /** Case- and separator-insensitive alternative header names mapped to this column. */
  aliases?: readonly string[]
  /** Example value placed into the generated starter template. */
  example?: string
  /** Optional per-column formula handling override (for example `'allow'` for signed numeric columns). */
  formulaHandling?: FormulaHandling
}

/** Mapping from canonical column names to their 0-based indices in the CSV header row. */
export interface MappedHeaders<TKey extends string> {
  columns: Partial<Record<TKey, number>>
  ignoredHeaders: string[]
}

/** Outcome of classifying one row during an import dry-run or apply. */
export type ImporterRowOutcome = 'create' | 'skip' | 'error'

/** Decision returned by an importer's `classify` callback for one validated row. */
export type ClassifyDecision<TCreated> =
  | { kind: 'create'; value: TCreated; label?: string }
  | { kind: 'skip'; reason: string; label?: string }
  | { kind: 'error'; reason: string; label?: string }

/** Minimal VineJS validator interface compatible with a validator returned by `vine.compile(...)`. */
export interface VineValidatorLike<TValidated> {
  /** Validates one mapped row object and returns the typed result or throws `E_VALIDATION_ERROR`. */
  validate(data: unknown): Promise<TValidated>
}

/** One row summary reported by `importer.preview()`. */
export interface ImporterPreviewRow {
  rowNumber: number
  label: string
  outcome: ImporterRowOutcome
  reason: string | null
}

/** Dry-run summary returned by `importer.preview()`. */
export interface ImporterPreview {
  totalRows: number
  counts: {
    create: number
    skip: number
    error: number
  }
  ignoredHeaders: string[]
  rows: ImporterPreviewRow[]
}

/** Summary returned by `importer.apply()`. */
export interface ImporterApplyResult {
  created: number
  skipped: number
  changed: boolean
}

/** Starter CSV template generated by `importer.buildTemplate()`. */
export interface CsvTemplateFile {
  filename: string
  content: string
}

/** Starter `.xlsx` template generated by `importer.buildXlsxTemplate()` or `buildXlsxTemplate()`. */
export interface XlsxTemplateFile {
  filename: string
  content: Buffer
}

/** Options for the low-level RFC 4180 CSV parser (`parseCsvText`). */
export interface CsvParserOptions extends Pick<
  CsvReaderOptions,
  'delimiter' | 'encoding' | 'limits' | 'preserveEmptyRows'
> {
  /** Whether the first non-blank record represents a header row excluded from `limits.maxRows`. */
  countFirstRowAsHeader?: boolean
  /**
   * 1-based physical row number containing the header row. Records before this row are discarded
   * as preamble and excluded from `limits.maxRows` (while still enforcing byte, column and
   * preamble bounds).
   */
  headerOnRow?: number
}

/** File format an importer recognises by itself. */
export type ImporterFormat = 'csv' | 'xlsx'

/** Shared base configuration options for `defineImporter` overloads. */
export interface ImporterBaseOptions<TColumns extends Record<string, ColumnDefinition>> {
  /** Column schema defining headers, aliases, required flags and template examples. */
  columns: TColumns
  /**
   * Built-in formats to accept, recognised by content and not by file name. Defaults to
   * `['csv', 'xlsx']`; use `['csv']` to refuse workbooks.
   */
  formats?: readonly ImporterFormat[]
  /** Driver for a format that is not built in, in place of `formats`. */
  driver?: TabularFormatDriver
  /** Sheet to read from a workbook: a 1-based position or an exact name. Ignored for CSV files. */
  sheet?: number | string
  /**
   * 1-based physical row number containing the header row. Records before this row are discarded
   * as preamble. Defaults to the first non-blank record.
   */
  headerOnRow?: number
  /** CSV only. Field delimiter. Defaults to `','`. */
  delimiter?: string
  /**
   * CSV only. Character encoding accepted by Node.js `TextDecoder` (for example `'windows-1252'`
   * or `'utf-16le'`). Ignored for `.xlsx` files. Defaults to `'utf-8'`.
   */
  encoding?: string
  /**
   * Built-in CSV only. Refuse every row with more cells than the header, even when the extra cells
   * are empty. Defaults to `false`, which accepts empty extra cells.
   */
  rejectExtraCells?: boolean
  /**
   * Built-in CSV only. Skip rows whose cells are all empty or whitespace even when they are quoted,
   * as unquoted blank rows always are. Defaults to `false`.
   */
  skipQuotedBlankRows?: boolean
  /** Resource bounds enforced during parsing. */
  limits?: SpreadsheetLimits
  /** Default formula handling for mapped text cells. Defaults to `'reject'`. */
  formulaHandling?: FormulaHandling
  /** Optional label extractor shown in preview reports (defaults to the first column value). */
  labelFor?: (raw: Record<Extract<keyof TColumns, string>, string>) => string
}

/** Configuration passed to `defineImporter`. */
export interface ImporterDefinition<
  TColumns extends Record<string, ColumnDefinition>,
  TValidated = Record<Extract<keyof TColumns, string>, string>,
  TCreated = TValidated,
  TContext = undefined,
> {
  /** Column schema defining headers, aliases, required flags and template examples. */
  columns: TColumns
  /**
   * Built-in formats to accept, recognised by content and not by file name. Defaults to
   * `['csv', 'xlsx']`; use `['csv']` to refuse workbooks.
   */
  formats?: readonly ImporterFormat[]
  /** Driver for a format that is not built in, in place of `formats`. */
  driver?: TabularFormatDriver
  /** Sheet to read from a workbook: a 1-based position or an exact name. Ignored for CSV files. */
  sheet?: number | string
  /**
   * 1-based physical row number containing the header row. Records before this row are discarded
   * as preamble. Defaults to the first non-blank record.
   */
  headerOnRow?: number
  /** CSV only. Field delimiter. Defaults to `','`. */
  delimiter?: string
  /**
   * CSV only. Character encoding accepted by Node.js `TextDecoder` (for example `'windows-1252'`
   * or `'utf-16le'`). Ignored for `.xlsx` files. Defaults to `'utf-8'`.
   */
  encoding?: string
  /**
   * Built-in CSV only. Refuse every row with more cells than the header, even when the extra cells
   * are empty. Defaults to `false`, which accepts empty extra cells.
   */
  rejectExtraCells?: boolean
  /**
   * Built-in CSV only. Skip rows whose cells are all empty or whitespace even when they are quoted,
   * as unquoted blank rows always are. Defaults to `false`.
   */
  skipQuotedBlankRows?: boolean
  /** Resource bounds enforced during parsing. */
  limits?: SpreadsheetLimits
  /** Default formula handling for mapped text cells. Defaults to `'reject'`. */
  formulaHandling?: FormulaHandling
  /** Optional VineJS validator applied to each row's mapped column object. */
  rowValidator?: VineValidatorLike<TValidated>
  /**
   * Optional synchronous or async row validation callback used when no VineJS validator is
   * supplied. Throw `E_SPREADSHEET_ROW_VALIDATION` (or VineJS `E_VALIDATION_ERROR`) to record a
   * row-level validation error; any other exception aborts the import immediately.
   */
  validateRow?: (
    row: Record<Extract<keyof TColumns, string>, string>,
    rowNumber: number
  ) => Promise<TValidated> | TValidated
  /** Optional label extractor shown in preview reports (defaults to the first column value). */
  labelFor?: (raw: Record<Extract<keyof TColumns, string>, string>) => string
  /**
   * Classifies a validated row against caller context (for example checking duplicates or resolving
   * foreign keys). Defaults to creating every validated row as-is.
   */
  classify?: (
    validated: TValidated,
    context: TContext,
    rowNumber: number
  ) => Promise<ClassifyDecision<TCreated>> | ClassifyDecision<TCreated>
}
