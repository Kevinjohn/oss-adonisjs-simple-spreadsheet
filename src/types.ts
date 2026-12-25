import type { Readable } from 'node:stream'

/**
 * Strategy for handling cells that begin with spreadsheet formula triggers (`=`, `+`, `-`, `@`,
 * their full-width equivalents, or leading tab, carriage return, line feed or control characters).
 *
 * - `'reject'`: throw or report `E_SPREADSHEET_FORMULA` when a trigger is encountered.
 * - `'escape'`: prefix the cell with a single quote (`'`) so spreadsheets render it as literal text.
 * - `'allow'`: leave the cell untouched.
 */
export type FormulaHandling = 'reject' | 'escape' | 'allow'

/** Byte, row and column bounds enforced while reading a spreadsheet. */
export interface SpreadsheetLimits {
  /** Maximum UTF-8 byte count accepted across the entire input. Defaults to 2 MiB. */
  maxBytes?: number
  /** Maximum number of data rows (excluding the header row when present). Defaults to 10_000. */
  maxRows?: number
  /** Maximum number of columns per row. Defaults to 64. */
  maxColumns?: number
}

/** Raw cell types accepted when serialising rows to CSV. */
export type CsvCellInput = string | number | boolean | null | undefined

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

/** One structured row yielded by `SimpleSpreadsheetReader.rows()`. */
export interface CsvRowRecord {
  rowNumber: number
  data: Record<string, string>
}

/** Options for `SimpleSpreadsheetReader`. */
export interface CsvReaderOptions {
  /** Single-character field delimiter. Defaults to `','`. */
  delimiter?: string
  /** Resource bounds enforced during streaming parse. */
  limits?: SpreadsheetLimits
  /** Formula handling on read. Defaults to `'allow'` on raw reader, `'reject'` on importer. */
  formulaHandling?: FormulaHandling
}

/** Options for `SimpleSpreadsheetWriter`. */
export interface CsvWriterOptions {
  /** Single-character field delimiter. Defaults to `','`. */
  delimiter?: string
  /** Emit a leading UTF-8 BOM (`\uFEFF`) for Excel compatibility. Defaults to `true`. */
  bom?: boolean
  /** Line terminator. Defaults to `'\r\n'` per RFC 4180. */
  lineEnding?: '\r\n' | '\n'
  /** Formula protection when writing cells. Defaults to `'escape'`. */
  formulaHandling?: FormulaHandling
}

/** Options for pull-driven CSV streams (`toReadable` and `streamDownload`). */
export interface CsvStreamOptions extends CsvWriterOptions {
  /** Explicit header row emitted before any data rows. */
  headers?: readonly string[]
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
  /** Whether the column header must exist in the CSV. */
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

/** Minimal VineJS validator interface compatible with `vine.create(...)`. */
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

/** Options for the low-level RFC 4180 CSV parser (`parseCsvText`). */
export interface CsvParserOptions extends Pick<CsvReaderOptions, 'delimiter' | 'limits'> {
  /** Whether the first non-blank record represents a header row excluded from `limits.maxRows`. */
  countFirstRowAsHeader?: boolean
}

/** Shared base configuration options for `defineImporter` overloads. */
export interface ImporterBaseOptions<TColumns extends Record<string, ColumnDefinition>> {
  /** Column schema defining headers, aliases, required flags and template examples. */
  columns: TColumns
  /** Field delimiter. Defaults to `','`. */
  delimiter?: string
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
  /** Field delimiter. Defaults to `','`. */
  delimiter?: string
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
