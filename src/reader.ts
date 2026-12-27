import { InvalidArgumentsException } from '@adonisjs/core/exceptions'
import { csvDriver } from './csv_driver.ts'
import {
  assertValidDelimiter,
  assertValidEncoding,
  assertValidHeaderOnRow,
  resolveSpreadsheetLimits,
} from './csv_parser.ts'
import { E_SPREADSHEET_HEADERS, E_SPREADSHEET_MALFORMED } from './errors.ts'
import { assertValidFormulaHandling, readCell } from './formula_protection.ts'
import { normalizeCsvSource } from './source.ts'
import type {
  CsvReaderOptions,
  CsvRowRecord,
  CsvSourceInput,
  FormulaHandling,
  MultipartFileLike,
  RawTabularRecord,
  SpreadsheetLimits,
  TabularFormatDriver,
} from './types.ts'

/**
 * Normalises a header cell to lowercase underscore form (`"Job Title"` → `"job_title"`). Pure.
 *
 * @example
 * ```ts
 * import { normalizeHeader } from '@kevinjohn/adonisjs-simple-spreadsheet'
 *
 * normalizeHeader('  Job-Title  ') // 'job_title'
 * ```
 */
export function normalizeHeader(raw: string): string {
  return raw
    .trim()
    .toLowerCase()
    .replace(/[\s-]+/g, '_')
    .replace(/_+/g, '_')
}

function assertNonNegativeSafeInteger(value: number, optionName: string): number {
  if (!Number.isSafeInteger(value) || value < 0) {
    throw new InvalidArgumentsException(`Invalid ${optionName}: expected a safe integer >= 0.`)
  }
  return value
}

/** Validates a sheet selection against `driver`. */
export function assertValidSheet(hasSheets: boolean, sheet: number | string): void {
  if (!hasSheets) {
    throw new InvalidArgumentsException('Invalid sheet: this format has no sheets.')
  }
  if (typeof sheet === 'string' ? sheet.length === 0 : !Number.isSafeInteger(sheet) || sheet < 1) {
    throw new InvalidArgumentsException(
      'Invalid sheet: expected a sheet name or a 1-based sheet number.'
    )
  }
}

/**
 * Streaming, bounded spreadsheet reader (CSV by default) inspired by `spatie/simple-excel`'s `SimpleExcelReader`.
 * Yields rows lazily via `for await (const row of reader.rows())` without buffering the whole file.
 *
 * An `.xlsx` file is first read whole, up to `limits.maxBytes`, because its index is at the end;
 * its rows are then decompressed as they are needed.
 *
 * Note: Readers created with `fromStream()` wrap a single-pass async iterable; calling
 * `getHeaders()` followed by `rows()` requires a replayable source such as `fromFile()`,
 * `fromString()`, `fromBuffer()` or `fromMultipartFile()`.
 *
 * @example
 * ```ts
 * import { SimpleSpreadsheetReader } from '@kevinjohn/adonisjs-simple-spreadsheet'
 *
 * const reader = SimpleSpreadsheetReader.fromString('name,email\nAda,ada@example.com\n')
 *   .normalizeHeaders()
 *   .trimValues()
 *
 * for await (const row of reader.rows()) {
 *   console.log(row.rowNumber, row.data.name)
 * }
 * ```
 */
export class SimpleSpreadsheetReader {
  #source: CsvSourceInput
  #driver: TabularFormatDriver
  #sheet: number | string | undefined
  #delimiter: string
  #encoding: string
  #headerOnRow: number | undefined
  #preserveEmptyRows = false
  #limits: SpreadsheetLimits
  #formulaHandling: FormulaHandling
  #headerMode: 'read' | 'skip' | 'none' = 'read'
  #customHeaders: string[] | null = null
  #shouldNormalizeHeaders = false
  #headerFormatter: ((header: string) => string) | null = null
  #shouldTrimValues = false
  #skipCount = 0
  #takeCount: number | null = null
  #valueMapper: ((value: string, header: string) => string) | null = null

  private constructor(source: CsvSourceInput, options: CsvReaderOptions = {}) {
    this.#source = source
    this.#driver = options.driver ?? csvDriver
    this.#delimiter = options.delimiter ?? ','
    assertValidDelimiter(this.#delimiter)
    this.#encoding = options.encoding ?? 'utf-8'
    assertValidEncoding(this.#encoding)
    if (options.headerOnRow !== undefined) {
      this.#headerOnRow = assertValidHeaderOnRow(options.headerOnRow)
    }
    this.#preserveEmptyRows = options.preserveEmptyRows ?? false
    this.#limits = options.limits ? { ...options.limits } : {}
    resolveSpreadsheetLimits(this.#limits)
    this.#formulaHandling = options.formulaHandling ?? 'allow'
    assertValidFormulaHandling(this.#formulaHandling)
  }

  /**
   * Opens a reader from a UTF-8 string.
   *
   * @example
   * ```ts
   * const reader = SimpleSpreadsheetReader.fromString('name\nAda\n')
   * ```
   */
  static fromString(text: string, options: CsvReaderOptions = {}): SimpleSpreadsheetReader {
    if (typeof text !== 'string') {
      throw new InvalidArgumentsException('Invalid text: expected a string.')
    }
    return new SimpleSpreadsheetReader(text, options)
  }

  /**
   * Opens a reader from a `Buffer` or `Uint8Array`.
   *
   * @example
   * ```ts
   * const reader = SimpleSpreadsheetReader.fromBuffer(Buffer.from('name\nAda\n'))
   * ```
   */
  static fromBuffer(
    buffer: Uint8Array | Buffer,
    options: CsvReaderOptions = {}
  ): SimpleSpreadsheetReader {
    if (!(buffer instanceof Uint8Array)) {
      throw new InvalidArgumentsException('Invalid buffer: expected a Buffer or Uint8Array.')
    }
    return new SimpleSpreadsheetReader(buffer, options)
  }

  /**
   * Opens a reader from any `Readable` or `AsyncIterable<string | Uint8Array>`.
   *
   * @example
   * ```ts
   * const reader = SimpleSpreadsheetReader.fromStream(readableStream)
   * ```
   */
  static fromStream(
    stream: AsyncIterable<string | Uint8Array>,
    options: CsvReaderOptions = {}
  ): SimpleSpreadsheetReader {
    if (normalizeCsvSource(stream).kind !== 'iterable') {
      throw new InvalidArgumentsException('Invalid stream: expected an AsyncIterable.')
    }
    return new SimpleSpreadsheetReader(stream, options)
  }

  /**
   * Opens a reader that lazily opens and closes a local file path per iteration.
   *
   * @example
   * ```ts
   * const reader = SimpleSpreadsheetReader.fromFile('/path/to/clients.csv')
   * ```
   */
  static fromFile(filePath: string, options: CsvReaderOptions = {}): SimpleSpreadsheetReader {
    if (typeof filePath !== 'string' || filePath.trim().length === 0) {
      throw new InvalidArgumentsException('Invalid filePath: expected a non-empty file path.')
    }
    return new SimpleSpreadsheetReader({ tmpPath: filePath }, options)
  }

  /**
   * Opens a reader from an AdonisJS `MultipartFile` (or any object exposing `tmpPath`).
   *
   * @example
   * ```ts
   * const reader = SimpleSpreadsheetReader.fromMultipartFile(file)
   * ```
   */
  static fromMultipartFile(
    file: MultipartFileLike,
    options: CsvReaderOptions = {}
  ): SimpleSpreadsheetReader {
    if (normalizeCsvSource(file).kind !== 'multipart') {
      throw new InvalidArgumentsException(
        'Invalid file: expected a MultipartFile-compatible object.'
      )
    }
    return new SimpleSpreadsheetReader(file, options)
  }

  /**
   * Opens a reader from any supported `CsvSourceInput`.
   *
   * @example
   * ```ts
   * const reader = SimpleSpreadsheetReader.from(source)
   * ```
   */
  static from(source: CsvSourceInput, options: CsvReaderOptions = {}): SimpleSpreadsheetReader {
    normalizeCsvSource(source)
    return new SimpleSpreadsheetReader(source, options)
  }

  /**
   * Sets a custom single-character field delimiter (for example `';'` or `'\t'`).
   *
   * @example
   * ```ts
   * reader.delimiter(';')
   * ```
   */
  delimiter(char: string): this {
    assertValidDelimiter(char)
    this.#delimiter = char
    return this
  }

  /**
   * Sets the CSV character encoding decoded via Node.js `TextDecoder` (for example
   * `'windows-1252'`, `'iso-8859-1'`, or `'utf-16le'`). Ignored for `.xlsx` files, whose XML is
   * always UTF-8. Defaults to `'utf-8'`.
   *
   * @example
   * ```ts
   * reader.encoding('windows-1252')
   * ```
   */
  encoding(encoding: string): this {
    assertValidEncoding(encoding)
    this.#encoding = encoding
    return this
  }

  /**
   * Preserves blank lines in CSV files and empty or skipped rows in `.xlsx` sheets instead of
   * dropping them. Preserved empty rows map every header to `''` (and run through `mapValues()`)
   * and count toward `limits.maxRows`.
   *
   * @example
   * ```ts
   * reader.preserveEmptyRows()
   * ```
   */
  preserveEmptyRows(): this {
    this.#preserveEmptyRows = true
    return this
  }

  /**
   * Reads the sheet at a 1-based position instead of the first one. A position the workbook does
   * not have throws `E_SPREADSHEET_MALFORMED` when reading starts.
   *
   * @example
   * ```ts
   * reader.fromSheet(2)
   * ```
   */
  fromSheet(position: number): this {
    if (typeof position !== 'number') {
      throw new InvalidArgumentsException('Invalid sheet: expected a 1-based sheet number.')
    }
    assertValidSheet(this.#driver.getSheetNames !== undefined, position)
    this.#sheet = position
    return this
  }

  /**
   * Reads the sheet with this exact name instead of the first one. A name the workbook does not
   * have throws `E_SPREADSHEET_MALFORMED` when reading starts.
   *
   * @example
   * ```ts
   * reader.fromSheetName('Clients')
   * ```
   */
  fromSheetName(name: string): this {
    if (typeof name !== 'string') {
      throw new InvalidArgumentsException('Invalid sheet: expected a sheet name.')
    }
    assertValidSheet(this.#driver.getSheetNames !== undefined, name)
    this.#sheet = name
    return this
  }

  /**
   * Lists the sheet names in workbook order. Consumes the source, so follow it with `rows()` only on
   * a replayable source (not `fromStream()`).
   *
   * @example
   * ```ts
   * const names = await reader.getSheetNames()
   * ```
   */
  async getSheetNames(): Promise<string[]> {
    if (!this.#driver.getSheetNames) {
      throw new InvalidArgumentsException('Cannot list sheets: this format has no sheets.')
    }
    return this.#driver.getSheetNames(this.#source, resolveSpreadsheetLimits(this.#limits))
  }

  /**
   * Reports whether the workbook contains a worksheet with this exact name. Throws
   * `InvalidArgumentsException` on formats without sheets (such as CSV). Consumes the source, so
   * follow it with `rows()` only on a replayable source (not `fromStream()`).
   *
   * @example
   * ```ts
   * if (await reader.hasSheet('Clients')) {
   *   reader.fromSheetName('Clients')
   * }
   * ```
   */
  async hasSheet(name: string): Promise<boolean> {
    if (typeof name !== 'string') {
      throw new InvalidArgumentsException('Invalid sheet name: expected a string.')
    }
    const sheets = await this.getSheetNames()
    if (name.length === 0) return false
    return sheets.includes(name)
  }

  /**
   * Reads the header row from a 1-based physical row number, discarding earlier preamble rows.
   * Preamble rows remain subject to byte, column, decompression and preamble bounds, and are
   * excluded from `limits.maxRows`. Cannot be combined with `noHeaderRow()`.
   *
   * @example
   * ```ts
   * reader.headerOnRow(3)
   * ```
   */
  headerOnRow(row: number): this {
    assertValidHeaderOnRow(row)
    if (this.#headerMode === 'none') {
      throw new InvalidArgumentsException('Cannot combine headerOnRow() with noHeaderRow().')
    }
    this.#headerOnRow = row
    return this
  }

  /**
   * Treats the first row as data rather than headers (keys become `'0'`, `'1'`, … unless
   * `useHeaders()` is supplied). Cannot be combined with `headerOnRow()`.
   *
   * @example
   * ```ts
   * reader.noHeaderRow()
   * ```
   */
  noHeaderRow(): this {
    if (this.#headerOnRow !== undefined) {
      throw new InvalidArgumentsException('Cannot combine headerOnRow() with noHeaderRow().')
    }
    this.#headerMode = 'none'
    return this
  }

  /**
   * Supplies explicit column names; still skips the file's header row unless `noHeaderRow()` is set.
   *
   * @example
   * ```ts
   * reader.noHeaderRow().useHeaders(['name', 'email'])
   * ```
   */
  useHeaders(headers: readonly string[]): this {
    const seen = new Set<string>()
    for (const raw of headers) {
      const name = this.#shouldNormalizeHeaders ? normalizeHeader(raw) : raw.trim()
      if (!name) continue
      if (seen.has(name)) {
        throw new InvalidArgumentsException(`Duplicate custom header "${name}" in useHeaders().`)
      }
      seen.add(name)
    }
    this.#customHeaders = [...headers]
    return this
  }

  /**
   * Discards the first non-empty row as a header row without reading column names from it
   * (pair with `useHeaders()`).
   *
   * @example
   * ```ts
   * reader.skipHeaderRow().useHeaders(['name', 'email'])
   * ```
   */
  skipHeaderRow(): this {
    this.#headerMode = 'skip'
    return this
  }

  /**
   * Converts header names to lowercase underscore form (`"Full Name"` → `"full_name"`).
   *
   * @example
   * ```ts
   * reader.normalizeHeaders()
   * ```
   */
  normalizeHeaders(): this {
    this.#shouldNormalizeHeaders = true
    return this
  }

  /**
   * Applies a custom formatter to every header name after formula checks, trimming and (if
   * enabled) `normalizeHeaders()`. Applies consistently to file headers and `useHeaders()`, with
   * duplicate-header detection running after formatting.
   *
   * @example
   * ```ts
   * reader.formatHeadersUsing((header) => header.toLowerCase())
   * ```
   */
  formatHeadersUsing(formatter: (header: string) => string): this {
    if (typeof formatter !== 'function') {
      throw new InvalidArgumentsException('Invalid header formatter: expected a function.')
    }
    this.#headerFormatter = formatter
    return this
  }

  /**
   * Trims leading and trailing whitespace from every cell value after formula checks.
   *
   * @example
   * ```ts
   * reader.trimValues()
   * ```
   */
  trimValues(): this {
    this.#shouldTrimValues = true
    return this
  }

  /**
   * Configures spreadsheet formula handling (`'reject'`, `'escape'` or `'allow'`).
   *
   * @example
   * ```ts
   * reader.formulaHandling('reject')
   * ```
   */
  formulaHandling(handling: FormulaHandling): this {
    assertValidFormulaHandling(handling)
    this.#formulaHandling = handling
    return this
  }

  /**
   * Overrides resource bounds for this reader.
   *
   * @example
   * ```ts
   * reader.limits({ maxRows: 500, maxBytes: 512 * 1024 })
   * ```
   */
  limits(limits: SpreadsheetLimits): this {
    const merged = { ...this.#limits, ...limits }
    resolveSpreadsheetLimits(merged)
    this.#limits = merged
    return this
  }

  /**
   * Applies a transformation callback to every cell value after formula checks and trimming.
   *
   * @example
   * ```ts
   * reader.mapValues((value, header) => (header === 'email' ? value.toLowerCase() : value))
   * ```
   */
  mapValues(mapper: (value: string, header: string) => string): this {
    this.#valueMapper = mapper
    return this
  }

  /**
   * Skips the first `count` data rows.
   *
   * @example
   * ```ts
   * reader.skip(10).take(20)
   * ```
   */
  skip(count: number): this {
    this.#skipCount = assertNonNegativeSafeInteger(count, 'skip')
    return this
  }

  /**
   * Stops after yielding at most `count` data rows without reading further records.
   *
   * @example
   * ```ts
   * reader.take(5)
   * ```
   */
  take(count: number): this {
    this.#takeCount = assertNonNegativeSafeInteger(count, 'take')
    return this
  }

  #read(countFirstRowAsHeader: boolean): AsyncIterable<RawTabularRecord> {
    return this.#driver.read(this.#source, {
      delimiter: this.#delimiter,
      encoding: this.#encoding,
      limits: resolveSpreadsheetLimits(this.#limits),
      sheet: this.#sheet,
      countFirstRowAsHeader,
      headerOnRow: this.#headerOnRow,
      preserveEmptyRows: this.#preserveEmptyRows,
    })
  }

  #formatHeaderName(raw: string): string {
    let header = this.#shouldNormalizeHeaders ? normalizeHeader(raw) : raw.trim()
    if (this.#headerFormatter) header = this.#headerFormatter(header)
    return header
  }

  #resolveCustomHeaders(): string[] {
    const resolved: string[] = []
    const seen = new Set<string>()
    for (const raw of this.#customHeaders!) {
      const header = this.#formatHeaderName(raw)
      if (header.length > 0) {
        if (seen.has(header)) {
          throw new E_SPREADSHEET_HEADERS(`Duplicate header column "${header}" in header row.`)
        }
        seen.add(header)
      }
      resolved.push(header)
    }
    return resolved
  }

  #parseHeaderCells(record: RawTabularRecord): string[] {
    const resolved: string[] = []
    const seen = new Set<string>()
    for (const index of record.cells.keys()) {
      const checked = readCell(record, index, this.#formulaHandling, `header[${index}]`)
      const header = this.#formatHeaderName(checked)
      if (header.length > 0) {
        if (seen.has(header)) {
          throw new E_SPREADSHEET_HEADERS(`Duplicate header column "${header}" in header row.`)
        }
        seen.add(header)
      }
      resolved.push(header)
    }
    if (resolved.every((header) => header.length === 0)) {
      throw new E_SPREADSHEET_HEADERS('The spreadsheet is missing a header row.')
    }
    return resolved
  }

  /**
   * Streams raw records without header mapping or formula checks.
   *
   * @example
   * ```ts
   * for await (const record of reader.rawRecords()) {
   *   console.log(record.rowNumber, record.cells)
   * }
   * ```
   */
  async *rawRecords(): AsyncGenerator<RawTabularRecord> {
    yield* this.#read(this.#headerMode !== 'none')
  }

  /**
   * Streams parsed rows lazily as `{ rowNumber, data }` objects with null-prototype `data` maps.
   *
   * @example
   * ```ts
   * for await (const row of reader.rows()) {
   *   console.log(row.rowNumber, row.data)
   * }
   * ```
   */
  async *rows(): AsyncGenerator<CsvRowRecord> {
    const hasFileHeader = this.#headerMode !== 'none'
    const headerOnRow = this.#headerOnRow
    const stream = this.#read(hasFileHeader)

    let headers: string[] | null = this.#customHeaders ? this.#resolveCustomHeaders() : null
    let consumedFirst = false
    let skipped = 0
    let yielded = 0

    for await (const record of stream) {
      if (!consumedFirst) {
        if (headerOnRow !== undefined) {
          if (record.rowNumber < headerOnRow) continue
          if (record.rowNumber !== headerOnRow) {
            throw new E_SPREADSHEET_HEADERS(
              `Expected header row on row ${headerOnRow}, but row ${headerOnRow} is missing or blank.`
            )
          }
        }
        consumedFirst = true
        if (hasFileHeader) {
          if (this.#headerMode === 'read' && !headers) {
            headers = this.#parseHeaderCells(record)
          }
          if (this.#takeCount === 0) break
          continue
        }
      }

      if (this.#takeCount === 0) break

      if (skipped < this.#skipCount) {
        skipped += 1
        continue
      }

      if (headers && record.cells.length > headers.length) {
        const extraHasValue = record.cells
          .slice(headers.length)
          .some((cell) => cell.trim().length > 0)
        if (extraHasValue) {
          throw new E_SPREADSHEET_MALFORMED(
            `Row ${record.rowNumber} has ${record.cells.length} columns, exceeding the ${headers.length} declared headers.`,
            { rowNumber: record.rowNumber }
          )
        }
      }

      const rowHeaders = headers ?? record.cells.map((_, index) => String(index))
      const data = Object.create(null) as Record<string, string>
      for (const [index, header] of rowHeaders.entries()) {
        if (!header) continue
        // Check formula triggers BEFORE trimming so leading tabs/newlines/control chars are caught.
        let value = readCell(record, index, this.#formulaHandling, header)
        if (this.#shouldTrimValues) value = value.trim()
        if (this.#valueMapper) value = this.#valueMapper(value, header)
        data[header] = value
      }

      yielded += 1
      yield { rowNumber: record.rowNumber, data }

      if (this.#takeCount !== null && yielded >= this.#takeCount) {
        break
      }
    }

    if (!consumedFirst && headerOnRow !== undefined) {
      throw new E_SPREADSHEET_HEADERS(
        `Expected header row on row ${headerOnRow}, but the spreadsheet ended before row ${headerOnRow}.`
      )
    }
  }

  async *#iterateChunks(size: number): AsyncGenerator<CsvRowRecord[]> {
    let batch: CsvRowRecord[] = []
    for await (const row of this.rows()) {
      batch.push(row)
      if (batch.length === size) {
        yield batch
        batch = []
      }
    }
    if (batch.length > 0) {
      yield batch
    }
  }

  /**
   * Lazily yields parsed rows grouped into batches of up to `size` rows. Never yields an empty
   * array, and closes the underlying stream cleanly if iteration stops early.
   *
   * @example
   * ```ts
   * for await (const batch of reader.chunks(100)) {
   *   await Client.createMany(batch.map((row) => row.data))
   * }
   * ```
   */
  chunks(size: number): AsyncGenerator<CsvRowRecord[]> {
    if (!Number.isSafeInteger(size) || size < 1) {
      throw new InvalidArgumentsException('Invalid chunk size: expected a safe integer >= 1.')
    }
    return this.#iterateChunks(size)
  }

  /**
   * Reads every row into an array (bounded by configured `limits.maxRows`).
   *
   * @example
   * ```ts
   * const rows = await reader.toArray()
   * ```
   */
  async toArray(): Promise<CsvRowRecord[]> {
    const results: CsvRowRecord[] = []
    for await (const row of this.rows()) {
      results.push(row)
    }
    return results
  }

  /**
   * Reads only the header row without consuming the rest of the stream. Returns formatted custom
   * headers when `useHeaders()` is set, or `[]` when `noHeaderRow()` is enabled without custom
   * headers.
   *
   * @example
   * ```ts
   * const headers = await reader.getHeaders()
   * ```
   */
  async getHeaders(): Promise<string[]> {
    if (this.#customHeaders) {
      return this.#resolveCustomHeaders()
    }
    return this.getOriginalHeaders()
  }

  /**
   * Always reads and returns the header row from the file itself, even when `useHeaders()` is
   * configured. Respects `headerOnRow()`, `normalizeHeaders()`, `formatHeadersUsing()` and
   * `formulaHandling()`. Returns `[]` when `noHeaderRow()` is enabled or when an input without
   * `headerOnRow()` is empty.
   *
   * @example
   * ```ts
   * const original = await reader.useHeaders(['name', 'email']).getOriginalHeaders()
   * ```
   */
  async getOriginalHeaders(): Promise<string[]> {
    if (this.#headerMode === 'none') return []
    const headerOnRow = this.#headerOnRow
    for await (const record of this.#read(true)) {
      if (headerOnRow !== undefined) {
        if (record.rowNumber < headerOnRow) continue
        if (record.rowNumber !== headerOnRow) {
          throw new E_SPREADSHEET_HEADERS(
            `Expected header row on row ${headerOnRow}, but row ${headerOnRow} is missing or blank.`
          )
        }
      }
      return this.#parseHeaderCells(record)
    }
    if (headerOnRow !== undefined) {
      throw new E_SPREADSHEET_HEADERS(
        `Expected header row on row ${headerOnRow}, but the spreadsheet ended before row ${headerOnRow}.`
      )
    }
    return []
  }
}
