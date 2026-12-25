import { InvalidArgumentsException } from '@adonisjs/core/exceptions'
import { assertValidDelimiter, parseCsvChunks, resolveSpreadsheetLimits } from './csv_parser.ts'
import { E_SPREADSHEET_HEADERS, E_SPREADSHEET_MALFORMED } from './errors.ts'
import { applyFormulaHandling, assertValidFormulaHandling } from './formula_protection.ts'
import { type InternalCsvSource, normalizeCsvSource, openCsvSourceChunks } from './source.ts'
import type {
  CsvReaderOptions,
  CsvRowRecord,
  CsvSourceInput,
  FormulaHandling,
  MultipartFileLike,
  RawCsvRecord,
  SpreadsheetLimits,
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

/**
 * Streaming, bounded CSV reader inspired by `spatie/simple-excel`'s `SimpleExcelReader`.
 * Yields rows lazily via `for await (const row of reader.rows())` without buffering the whole file.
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
  #source: InternalCsvSource
  #delimiter: string
  #limits: SpreadsheetLimits
  #formulaHandling: FormulaHandling
  #headerMode: 'read' | 'skip' | 'none' = 'read'
  #customHeaders: string[] | null = null
  #shouldNormalizeHeaders = false
  #shouldTrimValues = false
  #skipCount = 0
  #takeCount: number | null = null
  #valueMapper: ((value: string, header: string) => string) | null = null

  private constructor(source: InternalCsvSource, options: CsvReaderOptions = {}) {
    this.#source = source
    this.#delimiter = options.delimiter ?? ','
    assertValidDelimiter(this.#delimiter)
    this.#limits = options.limits ? { ...options.limits } : {}
    resolveSpreadsheetLimits(this.#limits)
    this.#formulaHandling = options.formulaHandling ?? 'allow'
    assertValidFormulaHandling(this.#formulaHandling)
  }

  /**
   * Opens a CSV reader from a UTF-8 string.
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
    return new SimpleSpreadsheetReader({ kind: 'text', value: text }, options)
  }

  /**
   * Opens a CSV reader from a `Buffer` or `Uint8Array`.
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
    return new SimpleSpreadsheetReader({ kind: 'bytes', value: buffer }, options)
  }

  /**
   * Opens a CSV reader from any `Readable` or `AsyncIterable<string | Uint8Array>`.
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
    const normalized = normalizeCsvSource(stream)
    if (normalized.kind !== 'iterable') {
      throw new InvalidArgumentsException('Invalid stream: expected an AsyncIterable.')
    }
    return new SimpleSpreadsheetReader(normalized, options)
  }

  /**
   * Opens a CSV reader that lazily opens and closes a local file path per iteration.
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
    return new SimpleSpreadsheetReader({ kind: 'file', path: filePath }, options)
  }

  /**
   * Opens a CSV reader from an AdonisJS `MultipartFile` (or any object exposing `tmpPath`).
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
    const normalized = normalizeCsvSource(file)
    if (normalized.kind !== 'multipart') {
      throw new InvalidArgumentsException(
        'Invalid file: expected a MultipartFile-compatible object.'
      )
    }
    return new SimpleSpreadsheetReader(normalized, options)
  }

  /**
   * Opens a CSV reader from any supported `CsvSourceInput`.
   *
   * @example
   * ```ts
   * const reader = SimpleSpreadsheetReader.from(source)
   * ```
   */
  static from(source: CsvSourceInput, options: CsvReaderOptions = {}): SimpleSpreadsheetReader {
    return new SimpleSpreadsheetReader(normalizeCsvSource(source), options)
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
   * Treats the first row as data rather than headers (keys become `'0'`, `'1'`, … unless
   * `useHeaders()` is supplied).
   *
   * @example
   * ```ts
   * reader.noHeaderRow()
   * ```
   */
  noHeaderRow(): this {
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
   * Overrides byte, row and column bounds for this reader.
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

  #parseHeaderCells(cells: readonly string[], rowNumber: number): string[] {
    const resolved: string[] = []
    const seen = new Set<string>()
    for (const [index, rawCell] of cells.entries()) {
      const checked = applyFormulaHandling(rawCell, this.#formulaHandling, {
        rowNumber,
        column: `header[${index}]`,
      })
      const header = this.#shouldNormalizeHeaders ? normalizeHeader(checked) : checked.trim()
      if (header.length > 0) {
        if (seen.has(header)) {
          throw new E_SPREADSHEET_HEADERS(`Duplicate header column "${header}" in header row.`)
        }
        seen.add(header)
      }
      resolved.push(header)
    }
    if (resolved.every((header) => header.length === 0)) {
      throw new E_SPREADSHEET_HEADERS('CSV file is missing a header row.')
    }
    return resolved
  }

  /**
   * Streams raw RFC 4180 records without header mapping or formula checks.
   *
   * @example
   * ```ts
   * for await (const record of reader.rawRecords()) {
   *   console.log(record.rowNumber, record.cells)
   * }
   * ```
   */
  async *rawRecords(): AsyncGenerator<RawCsvRecord> {
    yield* parseCsvChunks(openCsvSourceChunks(this.#source), {
      delimiter: this.#delimiter,
      limits: this.#limits,
      countFirstRowAsHeader: this.#headerMode !== 'none',
    })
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
    const stream = parseCsvChunks(openCsvSourceChunks(this.#source), {
      delimiter: this.#delimiter,
      limits: this.#limits,
      countFirstRowAsHeader: hasFileHeader,
    })

    let headers: string[] | null = this.#customHeaders
      ? this.#customHeaders.map((raw) =>
          this.#shouldNormalizeHeaders ? normalizeHeader(raw) : raw.trim()
        )
      : null
    let consumedFirst = false
    let skipped = 0
    let yielded = 0

    for await (const record of stream) {
      if (!consumedFirst) {
        consumedFirst = true
        if (hasFileHeader) {
          if (this.#headerMode === 'read' && !headers) {
            headers = this.#parseHeaderCells(record.cells, record.rowNumber)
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
        const rawCell = record.cells[index] ?? ''
        // Check formula triggers BEFORE trimming so leading tabs/newlines/control chars are caught.
        let value = applyFormulaHandling(rawCell, this.#formulaHandling, {
          rowNumber: record.rowNumber,
          column: header,
        })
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
   * Reads only the header row without consuming the rest of the stream.
   *
   * @example
   * ```ts
   * const headers = await reader.getHeaders()
   * ```
   */
  async getHeaders(): Promise<string[]> {
    if (this.#customHeaders) {
      return this.#customHeaders.map((raw) =>
        this.#shouldNormalizeHeaders ? normalizeHeader(raw) : raw.trim()
      )
    }
    const stream = parseCsvChunks(openCsvSourceChunks(this.#source), {
      delimiter: this.#delimiter,
      limits: this.#limits,
      countFirstRowAsHeader: true,
    })
    for await (const record of stream) {
      return this.#parseHeaderCells(record.cells, record.rowNumber)
    }
    return []
  }
}
