import { InvalidArgumentsException } from '@adonisjs/core/exceptions'
import { debug } from './debug.ts'
import { E_SPREADSHEET_MALFORMED, E_SPREADSHEET_TOO_LARGE } from './errors.ts'
import type { CsvParserOptions, RawCsvRecord, SpreadsheetLimits } from './types.ts'

/** Default byte limit for streaming CSV reads (2 MiB). */
export const DEFAULT_MAX_BYTES = 2 * 1024 * 1024
/** Default data row limit for CSV reads (10,000 rows). */
export const DEFAULT_MAX_ROWS = 10_000
/** Default column limit per row (64 columns). */
export const DEFAULT_MAX_COLUMNS = 64
const DEFAULT_MAX_UNCOMPRESSED_BYTES = 20 * 1024 * 1024
const DEFAULT_MAX_COMPRESSION_RATIO = 100
const DEFAULT_MAX_ENTRIES = 256
const DEFAULT_MAX_SHARED_STRINGS = 100_000
const MAX_PREAMBLE_ROWS = 1_000

/** Validates that `headerOnRow` is a 1-based physical row number. */
export function assertValidHeaderOnRow(row: number): number {
  if (!Number.isSafeInteger(row) || row < 1) {
    throw new InvalidArgumentsException('Invalid headerOnRow: expected a safe integer >= 1.')
  }
  return row
}

/** Enforces that preamble rows skipped before `headerOnRow` stay within resource bounds. */
export function assertPreambleWithinLimits(
  headerOnRow: number,
  limits: Required<SpreadsheetLimits>
): void {
  const maxPreamble = Math.max(limits.maxRows, MAX_PREAMBLE_ROWS)
  if (headerOnRow - 1 > maxPreamble) {
    throw new E_SPREADSHEET_TOO_LARGE(
      `headerOnRow (${headerOnRow}) exceeds the ${maxPreamble}-row preamble limit.`
    )
  }
}

function assertNonNegativeSafeInteger(value: number, optionName: string, minimum: number): number {
  if (!Number.isSafeInteger(value) || value < minimum) {
    throw new InvalidArgumentsException(
      `Invalid ${optionName}: expected a safe integer >= ${minimum}.`
    )
  }
  return value
}

/** Validates and resolves `SpreadsheetLimits` with defaults. */
export function resolveSpreadsheetLimits(limits?: SpreadsheetLimits): Required<SpreadsheetLimits> {
  return {
    maxBytes: assertNonNegativeSafeInteger(
      limits?.maxBytes ?? DEFAULT_MAX_BYTES,
      'limits.maxBytes',
      1
    ),
    maxRows: assertNonNegativeSafeInteger(limits?.maxRows ?? DEFAULT_MAX_ROWS, 'limits.maxRows', 0),
    maxColumns: assertNonNegativeSafeInteger(
      limits?.maxColumns ?? DEFAULT_MAX_COLUMNS,
      'limits.maxColumns',
      1
    ),
    maxUncompressedBytes: assertNonNegativeSafeInteger(
      limits?.maxUncompressedBytes ?? DEFAULT_MAX_UNCOMPRESSED_BYTES,
      'limits.maxUncompressedBytes',
      1
    ),
    maxCompressionRatio: assertNonNegativeSafeInteger(
      limits?.maxCompressionRatio ?? DEFAULT_MAX_COMPRESSION_RATIO,
      'limits.maxCompressionRatio',
      1
    ),
    maxEntries: assertNonNegativeSafeInteger(
      limits?.maxEntries ?? DEFAULT_MAX_ENTRIES,
      'limits.maxEntries',
      1
    ),
    maxSharedStrings: assertNonNegativeSafeInteger(
      limits?.maxSharedStrings ?? DEFAULT_MAX_SHARED_STRINGS,
      'limits.maxSharedStrings',
      0
    ),
  }
}

/** Validates that `encoding` is a character encoding supported by `TextDecoder`. */
export function assertValidEncoding(encoding: string): InstanceType<typeof TextDecoder> {
  if (typeof encoding !== 'string' || encoding.trim().length === 0) {
    throw new InvalidArgumentsException(
      'Invalid encoding: expected a non-empty TextDecoder encoding label.'
    )
  }
  try {
    return new TextDecoder(encoding, { fatal: true })
  } catch (error) {
    throw new InvalidArgumentsException(
      `Invalid encoding "${encoding}": unsupported TextDecoder encoding.`,
      { cause: error }
    )
  }
}

/** Validates that a CSV field delimiter is a single safe character. */
export function assertValidDelimiter(delimiter: string): void {
  if (
    delimiter.length !== 1 ||
    delimiter === '"' ||
    delimiter === '\r' ||
    delimiter === '\n' ||
    delimiter === '\0'
  ) {
    throw new InvalidArgumentsException(
      'Invalid delimiter: CSV delimiter must be a single character other than quote, CR, LF or NUL.'
    )
  }
}

/** Parser options that only `CsvImporter` sets. */
interface ImporterParserOptions extends CsvParserOptions {
  skipQuotedBlankRows?: boolean
}

/**
 * Incremental RFC 4180 CSV state machine shared by synchronous text parsing and streaming reads.
 */
class CsvStateMachine {
  readonly #delimiter: string
  readonly #encoding: string
  readonly #encodingLabel: string
  readonly #limits: Required<SpreadsheetLimits>
  readonly #countFirstRowAsHeader: boolean
  readonly #headerOnRow: number | undefined
  readonly #preserveEmptyRows: boolean
  readonly #skipQuotedBlankRows: boolean
  readonly #decoder: InstanceType<typeof TextDecoder>

  #totalBytes = 0
  #pendingBytesInDecoder = false
  #strippedBom = false
  #emittedCount = 0

  #cells: string[] = []
  #field = ''
  #inQuotes = false
  #pendingQuoteInQuotes = false
  #fieldEndedQuote = false
  #fieldStarted = false
  #rowHadQuotes = false
  #pendingCr = false
  #line = 1
  #recordStartLine = 1

  constructor(options: ImporterParserOptions = {}) {
    this.#delimiter = options.delimiter ?? ','
    assertValidDelimiter(this.#delimiter)
    this.#encoding = options.encoding ?? 'utf-8'
    this.#decoder = assertValidEncoding(this.#encoding)
    this.#encodingLabel = this.#decoder.encoding === 'utf-8' ? 'UTF-8' : this.#encoding
    this.#limits = resolveSpreadsheetLimits(options.limits)
    this.#countFirstRowAsHeader = options.countFirstRowAsHeader ?? true
    this.#preserveEmptyRows = options.preserveEmptyRows ?? false
    this.#skipQuotedBlankRows = options.skipQuotedBlankRows ?? false
    if (options.headerOnRow !== undefined) {
      this.#headerOnRow = assertValidHeaderOnRow(options.headerOnRow)
      assertPreambleWithinLimits(this.#headerOnRow, this.#limits)
    }
  }

  #pushField(): void {
    if (this.#cells.length >= this.#limits.maxColumns) {
      debug(
        'rejecting row %d exceeding maxColumns=%d',
        this.#recordStartLine,
        this.#limits.maxColumns
      )
      throw new E_SPREADSHEET_TOO_LARGE(
        `Row ${this.#recordStartLine} exceeds the ${this.#limits.maxColumns}-column limit.`,
        { rowNumber: this.#recordStartLine }
      )
    }
    this.#cells.push(this.#field)
    this.#field = ''
    this.#fieldEndedQuote = false
    this.#fieldStarted = false
  }

  #takeRecord(): RawCsvRecord | null {
    this.#pushField()
    const current = this.#cells
    const hadQuotes = this.#rowHadQuotes
    this.#cells = []
    this.#rowHadQuotes = false

    const canSkip = !this.#preserveEmptyRows && (!hadQuotes || this.#skipQuotedBlankRows)
    if (canSkip && current.every((cell) => cell.trim().length === 0)) return null

    if (this.#headerOnRow !== undefined && this.#recordStartLine < this.#headerOnRow) {
      return null
    }

    const dataRowCount = this.#countFirstRowAsHeader ? this.#emittedCount : this.#emittedCount + 1
    if (dataRowCount > this.#limits.maxRows) {
      debug('rejecting row %d exceeding maxRows=%d', this.#recordStartLine, this.#limits.maxRows)
      throw new E_SPREADSHEET_TOO_LARGE(`CSV exceeds the ${this.#limits.maxRows}-row limit.`, {
        rowNumber: this.#recordStartLine,
      })
    }
    this.#emittedCount += 1
    return { rowNumber: this.#recordStartLine, cells: current }
  }

  *#processText(chunk: string): Generator<RawCsvRecord> {
    let text = chunk
    if (!this.#strippedBom && text.length > 0) {
      this.#strippedBom = true
      if (text.startsWith('\uFEFF')) text = text.slice(1)
    }

    for (const ch of text) {
      if (ch === '\0') {
        throw new E_SPREADSHEET_MALFORMED(
          `Row ${this.#recordStartLine} contains a NUL byte and does not appear to be valid ${this.#encodingLabel} CSV text.`,
          { rowNumber: this.#recordStartLine }
        )
      }

      // Consume the LF half of a CR+LF pair split across chunk boundaries.
      if (this.#pendingCr) {
        this.#pendingCr = false
        if (ch === '\n') continue
      }

      if (this.#inQuotes) {
        if (this.#pendingQuoteInQuotes) {
          this.#pendingQuoteInQuotes = false
          if (ch === '"') {
            this.#field += '"'
            continue
          }
          // The previous quote closed the quoted field; fall through to handle `ch` outside quotes.
          this.#inQuotes = false
          this.#fieldEndedQuote = true
        } else if (ch === '"') {
          this.#pendingQuoteInQuotes = true
          continue
        } else if (ch === '\r') {
          this.#pendingCr = true
          this.#field += '\n'
          this.#line += 1
          continue
        } else {
          if (ch === '\n') this.#line += 1
          this.#field += ch
          continue
        }
      }

      if (this.#fieldEndedQuote) {
        if (ch === this.#delimiter) {
          this.#pushField()
          continue
        }
        if (ch === '\r' || ch === '\n') {
          if (ch === '\r') this.#pendingCr = true
          const record = this.#takeRecord()
          if (record) yield record
          this.#line += 1
          this.#recordStartLine = this.#line
          continue
        }
        if (ch === ' ' || ch === '\t') {
          continue
        }
        throw new E_SPREADSHEET_MALFORMED(
          `Row ${this.#recordStartLine} has unexpected characters after a closing quote.`,
          { rowNumber: this.#recordStartLine }
        )
      }

      if (!this.#fieldStarted && ch === '"') {
        if (this.#cells.length === 0 && this.#field.length === 0) this.#recordStartLine = this.#line
        this.#inQuotes = true
        this.#fieldStarted = true
        this.#rowHadQuotes = true
        continue
      }

      if (ch === '"') {
        throw new E_SPREADSHEET_MALFORMED(
          `Row ${this.#recordStartLine} has an unexpected quote inside an unquoted cell.`,
          { rowNumber: this.#recordStartLine }
        )
      }

      if (ch === this.#delimiter) {
        if (this.#cells.length === 0 && !this.#fieldStarted) this.#recordStartLine = this.#line
        this.#pushField()
        continue
      }

      if (ch === '\r' || ch === '\n') {
        if (ch === '\r') this.#pendingCr = true
        if (this.#cells.length === 0 && !this.#fieldStarted) this.#recordStartLine = this.#line
        const record = this.#takeRecord()
        if (record) yield record
        this.#line += 1
        this.#recordStartLine = this.#line
        continue
      }

      if (this.#cells.length === 0 && !this.#fieldStarted) this.#recordStartLine = this.#line
      this.#fieldStarted = true
      this.#field += ch
    }
  }

  *#flushDecoder(): Generator<RawCsvRecord> {
    if (!this.#pendingBytesInDecoder) return
    this.#pendingBytesInDecoder = false
    let tail: string
    try {
      tail = this.#decoder.decode()
    } catch (error) {
      throw new E_SPREADSHEET_MALFORMED(`CSV input is not valid ${this.#encodingLabel}.`, {
        cause: error,
      })
    }
    if (tail.length > 0) {
      yield* this.#processText(tail)
    }
  }

  *feed(chunk: string | Uint8Array): Generator<RawCsvRecord> {
    if (typeof chunk === 'string') {
      // Flush any incomplete byte sequence before accepting a string chunk so code points never interleave.
      yield* this.#flushDecoder()
      this.#totalBytes += Buffer.byteLength(chunk, 'utf8')
      if (this.#totalBytes > this.#limits.maxBytes) {
        debug('rejecting input exceeding maxBytes=%d', this.#limits.maxBytes)
        throw new E_SPREADSHEET_TOO_LARGE(`CSV exceeds the ${this.#limits.maxBytes}-byte limit.`, {
          rowNumber: this.#recordStartLine,
        })
      }
      yield* this.#processText(chunk)
      return
    }

    this.#totalBytes += chunk.byteLength
    if (this.#totalBytes > this.#limits.maxBytes) {
      debug('rejecting input exceeding maxBytes=%d', this.#limits.maxBytes)
      throw new E_SPREADSHEET_TOO_LARGE(`CSV exceeds the ${this.#limits.maxBytes}-byte limit.`, {
        rowNumber: this.#recordStartLine,
      })
    }

    this.#pendingBytesInDecoder = true
    let text: string
    try {
      text = this.#decoder.decode(chunk, { stream: true })
    } catch (error) {
      throw new E_SPREADSHEET_MALFORMED(`CSV input is not valid ${this.#encodingLabel}.`, {
        cause: error,
      })
    }
    if (text.length > 0) {
      yield* this.#processText(text)
    }
  }

  *finish(): Generator<RawCsvRecord> {
    yield* this.#flushDecoder()

    if (this.#pendingQuoteInQuotes) {
      this.#inQuotes = false
      this.#fieldEndedQuote = true
      this.#pendingQuoteInQuotes = false
    }

    if (this.#inQuotes) {
      throw new E_SPREADSHEET_MALFORMED(
        `Row ${this.#recordStartLine} has an unclosed quoted value.`,
        { rowNumber: this.#recordStartLine }
      )
    }

    if (this.#cells.length > 0 || this.#fieldStarted || this.#fieldEndedQuote) {
      const record = this.#takeRecord()
      if (record) yield record
    }
  }
}

/** Internal streaming CSV record generator used by `SimpleSpreadsheetReader` and `CsvImporter`. */
export async function* parseCsvChunks(
  source: AsyncIterable<string | Uint8Array>,
  options: ImporterParserOptions = {}
): AsyncGenerator<RawCsvRecord> {
  const parser = new CsvStateMachine(options)
  for await (const chunk of source) {
    yield* parser.feed(chunk)
  }
  yield* parser.finish()
}

/**
 * Parses an in-memory CSV string into raw RFC 4180 records while enforcing strict quote syntax,
 * UTF-8 byte limits, and row/column bounds. Pure.
 *
 * @example
 * ```ts
 * import { parseCsvText } from '@kevinjohn/adonisjs-simple-spreadsheet'
 *
 * const records = parseCsvText('name,email\nAda,ada@example.com\n')
 * // [{ rowNumber: 1, cells: ['name', 'email'] }, { rowNumber: 2, cells: ['Ada', 'ada@example.com'] }]
 * ```
 */
export function parseCsvText(text: string, options: CsvParserOptions = {}): RawCsvRecord[] {
  if (typeof text !== 'string') {
    throw new InvalidArgumentsException('Invalid text: expected a string.')
  }
  const parser = new CsvStateMachine(options)
  const records: RawCsvRecord[] = []
  for (const record of parser.feed(text)) {
    records.push(record)
  }
  for (const record of parser.finish()) {
    records.push(record)
  }
  return records
}
