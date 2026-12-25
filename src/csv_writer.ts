import { createWriteStream } from 'node:fs'
import { Readable, type Writable } from 'node:stream'
import { InvalidArgumentsException } from '@adonisjs/core/exceptions'
import { assertValidDelimiter } from './csv_parser.ts'
import { debug } from './debug.ts'
import { E_SPREADSHEET_WRITER_STATE } from './errors.ts'
import { applyFormulaHandling, assertValidFormulaHandling } from './formula_protection.ts'
import type { CsvCellInput, CsvStreamOptions, CsvWriterOptions, HttpResponseLike } from './types.ts'

const UNSAFE_FILENAME_CHARS = /[^A-Za-z0-9._-]+/g
const MAX_DOWNLOAD_FILENAME_LENGTH = 200

function sanitizeDownloadFilename(filename: string): string {
  const rawBase = filename
    .trim()
    .replaceAll('\\', '/')
    .split('/')
    .pop()
    ?.replace(UNSAFE_FILENAME_CHARS, '_')
    .replace(/^\.+/, '')
  const fallback = rawBase && rawBase.length > 0 ? rawBase : 'export.csv'
  const withExt = fallback.toLowerCase().endsWith('.csv') ? fallback : `${fallback}.csv`
  if (withExt.length <= MAX_DOWNLOAD_FILENAME_LENGTH) return withExt
  const stem = withExt.slice(0, MAX_DOWNLOAD_FILENAME_LENGTH - 4).replace(/\.+$/, '') || 'export'
  return `${stem}.csv`
}

function resolveWriterOptions(options: CsvWriterOptions = {}): Required<CsvWriterOptions> {
  const delimiter = options.delimiter ?? ','
  assertValidDelimiter(delimiter)
  const lineEnding = options.lineEnding ?? '\r\n'
  if (lineEnding !== '\r\n' && lineEnding !== '\n') {
    throw new InvalidArgumentsException('Invalid lineEnding: expected "\\r\\n" or "\\n".')
  }
  const formulaHandling = options.formulaHandling ?? 'escape'
  assertValidFormulaHandling(formulaHandling)
  return {
    delimiter,
    bom: options.bom ?? true,
    lineEnding,
    formulaHandling,
  }
}

/**
 * Serialises a single cell value per RFC 4180 with formula-injection protection. Pure.
 *
 * @example
 * ```ts
 * import { formatCsvCell } from '@kevinjohn/adonisjs-simple-spreadsheet'
 *
 * formatCsvCell('=1+1') // "'=1+1"
 * formatCsvCell('hello, world') // '"hello, world"'
 * ```
 */
export function formatCsvCell(
  value: CsvCellInput,
  options: Pick<CsvWriterOptions, 'delimiter' | 'formulaHandling'> & {
    rowNumber?: number
    column?: string
  } = {}
): string {
  const delimiter = options.delimiter ?? ','
  assertValidDelimiter(delimiter)
  const formulaHandling = options.formulaHandling ?? 'escape'
  assertValidFormulaHandling(formulaHandling)

  const raw = value === null || value === undefined ? '' : String(value)
  const safe = applyFormulaHandling(raw, formulaHandling, {
    rowNumber: options.rowNumber ?? 0,
    column: options.column ?? 'cell',
  })
  const needsQuoting =
    safe.includes(delimiter) || safe.includes('"') || safe.includes('\n') || safe.includes('\r')
  if (!needsQuoting) return safe
  return `"${safe.replaceAll('"', '""')}"`
}

/**
 * Serialises one row of cells into an RFC 4180 CSV line without trailing line ending. Pure.
 *
 * @example
 * ```ts
 * import { formatCsvRow } from '@kevinjohn/adonisjs-simple-spreadsheet'
 *
 * formatCsvRow(['Ada Lovelace', 'ada@example.com']) // 'Ada Lovelace,ada@example.com'
 * ```
 */
export function formatCsvRow(
  cells: readonly CsvCellInput[],
  options: Pick<CsvWriterOptions, 'delimiter' | 'formulaHandling'> & {
    rowNumber?: number
    columns?: readonly string[]
  } = {}
): string {
  const delimiter = options.delimiter ?? ','
  assertValidDelimiter(delimiter)
  const formulaHandling = options.formulaHandling ?? 'escape'
  assertValidFormulaHandling(formulaHandling)

  return cells
    .map((cell, index) =>
      formatCsvCell(cell, {
        delimiter,
        formulaHandling,
        rowNumber: options.rowNumber,
        column: options.columns?.[index] ?? String(index),
      })
    )
    .join(delimiter)
}

function toError(error: unknown): Error {
  return error instanceof Error ? error : new Error(String(error))
}

async function* generateCsvChunks(
  rows:
    | Iterable<readonly CsvCellInput[] | Record<string, CsvCellInput>>
    | AsyncIterable<readonly CsvCellInput[] | Record<string, CsvCellInput>>,
  options: CsvStreamOptions = {}
): AsyncGenerator<string> {
  const resolved = resolveWriterOptions(options)
  let wroteBom = false
  let headers: string[] | null = options.headers ? [...options.headers] : null
  let rowIndex = 0

  const prefixBom = (line: string): string => {
    if (wroteBom) return line
    wroteBom = true
    return resolved.bom ? `\uFEFF${line}` : line
  }

  if (headers) {
    yield prefixBom(
      `${formatCsvRow(headers, {
        delimiter: resolved.delimiter,
        formulaHandling: resolved.formulaHandling,
        rowNumber: 1,
        columns: headers,
      })}${resolved.lineEnding}`
    )
  }

  for await (const row of rows) {
    if (Array.isArray(row)) {
      rowIndex += 1
      yield prefixBom(
        `${formatCsvRow(row, {
          delimiter: resolved.delimiter,
          formulaHandling: resolved.formulaHandling,
          rowNumber: headers ? rowIndex + 1 : rowIndex,
          columns: headers ?? undefined,
        })}${resolved.lineEnding}`
      )
      continue
    }

    const record = row as Record<string, CsvCellInput>
    if (!headers) {
      headers = Object.keys(record)
      yield prefixBom(
        `${formatCsvRow(headers, {
          delimiter: resolved.delimiter,
          formulaHandling: resolved.formulaHandling,
          rowNumber: 1,
          columns: headers,
        })}${resolved.lineEnding}`
      )
    }
    rowIndex += 1
    const ordered = headers.map((key) => (Object.hasOwn(record, key) ? record[key] : undefined))
    yield prefixBom(
      `${formatCsvRow(ordered, {
        delimiter: resolved.delimiter,
        formulaHandling: resolved.formulaHandling,
        rowNumber: rowIndex + 1,
        columns: headers,
      })}${resolved.lineEnding}`
    )
  }
}

/**
 * Streaming CSV writer inspired by `spatie/simple-excel`'s `SimpleExcelWriter`.
 * Escapes formula triggers (`=`, `+`, `-`, `@`, control characters and full-width variants) by
 * default to protect spreadsheet recipients.
 *
 * @example
 * ```ts
 * import { SimpleSpreadsheetWriter } from '@kevinjohn/adonisjs-simple-spreadsheet'
 *
 * const writer = SimpleSpreadsheetWriter.toMemory()
 * await writer.addHeader(['name', 'email'])
 * await writer.addRow({ name: 'Ada', email: 'ada@example.com' })
 * await writer.close()
 * const csv = writer.toString()
 * ```
 */
export class SimpleSpreadsheetWriter {
  #sink: Writable | null
  #chunks: string[]
  #options: Required<CsvWriterOptions>
  #headers: string[] | null = null
  #wroteBom = false
  #wroteAnyLine = false
  #rowCount = 0
  #closed = false
  #closePromise: Promise<void> | null = null
  #writing = false
  #sinkError: Error | null = null
  #sinkClosed = false
  #pendingWaiter: {
    resolve: () => void
    reject: (error: Error) => void
  } | null = null

  private constructor(sink: Writable | null, options: CsvWriterOptions = {}) {
    this.#sink = sink
    this.#chunks = []
    this.#options = resolveWriterOptions(options)
    if (sink) {
      sink.on('error', this.#onSinkError)
      sink.on('close', this.#onSinkClose)
      if (sink.destroyed) {
        this.#sinkClosed = true
      }
      if (sink.errored) {
        this.#sinkError = toError(sink.errored)
      }
    }
  }

  #onSinkError = (error: unknown) => {
    const err = toError(error)
    this.#sinkError = err
    debug('writer sink error: %s', err.message)
    const waiter = this.#pendingWaiter
    this.#pendingWaiter = null
    waiter?.reject(err)
  }

  #onSinkClose = () => {
    this.#sinkClosed = true
    const waiter = this.#pendingWaiter
    this.#pendingWaiter = null
    if (waiter) {
      waiter.reject(
        this.#sinkError ??
          new E_SPREADSHEET_WRITER_STATE(
            'Underlying writable stream closed before the CSV write completed.'
          )
      )
    }
  }

  #detachSinkListeners(): void {
    if (!this.#sink) return
    this.#sink.off('error', this.#onSinkError)
    this.#sink.off('close', this.#onSinkClose)
  }

  /**
   * Creates an in-memory CSV writer whose output is read via `toString()` or `toBuffer()`.
   *
   * @example
   * ```ts
   * const writer = SimpleSpreadsheetWriter.toMemory({ bom: false })
   * ```
   */
  static toMemory(options: CsvWriterOptions = {}): SimpleSpreadsheetWriter {
    return new SimpleSpreadsheetWriter(null, options)
  }

  /**
   * Creates a CSV writer streaming directly to a file on disk.
   *
   * @example
   * ```ts
   * const writer = SimpleSpreadsheetWriter.toFile('/tmp/clients.csv')
   * ```
   */
  static toFile(filePath: string, options: CsvWriterOptions = {}): SimpleSpreadsheetWriter {
    if (typeof filePath !== 'string' || filePath.trim().length === 0) {
      throw new InvalidArgumentsException('Invalid filePath: expected a non-empty file path.')
    }
    return new SimpleSpreadsheetWriter(createWriteStream(filePath, { encoding: 'utf8' }), options)
  }

  /**
   * Creates a CSV writer streaming into any Node.js `Writable`.
   *
   * @example
   * ```ts
   * const writer = SimpleSpreadsheetWriter.toWritable(writableStream)
   * ```
   */
  static toWritable(writable: Writable, options: CsvWriterOptions = {}): SimpleSpreadsheetWriter {
    return new SimpleSpreadsheetWriter(writable, options)
  }

  /**
   * Creates a pull-driven UTF-8 `Readable` stream from an iterable or async iterable of rows.
   * Backpressure flows directly from the consumer to the row producer without buffering.
   *
   * @example
   * ```ts
   * const stream = SimpleSpreadsheetWriter.toReadable(rowsAsyncIterable, {
   *   headers: ['name', 'email'],
   * })
   * ```
   */
  static toReadable(
    rows:
      | Iterable<readonly CsvCellInput[] | Record<string, CsvCellInput>>
      | AsyncIterable<readonly CsvCellInput[] | Record<string, CsvCellInput>>,
    options: CsvStreamOptions = {}
  ): Readable {
    // Eagerly validate options so invalid delimiter / lineEnding / formulaHandling throws synchronously.
    resolveWriterOptions(options)
    return Readable.from(generateCsvChunks(rows, options))
  }

  /**
   * Streams a pull-driven CSV download through an AdonisJS `HttpContext['response']` with
   * hardened headers (`Content-Type`, sanitized `Content-Disposition`,
   * `X-Content-Type-Options: nosniff`, `Cache-Control: no-store`).
   *
   * Because the returned `Readable` is pull-driven, AdonisJS streams arbitrarily large exports
   * without deadlocking or buffering the full response in memory.
   *
   * @example
   * ```ts
   * export default class ExportsController {
   *   async index({ response }: HttpContext) {
   *     SimpleSpreadsheetWriter.streamDownload(response, 'clients.csv', streamClients(), {
   *       headers: ['name', 'email'],
   *     })
   *   }
   * }
   * ```
   */
  static streamDownload(
    response: HttpResponseLike,
    filename: string,
    rows:
      | Iterable<readonly CsvCellInput[] | Record<string, CsvCellInput>>
      | AsyncIterable<readonly CsvCellInput[] | Record<string, CsvCellInput>>,
    options: CsvStreamOptions = {}
  ): Readable {
    const stream = SimpleSpreadsheetWriter.toReadable(rows, options)
    const safeFilename = sanitizeDownloadFilename(filename)
    response.header('Content-Type', 'text/csv; charset=utf-8')
    response.header('Content-Disposition', `attachment; filename="${safeFilename}"`)
    response.header('X-Content-Type-Options', 'nosniff')
    response.header('Cache-Control', 'no-store')
    response.stream(stream)
    return stream
  }

  async #writeToSink(payload: string): Promise<void> {
    const sink = this.#sink!
    if (this.#sinkError) throw this.#sinkError
    if (this.#sinkClosed || sink.destroyed || sink.writableEnded) {
      throw new E_SPREADSHEET_WRITER_STATE(
        'Underlying writable stream is closed and cannot accept more CSV rows.'
      )
    }

    if (sink.write(payload, 'utf8')) {
      if (this.#sinkError) throw this.#sinkError
      return
    }

    await new Promise<void>((resolve, reject) => {
      const onDrain = () => {
        this.#pendingWaiter = null
        resolve()
      }
      this.#pendingWaiter = {
        resolve: () => {
          sink.off('drain', onDrain)
          resolve()
        },
        reject: (error) => {
          sink.off('drain', onDrain)
          reject(error)
        },
      }
      sink.once('drain', onDrain)
    })
  }

  async #emit(chunk: string): Promise<void> {
    if (this.#closed) {
      throw new E_SPREADSHEET_WRITER_STATE('Cannot write to a closed SimpleSpreadsheetWriter.')
    }
    if (this.#writing) {
      throw new E_SPREADSHEET_WRITER_STATE(
        'Concurrent writes on SimpleSpreadsheetWriter are not allowed; await each call before the next.'
      )
    }
    this.#writing = true
    try {
      let payload = chunk
      if (!this.#wroteBom) {
        this.#wroteBom = true
        if (this.#options.bom) payload = `\uFEFF${payload}`
      }
      if (this.#sink) {
        await this.#writeToSink(payload)
      } else {
        this.#chunks.push(payload)
      }
      this.#wroteAnyLine = true
    } finally {
      this.#writing = false
    }
  }

  /**
   * Explicitly writes a header row before any data rows.
   *
   * @example
   * ```ts
   * await writer.addHeader(['name', 'email'])
   * ```
   */
  async addHeader(headers: readonly string[]): Promise<this> {
    if (this.#headers !== null || this.#wroteAnyLine) {
      throw new E_SPREADSHEET_WRITER_STATE(
        'Cannot call addHeader() after a header or data row has already been written.'
      )
    }
    const line = `${formatCsvRow(headers, {
      delimiter: this.#options.delimiter,
      formulaHandling: this.#options.formulaHandling,
      rowNumber: 1,
      columns: headers,
    })}${this.#options.lineEnding}`
    await this.#emit(line)
    this.#headers = [...headers]
    return this
  }

  /**
   * Appends one row (either a positional cell array or a keyed record). When a keyed record is
   * written first without calling `addHeader()`, its keys become the header row automatically.
   *
   * @example
   * ```ts
   * await writer.addRow({ name: 'Ada', email: 'ada@example.com' })
   * ```
   */
  async addRow(row: readonly CsvCellInput[] | Record<string, CsvCellInput>): Promise<this> {
    if (Array.isArray(row)) {
      const line = `${formatCsvRow(row, {
        delimiter: this.#options.delimiter,
        formulaHandling: this.#options.formulaHandling,
        rowNumber: this.#headers ? this.#rowCount + 2 : this.#rowCount + 1,
        columns: this.#headers ?? undefined,
      })}${this.#options.lineEnding}`
      await this.#emit(line)
      this.#rowCount += 1
      return this
    }

    const record = row as Record<string, CsvCellInput>
    if (!this.#headers) {
      await this.addHeader(Object.keys(record))
    }
    const headers = this.#headers!
    const ordered = headers.map((key) => (Object.hasOwn(record, key) ? record[key] : undefined))
    const line = `${formatCsvRow(ordered, {
      delimiter: this.#options.delimiter,
      formulaHandling: this.#options.formulaHandling,
      rowNumber: this.#rowCount + 2,
      columns: headers,
    })}${this.#options.lineEnding}`
    await this.#emit(line)
    this.#rowCount += 1
    return this
  }

  /**
   * Appends all rows from a synchronous or asynchronous iterable sequentially.
   *
   * @example
   * ```ts
   * await writer.addRows([{ name: 'Ada' }, { name: 'Grace' }])
   * ```
   */
  async addRows(
    rows:
      | Iterable<readonly CsvCellInput[] | Record<string, CsvCellInput>>
      | AsyncIterable<readonly CsvCellInput[] | Record<string, CsvCellInput>>
  ): Promise<this> {
    for await (const row of rows) {
      await this.addRow(row)
    }
    return this
  }

  /**
   * Number of data rows written so far (excluding the header row).
   *
   * @example
   * ```ts
   * const count = writer.getNumberOfRows()
   * ```
   */
  getNumberOfRows(): number {
    return this.#rowCount
  }

  /**
   * Finalises the underlying stream (if any). Safe to call more than once; concurrent calls
   * await the same finalisation promise.
   *
   * @example
   * ```ts
   * await writer.close()
   * ```
   */
  async close(): Promise<void> {
    if (this.#closePromise) return this.#closePromise
    this.#closed = true
    this.#closePromise = this.#finishSink()
    return this.#closePromise
  }

  async #finishSink(): Promise<void> {
    const sink = this.#sink
    if (!sink) return
    if (this.#sinkError) {
      this.#detachSinkListeners()
      throw this.#sinkError
    }
    if (sink.writableFinished) {
      this.#detachSinkListeners()
      return
    }
    if (this.#sinkClosed || sink.destroyed) {
      this.#detachSinkListeners()
      throw new E_SPREADSHEET_WRITER_STATE(
        'Underlying writable stream closed before close() completed.'
      )
    }

    try {
      await new Promise<void>((resolve, reject) => {
        const onFinish = () => {
          this.#pendingWaiter = null
          resolve()
        }
        this.#pendingWaiter = {
          resolve: () => {
            sink.off('finish', onFinish)
            resolve()
          },
          reject: (error) => {
            sink.off('finish', onFinish)
            reject(error)
          },
        }
        sink.once('finish', onFinish)
        sink.end()
      })
    } finally {
      this.#detachSinkListeners()
    }
  }

  /**
   * Returns the accumulated CSV string for in-memory writers.
   *
   * @example
   * ```ts
   * const csv = writer.toString()
   * ```
   */
  toString(): string {
    if (this.#sink) {
      throw new E_SPREADSHEET_WRITER_STATE(
        'toString() is only available on in-memory SimpleSpreadsheetWriter instances.'
      )
    }
    return this.#chunks.join('')
  }

  /**
   * Returns the accumulated UTF-8 `Buffer` for in-memory writers.
   *
   * @example
   * ```ts
   * const buffer = writer.toBuffer()
   * ```
   */
  toBuffer(): Buffer {
    return Buffer.from(this.toString(), 'utf8')
  }
}
