import { createWriteStream } from 'node:fs'
import { Readable, type Writable } from 'node:stream'
import { InvalidArgumentsException } from '@adonisjs/core/exceptions'
import { csvDriver } from './csv_driver.ts'
import { assertValidDelimiter } from './csv_parser.ts'
import { preflightEncoderRows } from './encoder_preflight.ts'
import { debug } from './debug.ts'
import { E_SPREADSHEET_WRITER_STATE } from './errors.ts'
import { assertValidFormulaHandling } from './formula_protection.ts'
import type {
  CsvCellInput,
  CsvStreamOptions,
  CsvWriterOptions,
  HttpResponseLike,
  SpreadsheetCellStyle,
  SpreadsheetRowWriteOptions,
  SpreadsheetSheetOptions,
  TabularEncoder,
} from './types.ts'

const UNSAFE_FILENAME_CHARS = /[^A-Za-z0-9._-]+/g
const MAX_DOWNLOAD_FILENAME_LENGTH = 200

function sanitizeDownloadFilename(filename: string, extension: string): string {
  const rawBase = filename
    .trim()
    .replaceAll('\\', '/')
    .split('/')
    .pop()
    ?.replace(UNSAFE_FILENAME_CHARS, '_')
    .replace(/^\.+/, '')
  const fallback = rawBase && rawBase.length > 0 ? rawBase : `export${extension}`
  const withExt = fallback.toLowerCase().endsWith(extension.toLowerCase())
    ? fallback
    : `${fallback}${extension}`
  if (withExt.length <= MAX_DOWNLOAD_FILENAME_LENGTH) return withExt
  const stem =
    withExt.slice(0, MAX_DOWNLOAD_FILENAME_LENGTH - extension.length).replace(/\.+$/, '') ||
    'export'
  return `${stem}${extension}`
}

function projectRecord(
  record: Record<string, CsvCellInput>,
  headers: readonly string[]
): CsvCellInput[] {
  return headers.map((key) => (Object.hasOwn(record, key) ? record[key] : undefined))
}

/** Validates `options` and starts the output file. */
function createEncoder(options: CsvWriterOptions): TabularEncoder {
  const delimiter = options.delimiter ?? ','
  assertValidDelimiter(delimiter)
  const lineEnding = options.lineEnding ?? '\r\n'
  if (lineEnding !== '\r\n' && lineEnding !== '\n') {
    throw new InvalidArgumentsException('Invalid lineEnding: expected "\\r\\n" or "\\n".')
  }
  const formulaHandling = options.formulaHandling ?? 'escape'
  assertValidFormulaHandling(formulaHandling)
  const encoder = (options.driver ?? csvDriver).createEncoder({
    delimiter,
    bom: options.bom ?? true,
    lineEnding,
    formulaHandling,
    sheetName: options.sheetName ?? 'Sheet1',
    columnWidths: options.columnWidths,
    freezeHeaderRow: options.freezeHeaderRow,
    headerStyle: options.headerStyle,
  })
  if (options.sheetName !== undefined && !encoder.addSheet) {
    throw new InvalidArgumentsException('Invalid sheetName: this format has no sheets.')
  }
  if (
    (options.columnWidths !== undefined ||
      options.freezeHeaderRow !== undefined ||
      options.headerStyle !== undefined) &&
    !encoder.supportsStyling
  ) {
    throw new InvalidArgumentsException(
      'Invalid style or sheet layout option: this format does not support columnWidths, freezeHeaderRow, or headerStyle.'
    )
  }
  return encoder
}

function toError(error: unknown): Error {
  return error instanceof Error ? error : new Error(String(error))
}

async function* generateChunks(
  rows:
    | Iterable<readonly CsvCellInput[] | Record<string, CsvCellInput>>
    | AsyncIterable<readonly CsvCellInput[] | Record<string, CsvCellInput>>,
  encoder: TabularEncoder,
  explicitHeaders: readonly string[] | undefined,
  noHeaderRow: boolean,
  headerStyle: SpreadsheetCellStyle | undefined,
  isCancelled: () => boolean
): AsyncGenerator<string | Uint8Array> {
  let headers: string[] | null = explicitHeaders ? [...explicitHeaders] : null
  let rowNumber = 0

  // Encoders may hold rows back to compress them together; skip their empty chunks.
  function* encode(
    cells: readonly CsvCellInput[],
    style?: SpreadsheetCellStyle
  ): Generator<string | Uint8Array> {
    rowNumber += 1
    const chunk = encoder.writeRow(cells, { rowNumber, columns: headers ?? undefined, style })
    if (chunk.length > 0) yield chunk
  }

  if (headers && !noHeaderRow) yield* encode(headers, headerStyle)

  for await (const row of rows) {
    // Rows an encoder holds back yield nothing, so a consumer that has gone would go unnoticed.
    if (isCancelled()) return
    if (Array.isArray(row)) {
      yield* encode(row)
      continue
    }

    const record = row as Record<string, CsvCellInput>
    if (!headers) {
      headers = Object.keys(record)
      if (!noHeaderRow) yield* encode(headers, headerStyle)
    }
    yield* encode(headers.map((key) => (Object.hasOwn(record, key) ? record[key] : undefined)))
  }

  if (encoder.finish) yield encoder.finish()
}

/**
 * Streaming spreadsheet writer (CSV by default) inspired by `spatie/simple-excel`'s `SimpleExcelWriter`.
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
  #chunks: Array<string | Uint8Array>
  #encoder: TabularEncoder
  #headers: string[] | null = null
  #headerStyle: SpreadsheetCellStyle | undefined
  #noHeaderRow = false
  #sheetLines = 0
  #rowCount = 0
  #closed = false
  #closePromise: Promise<void> | null = null
  #writing = false
  #activeWrite: Promise<void> = Promise.resolve()
  #complete = false
  #sinkError: Error | null = null
  #sinkClosed = false
  #pendingWaiter: {
    resolve: () => void
    reject: (error: Error) => void
  } | null = null

  private constructor(
    sink: Writable | null,
    encoder: TabularEncoder,
    headerStyle?: SpreadsheetCellStyle
  ) {
    this.#sink = sink
    this.#chunks = []
    this.#encoder = encoder
    this.#headerStyle = headerStyle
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
            'Underlying writable stream closed before the spreadsheet write completed.'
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
   * Creates an in-memory writer whose output is read via `toString()` (text formats) or `toBuffer()`.
   *
   * @example
   * ```ts
   * const writer = SimpleSpreadsheetWriter.toMemory({ bom: false })
   * ```
   */
  static toMemory(options: CsvWriterOptions = {}): SimpleSpreadsheetWriter {
    return new SimpleSpreadsheetWriter(null, createEncoder(options), options.headerStyle)
  }

  /**
   * Creates a writer streaming directly to a file on disk.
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
    // Validates the options before the file is created or truncated.
    const encoder = createEncoder(options)
    return new SimpleSpreadsheetWriter(
      createWriteStream(filePath, { encoding: 'utf8' }),
      encoder,
      options.headerStyle
    )
  }

  /**
   * Creates a writer streaming into any Node.js `Writable`.
   *
   * @example
   * ```ts
   * const writer = SimpleSpreadsheetWriter.toWritable(writableStream)
   * ```
   */
  static toWritable(writable: Writable, options: CsvWriterOptions = {}): SimpleSpreadsheetWriter {
    return new SimpleSpreadsheetWriter(writable, createEncoder(options), options.headerStyle)
  }

  /**
   * Creates a pull-driven `Readable` stream from an iterable or async iterable of rows.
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
    if (options.noHeaderRow && options.headerStyle !== undefined) {
      throw new InvalidArgumentsException('Cannot combine noHeaderRow with headerStyle.')
    }
    // Eagerly validate options so invalid delimiter / lineEnding / formulaHandling throws synchronously.
    const stream: Readable = Readable.from(
      generateChunks(
        rows,
        createEncoder(options),
        options.headers,
        options.noHeaderRow ?? false,
        options.headerStyle,
        () => stream.destroyed
      )
    )
    return stream
  }

  /**
   * Streams a pull-driven download through an AdonisJS `HttpContext['response']` with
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
    const driver = options.driver ?? csvDriver
    const stream = SimpleSpreadsheetWriter.toReadable(rows, options)
    const safeFilename = sanitizeDownloadFilename(filename, driver.extension)
    response.header('Content-Type', driver.contentType)
    response.header('Content-Disposition', `attachment; filename="${safeFilename}"`)
    response.header('X-Content-Type-Options', 'nosniff')
    response.header('Cache-Control', 'no-store')
    response.stream(stream)
    return stream
  }

  async #writeToSink(payload: string | Uint8Array): Promise<void> {
    const sink = this.#sink!
    if (this.#sinkError) throw this.#sinkError
    if (this.#sinkClosed || sink.destroyed || sink.writableEnded) {
      throw new E_SPREADSHEET_WRITER_STATE(
        'Underlying writable stream is closed and cannot accept more rows.'
      )
    }

    // Encoders may hold rows back to compress them together.
    if (payload.length === 0) return

    if (typeof payload === 'string' ? sink.write(payload, 'utf8') : sink.write(payload)) {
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

  /**
   * Runs each step and writes its output, refusing any other write until all are done. The writer
   * state is checked first, so a refused call never advances the encoder.
   */
  async #emit(...steps: Array<() => string | Uint8Array>): Promise<void> {
    if (this.#closed) {
      throw new E_SPREADSHEET_WRITER_STATE('Cannot write to a closed SimpleSpreadsheetWriter.')
    }
    if (this.#writing) {
      throw new E_SPREADSHEET_WRITER_STATE(
        'Concurrent writes on SimpleSpreadsheetWriter are not allowed; await each call before the next.'
      )
    }
    this.#writing = true
    this.#activeWrite = this.#runSteps(steps)
    await this.#activeWrite
  }

  async #runSteps(steps: Array<() => string | Uint8Array>): Promise<void> {
    try {
      for (const encode of steps) {
        const payload = encode()
        if (this.#sink) {
          await this.#writeToSink(payload)
        } else {
          this.#chunks.push(payload)
        }
      }
    } finally {
      this.#writing = false
    }
  }

  #assertNothingWritten(): void {
    if (this.#headers !== null || this.#sheetLines > 0) {
      throw new E_SPREADSHEET_WRITER_STATE(
        'Cannot call addHeader() after a header or data row has already been written.'
      )
    }
  }

  #encodeLine(cells: readonly CsvCellInput[], style?: SpreadsheetCellStyle): string | Uint8Array {
    const chunk = this.#encoder.writeRow(cells, {
      rowNumber: this.#sheetLines + 1,
      columns: this.#headers ?? undefined,
      style,
    })
    this.#sheetLines += 1
    return chunk
  }

  #encodeHeader(headers: readonly string[]): string | Uint8Array {
    const chunk = this.#encoder.writeRow(headers, {
      rowNumber: 1,
      columns: headers,
      style: this.#headerStyle,
    })
    this.#headers = [...headers]
    this.#sheetLines = 1
    return chunk
  }

  #assertRowStyleSupported(options?: SpreadsheetRowWriteOptions): SpreadsheetCellStyle | undefined {
    const style = options?.style
    if (style === undefined) return undefined
    if (!this.#encoder.supportsStyling) {
      throw new InvalidArgumentsException(
        'Cannot apply row style: this format does not support styling.'
      )
    }
    this.#encoder.validateStyle?.(style)
    return style
  }

  /**
   * Sets the declarative style applied to the current sheet's header row (`.xlsx` only).
   * Throws `InvalidArgumentsException` on formats without styling support (such as CSV) and
   * `E_SPREADSHEET_WRITER_STATE` when `noHeaderRow()` is enabled, after any header or data row has
   * been written, or after `close()`.
   *
   * @example
   * ```ts
   * writer.setHeaderStyle({ bold: true, backgroundColor: '#1E293B', fontColor: '#FFFFFF' })
   * ```
   */
  setHeaderStyle(style: SpreadsheetCellStyle): this {
    if (!this.#encoder.supportsStyling) {
      throw new InvalidArgumentsException(
        'Cannot set header style: this format does not support styling.'
      )
    }
    if (this.#closed) {
      throw new E_SPREADSHEET_WRITER_STATE(
        'Cannot call setHeaderStyle() on a closed SimpleSpreadsheetWriter.'
      )
    }
    if (this.#noHeaderRow) {
      throw new E_SPREADSHEET_WRITER_STATE(
        'Cannot call setHeaderStyle() when noHeaderRow() is enabled.'
      )
    }
    if (this.#writing || this.#headers !== null || this.#sheetLines > 0) {
      throw new E_SPREADSHEET_WRITER_STATE(
        'Cannot call setHeaderStyle() after a header or data row has already been written.'
      )
    }
    this.#encoder.validateStyle?.(style)
    this.#headerStyle = style
    return this
  }

  /**
   * Suppresses emitting header rows while keeping inferred column ordering for keyed records on
   * each sheet. Must be called before any header or data row is written and cannot be combined
   * with `headerStyle` or `setHeaderStyle()`; preserved across `addNewSheet()`.
   *
   * @example
   * ```ts
   * const writer = SimpleSpreadsheetWriter.toMemory().noHeaderRow()
   * await writer.addRow({ name: 'Ada', email: 'ada@example.com' })
   * ```
   */
  noHeaderRow(): this {
    if (this.#closed) {
      throw new E_SPREADSHEET_WRITER_STATE(
        'Cannot call noHeaderRow() on a closed SimpleSpreadsheetWriter.'
      )
    }
    if (this.#headerStyle !== undefined) {
      throw new E_SPREADSHEET_WRITER_STATE('Cannot call noHeaderRow() when headerStyle is set.')
    }
    if (this.#writing || this.#headers !== null || this.#sheetLines > 0 || this.#rowCount > 0) {
      throw new E_SPREADSHEET_WRITER_STATE(
        'Cannot call noHeaderRow() after a header or data row has already been written.'
      )
    }
    this.#noHeaderRow = true
    return this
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
    if (this.#noHeaderRow) {
      throw new E_SPREADSHEET_WRITER_STATE('Cannot call addHeader() when noHeaderRow() is enabled.')
    }
    this.#assertNothingWritten()
    await this.#emit(() => this.#encodeHeader(headers))
    return this
  }

  /**
   * Appends one row (either a positional cell array or a keyed record). When a keyed record is
   * written first without calling `addHeader()`, its keys become the header row automatically
   * (or lock column order without emitting a header line when `noHeaderRow()` is enabled).
   *
   * @example
   * ```ts
   * await writer.addRow({ name: 'Ada', email: 'ada@example.com' })
   * ```
   */
  async addRow(
    row: readonly CsvCellInput[] | Record<string, CsvCellInput>,
    options?: SpreadsheetRowWriteOptions
  ): Promise<this> {
    const style = this.#assertRowStyleSupported(options)
    if (Array.isArray(row)) {
      await this.#emit(() => this.#encodeLine(row, style))
      this.#rowCount += 1
      return this
    }

    const record = row as Record<string, CsvCellInput>
    if (this.#headers) {
      await this.#emit(() => this.#encodeLine(projectRecord(record, this.#headers!), style))
    } else if (this.#noHeaderRow) {
      await this.#emit(() => {
        const keys = Object.keys(record)
        const chunk = this.#encoder.writeRow(projectRecord(record, keys), {
          rowNumber: this.#sheetLines + 1,
          columns: keys,
          style,
        })
        this.#headers = keys
        this.#sheetLines += 1
        return chunk
      })
    } else {
      this.#assertNothingWritten()
      const headers = Object.keys(record)
      const cells = projectRecord(record, headers)
      await this.#emit(
        () => {
          preflightEncoderRows(this.#encoder, [
            {
              cells: headers,
              context: { rowNumber: 1, columns: headers, style: this.#headerStyle },
            },
            {
              cells,
              context: { rowNumber: 2, columns: headers, style },
            },
          ])
          return this.#encodeHeader(headers)
        },
        () => this.#encodeLine(cells, style)
      )
    }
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
      | AsyncIterable<readonly CsvCellInput[] | Record<string, CsvCellInput>>,
    options?: SpreadsheetRowWriteOptions
  ): Promise<this> {
    this.#assertRowStyleSupported(options)
    for await (const row of rows) {
      await this.addRow(row, options)
    }
    return this
  }

  /**
   * Ends the current sheet and starts another, for formats that have sheets. The new sheet starts
   * without a header row or inherited `headerStyle` and may specify its own `columnWidths`,
   * `freezeHeaderRow`, and `headerStyle`; `getNumberOfRows()` keeps counting across sheets.
   *
   * @example
   * ```ts
   * await writer.addNewSheet('Contacts', { freezeHeaderRow: true, columnWidths: [24, 32] })
   * ```
   */
  async addNewSheet(name: string, options?: SpreadsheetSheetOptions): Promise<this> {
    const encoder = this.#encoder
    if (!encoder.addSheet) {
      throw new InvalidArgumentsException('Cannot add a sheet: this format has no sheets.')
    }
    if (
      options !== undefined &&
      (options.columnWidths !== undefined ||
        options.freezeHeaderRow !== undefined ||
        options.headerStyle !== undefined) &&
      !encoder.supportsStyling
    ) {
      throw new InvalidArgumentsException(
        'Invalid style or sheet layout option: this format does not support columnWidths, freezeHeaderRow, or headerStyle.'
      )
    }
    if (this.#noHeaderRow && options?.headerStyle !== undefined) {
      throw new E_SPREADSHEET_WRITER_STATE(
        'Cannot set headerStyle on addNewSheet() when noHeaderRow() is enabled.'
      )
    }
    await this.#emit(() => {
      const chunk = encoder.addSheet!(name, options)
      this.#headers = null
      this.#sheetLines = 0
      this.#headerStyle = options?.headerStyle
      return chunk
    })
    return this
  }

  /**
   * Renames the currently active sheet, for formats that have sheets. Throws
   * `InvalidArgumentsException` on CSV writers and `E_SPREADSHEET_WRITER_STATE` after `close()`.
   *
   * @example
   * ```ts
   * writer.nameCurrentSheet('Clients')
   * ```
   */
  nameCurrentSheet(name: string): this {
    if (!this.#encoder.renameCurrentSheet) {
      throw new InvalidArgumentsException('Cannot name a sheet: this format has no sheets.')
    }
    if (this.#closed) {
      throw new E_SPREADSHEET_WRITER_STATE(
        'Cannot call nameCurrentSheet() on a closed SimpleSpreadsheetWriter.'
      )
    }
    if (this.#writing) {
      throw new E_SPREADSHEET_WRITER_STATE(
        'Concurrent writes on SimpleSpreadsheetWriter are not allowed; await each call before the next.'
      )
    }
    this.#encoder.renameCurrentSheet(name)
    return this
  }

  /**
   * Number of data rows written so far (excluding header rows).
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

  /**
   * Finalises the writer automatically at the end of an `await using` block by delegating to
   * `close()`.
   *
   * @example
   * ```ts
   * await using writer = SimpleSpreadsheetWriter.toFile('/tmp/clients.csv')
   * await writer.addRow({ name: 'Ada' })
   * ```
   */
  async [Symbol.asyncDispose](): Promise<void> {
    return this.close()
  }

  async #finishSink(): Promise<void> {
    const sink = this.#sink
    // Let a write that is still draining complete; its own caller receives any error.
    if (this.#writing) await this.#activeWrite.catch(() => {})
    if (!sink) {
      if (this.#encoder.finish) this.#chunks.push(this.#encoder.finish())
      this.#complete = true
      return
    }
    if (this.#sinkError) {
      this.#detachSinkListeners()
      throw this.#sinkError
    }
    if (sink.writableFinished) {
      this.#detachSinkListeners()
      if (this.#encoder.finish) {
        throw new E_SPREADSHEET_WRITER_STATE(
          'Underlying writable stream ended before the file was complete.'
        )
      }
      return
    }
    if (this.#sinkClosed || sink.destroyed) {
      this.#detachSinkListeners()
      throw new E_SPREADSHEET_WRITER_STATE(
        'Underlying writable stream closed before close() completed.'
      )
    }

    let ending: string | Uint8Array | undefined
    try {
      ending = this.#encoder.finish?.()
    } catch (error) {
      this.#detachSinkListeners()
      sink.destroy()
      throw error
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
        if (ending !== undefined) sink.write(ending)
        sink.end()
      })
    } finally {
      this.#detachSinkListeners()
    }
  }

  /**
   * Returns the accumulated text for in-memory writers of a text format such as CSV.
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
    if (this.#chunks.some((chunk) => typeof chunk !== 'string')) {
      throw new E_SPREADSHEET_WRITER_STATE(
        'toString() is not available for a binary format; use toBuffer().'
      )
    }
    return this.#chunks.join('')
  }

  /**
   * Returns the accumulated `Buffer` for in-memory writers. Formats such as `.xlsx` are only complete
   * after `close()`, so calling this earlier throws `E_SPREADSHEET_WRITER_STATE`.
   *
   * @example
   * ```ts
   * const buffer = writer.toBuffer()
   * ```
   */
  toBuffer(): Buffer {
    if (this.#sink) {
      throw new E_SPREADSHEET_WRITER_STATE(
        'toBuffer() is only available on in-memory SimpleSpreadsheetWriter instances.'
      )
    }
    if (this.#encoder.finish && !this.#complete) {
      throw new E_SPREADSHEET_WRITER_STATE(
        'toBuffer() needs close() to have succeeded first for this format.'
      )
    }
    return Buffer.concat(
      this.#chunks.map((chunk) => (typeof chunk === 'string' ? Buffer.from(chunk) : chunk))
    )
  }
}
