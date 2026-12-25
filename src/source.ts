import { createReadStream } from 'node:fs'
import { InvalidArgumentsException } from '@adonisjs/core/exceptions'
import { E_SPREADSHEET_MALFORMED } from './errors.ts'
import type { CsvSourceInput, MultipartFileLike } from './types.ts'

/** Internal lazy source descriptor so file paths are never opened until iteration begins. */
export type InternalCsvSource =
  | { kind: 'text'; value: string }
  | { kind: 'bytes'; value: Uint8Array }
  | { kind: 'file'; path: string }
  | { kind: 'multipart'; file: MultipartFileLike }
  | { kind: 'iterable'; iterable: AsyncIterable<string | Uint8Array> }

function isAsyncIterable(value: unknown): value is AsyncIterable<string | Uint8Array> {
  return (
    typeof value === 'object' &&
    value !== null &&
    Symbol.asyncIterator in value &&
    typeof (value as { [Symbol.asyncIterator]?: unknown })[Symbol.asyncIterator] === 'function'
  )
}

function isMultipartFileLike(value: unknown): value is MultipartFileLike {
  if (typeof value !== 'object' || value === null || value instanceof Uint8Array) return false
  if (isAsyncIterable(value)) return false
  return 'tmpPath' in value || 'clientName' in value
}

/** Normalises a public `CsvSourceInput` into a validated internal lazy source descriptor. */
export function normalizeCsvSource(source: CsvSourceInput): InternalCsvSource {
  if (typeof source === 'string') return { kind: 'text', value: source }
  if (source instanceof Uint8Array) return { kind: 'bytes', value: source }
  if (isAsyncIterable(source)) return { kind: 'iterable', iterable: source }
  if (isMultipartFileLike(source)) return { kind: 'multipart', file: source }
  throw new InvalidArgumentsException(
    'Invalid CSV source: expected a string, Uint8Array, AsyncIterable, or MultipartFile.'
  )
}

/** Opens an async chunk iterator for `source`, closing file handles reliably in `finally`. */
export async function* openCsvSourceChunks(
  source: InternalCsvSource
): AsyncGenerator<string | Uint8Array> {
  if (source.kind === 'text') {
    yield source.value
    return
  }
  if (source.kind === 'bytes') {
    yield source.value
    return
  }
  if (source.kind === 'file') {
    const stream = createReadStream(source.path)
    try {
      for await (const chunk of stream) {
        yield chunk as Buffer
      }
    } finally {
      stream.destroy()
    }
    return
  }
  if (source.kind === 'multipart') {
    if (typeof source.file.tmpPath !== 'string' || source.file.tmpPath.length === 0) {
      throw new E_SPREADSHEET_MALFORMED('Multipart file has no temporary path to read.')
    }
    const stream = createReadStream(source.file.tmpPath)
    try {
      for await (const chunk of stream) {
        yield chunk as Buffer
      }
    } finally {
      stream.destroy()
    }
    return
  }
  for await (const chunk of source.iterable) {
    yield chunk
  }
}
