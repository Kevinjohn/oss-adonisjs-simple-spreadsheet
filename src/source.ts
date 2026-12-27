import { createReadStream } from 'node:fs'
import { InvalidArgumentsException } from '@adonisjs/core/exceptions'
import { E_SPREADSHEET_MALFORMED } from './errors.ts'
import type { CsvSourceInput, MultipartFileLike } from './types.ts'

/** Internal lazy source descriptor so file paths are never opened until iteration begins. */
export type InternalCsvSource =
  | { kind: 'text'; value: string }
  | { kind: 'bytes'; value: Uint8Array }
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

export const NOT_A_WORKBOOK =
  'This file is not an .xlsx workbook. Save it as .xlsx from your spreadsheet application.'

/** Bytes needed to recognise a workbook. */
export const SIGNATURE_LENGTH = 4
const ZIP_SIGNATURE = Buffer.from([0x50, 0x4b, 0x03, 0x04])
const OLE2_SIGNATURE = Buffer.from([0xd0, 0xcf, 0x11, 0xe0])

export function hasZipSignature(bytes: Buffer): boolean {
  return bytes.subarray(0, SIGNATURE_LENGTH).equals(ZIP_SIGNATURE)
}

/** Recognises legacy `.xls` files, and the container Excel puts password-protected files in. */
export function hasOle2Signature(bytes: Buffer): boolean {
  return bytes.subarray(0, SIGNATURE_LENGTH).equals(OLE2_SIGNATURE)
}

export function hasWorkbookSignature(bytes: Buffer): boolean {
  return hasZipSignature(bytes) || hasOle2Signature(bytes)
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
