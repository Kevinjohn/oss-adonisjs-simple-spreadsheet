import { crc32, createInflateRaw } from 'node:zlib'
import { debug } from '../debug.ts'
import { E_SPREADSHEET_MALFORMED, E_SPREADSHEET_TOO_LARGE } from '../errors.ts'
import type { SpreadsheetLimits } from '../types.ts'

const LOCAL_HEADER = 0x04034b50
const CENTRAL_HEADER = 0x02014b50
const END_OF_CENTRAL_DIRECTORY = 0x06054b50
const LOCAL_HEADER_SIZE = 30
const CENTRAL_HEADER_SIZE = 46
const END_RECORD_SIZE = 22
const MAX_COMMENT_SIZE = 0xffff

/** Marks a value that is in the ZIP64 extra field instead. */
const IN_ZIP64_FIELD = 0xffffffff
const ZIP64_FIELD = 0x0001

const STORED = 0
const DEFLATED = 8
const ENCRYPTED_FLAG = 0x1

/** Small entries can exceed the ratio harmlessly, so it applies only above this output size. */
const RATIO_FLOOR_BYTES = 64 * 1024
/** Uncompressed entries are handed on in pieces too, so parsing one never blocks for long. */
const STORED_CHUNK_BYTES = 16 * 1024

interface ZipEntry {
  name: string
  method: number
  crc: number
  compressedSize: number
  uncompressedSize: number
  offset: number
}

function malformed(detail: string, cause?: unknown): Error {
  return new E_SPREADSHEET_MALFORMED(`The .xlsx archive is corrupt: ${detail}.`, { cause })
}

function findEndRecord(bytes: Buffer): number {
  const lowest = Math.max(0, bytes.length - END_RECORD_SIZE - MAX_COMMENT_SIZE)
  for (let at = bytes.length - END_RECORD_SIZE; at >= lowest; at -= 1) {
    if (
      bytes.readUInt32LE(at) === END_OF_CENTRAL_DIRECTORY &&
      at + END_RECORD_SIZE + bytes.readUInt16LE(at + 20) === bytes.length
    ) {
      return at
    }
  }
  throw malformed('it has no central directory')
}

/** Takes the real sizes and offset from the ZIP64 field, which some writers add to small files. */
function applyZip64Field(entry: ZipEntry, extra: Buffer): void {
  const missing = (['uncompressedSize', 'compressedSize', 'offset'] as const).filter(
    (key) => entry[key] === IN_ZIP64_FIELD
  )
  if (missing.length === 0) return
  for (let at = 0; at + 4 <= extra.length; at += 4 + extra.readUInt16LE(at + 2)) {
    if (extra.readUInt16LE(at) !== ZIP64_FIELD) continue
    if (at + 4 + missing.length * 8 > extra.length) break
    for (const [index, key] of missing.entries()) {
      entry[key] = Number(extra.readBigUInt64LE(at + 4 + index * 8))
    }
    return
  }
  throw malformed(`"${entry.name}" has no readable size`)
}

function assertSafeEntryName(name: string): void {
  if (
    name.length === 0 ||
    name.startsWith('/') ||
    name.includes('\\') ||
    name.includes('\0') ||
    name.split('/').includes('..')
  ) {
    throw malformed('it contains an unsafe entry name')
  }
}

/**
 * Read-only view of a ZIP archive already held in memory (its size is bounded by `maxBytes`).
 * Entries are only decompressed when read, one bounded chunk at a time.
 */
export class ZipArchive {
  readonly #bytes: Buffer
  readonly #limits: Required<SpreadsheetLimits>
  // Part names are case-insensitive in Office files.
  readonly #entries = new Map<string, ZipEntry>()
  #inflatedBytes = 0

  constructor(bytes: Buffer, limits: Required<SpreadsheetLimits>) {
    this.#bytes = bytes
    this.#limits = limits
    this.#readDirectory()
  }

  #readDirectory(): void {
    const bytes = this.#bytes
    const end = findEndRecord(bytes)
    const count = bytes.readUInt16LE(end + 10)
    if (count > this.#limits.maxEntries) {
      debug('rejecting archive with %d entries', count)
      throw new E_SPREADSHEET_TOO_LARGE(
        `The .xlsx archive exceeds the ${this.#limits.maxEntries}-entry limit.`
      )
    }

    let at = bytes.readUInt32LE(end + 16)
    let declaredBytes = 0
    for (let index = 0; index < count; index += 1) {
      if (at + CENTRAL_HEADER_SIZE > end || bytes.readUInt32LE(at) !== CENTRAL_HEADER) {
        throw malformed('its central directory is damaged')
      }
      const nameEnd = at + CENTRAL_HEADER_SIZE + bytes.readUInt16LE(at + 28)
      if (nameEnd > end) throw malformed('its central directory is damaged')
      const name = bytes.toString('utf8', at + CENTRAL_HEADER_SIZE, nameEnd)
      assertSafeEntryName(name)

      if (bytes.readUInt16LE(at + 8) & ENCRYPTED_FLAG) {
        throw new E_SPREADSHEET_MALFORMED(
          'Password-protected workbooks are not supported. Remove the password and save it again.'
        )
      }

      const entry: ZipEntry = {
        name,
        method: bytes.readUInt16LE(at + 10),
        crc: bytes.readUInt32LE(at + 16),
        compressedSize: bytes.readUInt32LE(at + 20),
        uncompressedSize: bytes.readUInt32LE(at + 24),
        offset: bytes.readUInt32LE(at + 42),
      }
      const extraEnd = nameEnd + bytes.readUInt16LE(at + 30)
      applyZip64Field(entry, bytes.subarray(nameEnd, Math.min(extraEnd, end)))
      const key = name.toLowerCase()
      if (this.#entries.has(key)) throw malformed('it contains the same entry twice')
      this.#entries.set(key, entry)
      declaredBytes += entry.uncompressedSize
      at = extraEnd + bytes.readUInt16LE(at + 32)
    }
    // Refuse early on what the archive admits to; `read()` enforces the real size.
    if (declaredBytes > this.#limits.maxUncompressedBytes) this.#refuseExpansion()
  }

  #refuseExpansion(): never {
    debug('rejecting archive exceeding maxUncompressedBytes=%d', this.#limits.maxUncompressedBytes)
    throw new E_SPREADSHEET_TOO_LARGE(
      `The .xlsx archive exceeds the ${this.#limits.maxUncompressedBytes}-byte decompressed limit.`
    )
  }

  /** Reports whether the archive contains `name`. */
  has(name: string): boolean {
    return this.#entries.has(name.toLowerCase())
  }

  #locateData(entry: ZipEntry): Buffer {
    const bytes = this.#bytes
    const { offset } = entry
    if (offset + LOCAL_HEADER_SIZE > bytes.length || bytes.readUInt32LE(offset) !== LOCAL_HEADER) {
      throw malformed(`"${entry.name}" is damaged`)
    }
    const start =
      offset + LOCAL_HEADER_SIZE + bytes.readUInt16LE(offset + 26) + bytes.readUInt16LE(offset + 28)
    const stop = start + entry.compressedSize
    if (stop > bytes.length) throw malformed(`"${entry.name}" is truncated`)
    return bytes.subarray(start, stop)
  }

  async *#decompress(entry: ZipEntry, data: Buffer): AsyncGenerator<Buffer> {
    if (entry.method === STORED) {
      for (let at = 0; at < data.length; at += STORED_CHUNK_BYTES) {
        yield data.subarray(at, at + STORED_CHUNK_BYTES)
      }
      return
    }
    if (entry.method !== DEFLATED) {
      throw malformed(`"${entry.name}" uses an unsupported compression method`)
    }
    const { maxCompressionRatio } = this.#limits
    const inflate = createInflateRaw()
    inflate.end(data)
    let size = 0
    try {
      for await (const chunk of inflate as AsyncIterable<Buffer>) {
        size += chunk.length
        // Measured on the input really used: padding after the compressed data earns nothing.
        if (size > Math.max(RATIO_FLOOR_BYTES, inflate.bytesWritten * maxCompressionRatio)) {
          debug('rejecting entry %s exceeding its compression ratio', entry.name)
          throw new E_SPREADSHEET_TOO_LARGE(
            `The .xlsx archive exceeds the ${maxCompressionRatio}:1 compression ratio limit.`
          )
        }
        yield chunk
      }
    } catch (error) {
      if (error instanceof E_SPREADSHEET_TOO_LARGE) throw error
      throw malformed(`"${entry.name}" cannot be decompressed`, error)
    }
    if (inflate.bytesWritten !== data.length) {
      throw malformed(`"${entry.name}" has data after its end`)
    }
  }

  /** Streams the decompressed bytes of `name`, enforcing every expansion limit as they appear. */
  async *read(name: string): AsyncGenerator<Buffer> {
    const entry = this.#entries.get(name.toLowerCase())
    if (!entry) throw malformed(`"${name}" is missing`)

    const data = this.#locateData(entry)
    let size = 0
    let checksum = 0
    for await (const chunk of this.#decompress(entry, data)) {
      size += chunk.length
      this.#inflatedBytes += chunk.length
      if (this.#inflatedBytes > this.#limits.maxUncompressedBytes) this.#refuseExpansion()
      checksum = crc32(chunk, checksum)
      yield chunk
    }
    if (size !== entry.uncompressedSize || checksum !== entry.crc) {
      throw malformed(`"${entry.name}" does not match its checksum`)
    }
  }
}
