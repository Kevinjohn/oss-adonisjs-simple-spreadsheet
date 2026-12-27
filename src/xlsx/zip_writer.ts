import { constants, crc32, deflateRawSync } from 'node:zlib'
import { E_SPREADSHEET_TOO_LARGE } from '../errors.ts'

const VERSION = 20
/** Sizes follow the data, and names are UTF-8. */
const FLAGS = 0x0808
const DEFLATED = 8
/** 1 January 1980, the earliest ZIP date, so equal input gives equal output. */
const FIXED_DATE = 0x21
const MAX_ZIP32 = 0xffffffff

interface WrittenEntry {
  name: Buffer
  offset: number
  crc: number
  compressedSize: number
  uncompressedSize: number
}

/** Builds a ZIP archive piece by piece without seeking back. Each method returns the next bytes. */
export class ZipWriter {
  readonly #entries: WrittenEntry[] = []
  #offset = 0

  #advance(...parts: Buffer[]): Buffer {
    const bytes = Buffer.concat(parts)
    this.#offset += bytes.length
    if (this.#offset > MAX_ZIP32) {
      throw new E_SPREADSHEET_TOO_LARGE('The .xlsx file exceeds the 4 GiB format limit.')
    }
    return bytes
  }

  /** Starts an entry; follow with any number of `write()` calls and one `endEntry()`. */
  startEntry(name: string): Buffer {
    const entry = {
      name: Buffer.from(name),
      offset: this.#offset,
      crc: 0,
      compressedSize: 0,
      uncompressedSize: 0,
    }
    this.#entries.push(entry)
    const header = Buffer.alloc(30)
    header.writeUInt32LE(0x04034b50, 0)
    header.writeUInt16LE(VERSION, 4)
    header.writeUInt16LE(FLAGS, 6)
    header.writeUInt16LE(DEFLATED, 8)
    header.writeUInt16LE(FIXED_DATE, 12)
    header.writeUInt16LE(entry.name.length, 26)
    return this.#advance(header, entry.name)
  }

  #deflate(content: string, finishFlush: number): Buffer {
    const entry = this.#entries.at(-1)!
    const bytes = Buffer.from(content)
    // A sync flush ends on a byte boundary, so separately compressed pieces join into one stream.
    const compressed = deflateRawSync(bytes, { finishFlush })
    entry.crc = crc32(bytes, entry.crc)
    entry.uncompressedSize += bytes.length
    entry.compressedSize += compressed.length
    if (entry.uncompressedSize > MAX_ZIP32) {
      throw new E_SPREADSHEET_TOO_LARGE('A sheet exceeds the 4 GiB format limit.')
    }
    return this.#advance(compressed)
  }

  write(content: string): Buffer {
    return this.#deflate(content, constants.Z_SYNC_FLUSH)
  }

  endEntry(content: string): Buffer {
    const data = this.#deflate(content, constants.Z_FINISH)
    const entry = this.#entries.at(-1)!
    const descriptor = Buffer.alloc(16)
    descriptor.writeUInt32LE(0x08074b50, 0)
    descriptor.writeUInt32LE(entry.crc, 4)
    descriptor.writeUInt32LE(entry.compressedSize, 8)
    descriptor.writeUInt32LE(entry.uncompressedSize, 12)
    return Buffer.concat([data, this.#advance(descriptor)])
  }

  addEntry(name: string, content: string): Buffer {
    return Buffer.concat([this.startEntry(name), this.endEntry(content)])
  }

  finish(): Buffer {
    const directoryOffset = this.#offset
    const headers = this.#entries.flatMap((entry) => {
      const header = Buffer.alloc(46)
      header.writeUInt32LE(0x02014b50, 0)
      header.writeUInt16LE(VERSION, 4)
      header.writeUInt16LE(VERSION, 6)
      header.writeUInt16LE(FLAGS, 8)
      header.writeUInt16LE(DEFLATED, 10)
      header.writeUInt16LE(FIXED_DATE, 14)
      header.writeUInt32LE(entry.crc, 16)
      header.writeUInt32LE(entry.compressedSize, 20)
      header.writeUInt32LE(entry.uncompressedSize, 24)
      header.writeUInt16LE(entry.name.length, 28)
      header.writeUInt32LE(entry.offset, 42)
      return [header, entry.name]
    })
    const directory = this.#advance(...headers)
    const end = Buffer.alloc(22)
    end.writeUInt32LE(0x06054b50, 0)
    end.writeUInt16LE(this.#entries.length, 8)
    end.writeUInt16LE(this.#entries.length, 10)
    end.writeUInt32LE(directory.length, 12)
    end.writeUInt32LE(directoryOffset, 16)
    return Buffer.concat([directory, end])
  }
}
