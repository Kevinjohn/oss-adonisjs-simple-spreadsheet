import { crc32, deflateRawSync } from 'node:zlib'

export interface TestEntry {
  name: string
  content: string | Buffer
  flags?: number
  method?: number
  declaredSize?: number
  crc?: number
  /** Bytes added after the compressed data and counted as part of it. */
  padding?: number
  /** Move the sizes and offset into a ZIP64 field, as some streaming writers always do. */
  zip64?: boolean
}

/** Builds a ZIP archive byte by byte, independently of the package's own writer. */
export function buildZip(entries: TestEntry[]): Buffer {
  const bodies: Buffer[] = []
  const directory: Buffer[] = []
  let offset = 0
  for (const entry of entries) {
    const raw = Buffer.from(entry.content)
    const method = entry.method ?? 8
    const compressed = method === 8 ? deflateRawSync(raw) : raw
    const data = Buffer.concat([compressed, Buffer.alloc(entry.padding ?? 0)])
    const name = Buffer.from(entry.name)
    const shared = Buffer.alloc(26)
    shared.writeUInt16LE(20, 0)
    shared.writeUInt16LE(entry.flags ?? 0, 2)
    shared.writeUInt16LE(method, 4)
    shared.writeUInt32LE(entry.crc ?? crc32(raw), 10)
    shared.writeUInt32LE(data.length, 14)
    shared.writeUInt32LE(entry.declaredSize ?? raw.length, 18)
    shared.writeUInt16LE(name.length, 22)
    const position = Buffer.alloc(14)
    position.writeUInt32LE(offset, 10)
    const central = Buffer.from(shared)
    let extra = Buffer.alloc(0)
    if (entry.zip64) {
      extra = Buffer.alloc(28)
      extra.writeUInt16LE(0x0001, 0)
      extra.writeUInt16LE(24, 2)
      extra.writeBigUInt64LE(BigInt(raw.length), 4)
      extra.writeBigUInt64LE(BigInt(data.length), 12)
      extra.writeBigUInt64LE(BigInt(offset), 20)
      // An unrelated field first, to be skipped.
      extra = Buffer.concat([Buffer.from([0x55, 0x54, 1, 0, 0]), extra])
      central.writeUInt32LE(0xffffffff, 14)
      central.writeUInt32LE(0xffffffff, 18)
      central.writeUInt16LE(extra.length, 24)
      position.writeUInt32LE(0xffffffff, 10)
    }
    const body = Buffer.concat([Buffer.from('PK\x03\x04'), shared, name, data])
    bodies.push(body)
    directory.push(Buffer.from('PK\x01\x02\x14\x00'), central, position, name, extra)
    offset += body.length
  }
  const directoryBytes = Buffer.concat(directory)
  const end = Buffer.alloc(22)
  end.write('PK\x05\x06', 'latin1')
  end.writeUInt16LE(entries.length, 8)
  end.writeUInt16LE(entries.length, 10)
  end.writeUInt32LE(directoryBytes.length, 12)
  end.writeUInt32LE(offset, 16)
  return Buffer.concat([...bodies, directoryBytes, end])
}

export interface TestWorkbook {
  /** Content of `<sheetData>` for the only sheet. */
  rows?: string
  /** Complete worksheet document, replacing `rows`. */
  sheet?: string | Buffer
  /** Content of `<sst>`. */
  strings?: string
  /** Content of `<styleSheet>`. */
  styles?: string
  date1904?: boolean
  extra?: TestEntry[]
}

export function workbookEntries(options: TestWorkbook = {}): TestEntry[] {
  const relationship = (id: string, type: string, target: string) =>
    `<Relationship Id="${id}" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/${type}" Target="${target}"/>`
  return [
    {
      name: 'xl/workbook.xml',
      content: `<workbook><workbookPr date1904="${options.date1904 ? 1 : 0}"/><sheets><sheet name="Data" sheetId="1" r:id="rId1"/></sheets></workbook>`,
    },
    {
      name: 'xl/_rels/workbook.xml.rels',
      content: `<Relationships>${relationship('rId1', 'worksheet', 'worksheets/sheet1.xml')}${
        options.strings === undefined
          ? ''
          : relationship('rId2', 'sharedStrings', 'sharedStrings.xml')
      }${options.styles === undefined ? '' : relationship('rId3', 'styles', '/xl/styles.xml')}</Relationships>`,
    },
    {
      name: 'xl/worksheets/sheet1.xml',
      content:
        options.sheet ?? `<worksheet><sheetData>${options.rows ?? ''}</sheetData></worksheet>`,
    },
    ...(options.strings === undefined
      ? []
      : [{ name: 'xl/sharedStrings.xml', content: `<sst>${options.strings}</sst>` }]),
    ...(options.styles === undefined
      ? []
      : [{ name: 'xl/styles.xml', content: `<styleSheet>${options.styles}</styleSheet>` }]),
    ...(options.extra ?? []),
  ]
}

export function buildWorkbook(options: TestWorkbook = {}): Buffer {
  return buildZip(workbookEntries(options))
}

/** Inline string cell. */
export function text(reference: string, value: string): string {
  return `<c r="${reference}" t="inlineStr"><is><t>${value}</t></is></c>`
}
