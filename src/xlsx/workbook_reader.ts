import { posix } from 'node:path'
import { InvalidArgumentsException } from '@adonisjs/core/exceptions'
import {
  assertPreambleWithinLimits,
  assertValidHeaderOnRow,
  resolveSpreadsheetLimits,
} from '../csv_parser.ts'
import { debug } from '../debug.ts'
import { E_SPREADSHEET_MALFORMED, E_SPREADSHEET_TOO_LARGE } from '../errors.ts'
import {
  NOT_A_WORKBOOK,
  hasOle2Signature,
  hasZipSignature,
  normalizeCsvSource,
  openCsvSourceChunks,
} from '../source.ts'
import type {
  CsvSourceInput,
  RawTabularRecord,
  SpreadsheetLimits,
  TabularReadOptions,
} from '../types.ts'
import {
  MAX_SHEET_ROWS,
  type SharedFormula,
  moveFormula,
  parseCellReference,
} from './cell_references.ts'
import {
  type DateKind,
  classifyBuiltInFormat,
  classifyFormatCode,
  formatDateSerial,
} from './dates.ts'
import { parseXml, readXml } from './xml.ts'
import { ZipArchive } from './zip_reader.ts'

/** Characters in one cell, by Excel's limit. */
export const MAX_CELL_LENGTH = 32_767
/** The same limit before decoding, where one character can take seven (`_x0041_`). */
const MAX_RAW_TEXT_LENGTH = MAX_CELL_LENGTH * 7

const PACKAGE_RELATIONSHIPS_PATH = '_rels/.rels'
const DEFAULT_WORKBOOK_PATH = 'xl/workbook.xml'

interface Workbook {
  archive: ZipArchive
  limits: Required<SpreadsheetLimits>
  date1904: boolean
  /** Worksheets in workbook order. */
  sheets: Array<{ name: string; path: string }>
  sharedStringsPath?: string
  stylesPath?: string
}

/** Collects the source, which `maxBytes` keeps small: the ZIP directory is at the end of the file. */
async function readSource(source: CsvSourceInput, maxBytes: number): Promise<Buffer> {
  const chunks: Uint8Array[] = []
  let size = 0
  for await (const chunk of openCsvSourceChunks(normalizeCsvSource(source))) {
    if (typeof chunk === 'string') {
      throw new InvalidArgumentsException('Invalid .xlsx source: expected bytes, not a string.')
    }
    size += chunk.byteLength
    if (size > maxBytes) {
      debug('rejecting input exceeding maxBytes=%d', maxBytes)
      throw new E_SPREADSHEET_TOO_LARGE(`Spreadsheet exceeds the ${maxBytes}-byte limit.`)
    }
    // Copied, because a producer may reuse its buffer for the next chunk.
    chunks.push(Uint8Array.from(chunk))
  }
  return Buffer.concat(chunks)
}

function assertXlsxBytes(bytes: Buffer): void {
  if (hasZipSignature(bytes)) return
  throw new E_SPREADSHEET_MALFORMED(
    hasOle2Signature(bytes)
      ? 'This is a legacy .xls or password-protected workbook. Save it without a password as .xlsx or CSV UTF-8.'
      : NOT_A_WORKBOOK
  )
}

interface Relationship {
  type: string
  path: string
}

/** Reads a relationships part, resolving its targets against `folder`. */
async function readRelationships(
  archive: ZipArchive,
  path: string,
  folder: string
): Promise<Map<string, Relationship>> {
  const relationships = new Map<string, Relationship>()
  await readXml(archive.read(path), {
    open(name, attributes) {
      if (name !== 'Relationship') return
      const target = attributes.get('Target') ?? ''
      relationships.set(attributes.get('Id') ?? '', {
        type: posix.basename(attributes.get('Type') ?? ''),
        path: posix.join('/', target.startsWith('/') ? '' : folder, target).slice(1),
      })
    },
  })
  return relationships
}

function findPath(relationships: Map<string, Relationship>, type: string): string | undefined {
  return [...relationships.values()].find((relationship) => relationship.type === type)?.path
}

/** Finds the main part, which some producers do not call `xl/workbook.xml`. */
async function findWorkbookPath(archive: ZipArchive): Promise<string> {
  const declared = archive.has(PACKAGE_RELATIONSHIPS_PATH)
    ? findPath(await readRelationships(archive, PACKAGE_RELATIONSHIPS_PATH, ''), 'officeDocument')
    : undefined
  const path = declared ?? DEFAULT_WORKBOOK_PATH
  if (!archive.has(path)) throw new E_SPREADSHEET_MALFORMED(NOT_A_WORKBOOK)
  return path
}

async function openWorkbook(
  source: CsvSourceInput,
  options?: SpreadsheetLimits
): Promise<Workbook> {
  const limits = resolveSpreadsheetLimits(options)
  const bytes = await readSource(source, limits.maxBytes)
  assertXlsxBytes(bytes)
  const archive = new ZipArchive(bytes, limits)
  const workbookPath = await findWorkbookPath(archive)

  let date1904 = false
  const declared: Array<{ name: string; relationshipId: string }> = []
  await readXml(archive.read(workbookPath), {
    open(name, attributes, parent) {
      if (name === 'workbookPr' && parent === 'workbook') {
        date1904 = ['1', 'true'].includes(attributes.get('date1904') ?? '')
      } else if (name === 'sheet' && parent === 'sheets') {
        const relationshipId = [...attributes].find(([key]) => key.endsWith(':id'))?.[1]
        declared.push({ name: attributes.get('name') ?? '', relationshipId: relationshipId ?? '' })
      }
    },
  })

  const folder = posix.dirname(workbookPath)
  const relationships = await readRelationships(
    archive,
    posix.join(folder, '_rels', `${posix.basename(workbookPath)}.rels`),
    folder
  )
  return {
    archive,
    limits,
    date1904,
    sheets: declared.flatMap(({ name, relationshipId }) => {
      const relationship = relationships.get(relationshipId)
      // Chart sheets and macro sheets have no rows.
      if (!relationship) {
        throw new E_SPREADSHEET_MALFORMED(`The workbook does not say where sheet "${name}" is.`)
      }
      return relationship.type === 'worksheet' ? [{ name, path: relationship.path }] : []
    }),
    sharedStringsPath: findPath(relationships, 'sharedStrings'),
    stylesPath: findPath(relationships, 'styles'),
  }
}

/** Joins two pieces of cell text, refusing more than a cell can hold before any of it is decoded. */
function appendText(text: string, piece: string, rowNumber?: number): string {
  if (text.length + piece.length > MAX_RAW_TEXT_LENGTH) {
    debug('rejecting text longer than one cell can hold')
    throw new E_SPREADSHEET_TOO_LARGE(
      `Cell text exceeds Excel's ${MAX_CELL_LENGTH}-character limit.`,
      { rowNumber }
    )
  }
  return text + piece
}

/** Decodes the `_xHHHH_` form Excel uses for characters XML cannot hold. */
function decodeEscapes(value: string): string {
  if (!value.includes('_x')) return value
  return value.replace(/_x([0-9a-fA-F]{4})_/g, (_, hex: string) =>
    String.fromCharCode(Number.parseInt(hex, 16))
  )
}

/** True for `<t>` elements holding cell text, which leaves out phonetic guides (`<rPh>`). */
function isStringText(name: string, parent: string, container: string): boolean {
  return name === 't' && (parent === container || parent === 'r')
}

async function readSharedStrings({ archive, limits, sharedStringsPath }: Workbook) {
  const strings: string[] = []
  if (sharedStringsPath === undefined) return strings
  let current = ''
  let piece = ''
  let isCapturing = false
  await readXml(archive.read(sharedStringsPath), {
    open(name, _attributes, parent) {
      if (name === 'si') current = ''
      piece = ''
      isCapturing = isStringText(name, parent, 'si')
    },
    text(value) {
      if (isCapturing) piece = appendText(piece, value)
    },
    close(name) {
      if (isCapturing) current = appendText(current, decodeEscapes(piece))
      isCapturing = false
      if (name !== 'si') return
      if (strings.length >= limits.maxSharedStrings) {
        debug('rejecting workbook exceeding maxSharedStrings=%d', limits.maxSharedStrings)
        throw new E_SPREADSHEET_TOO_LARGE(
          `Spreadsheet exceeds the ${limits.maxSharedStrings}-shared-string limit.`
        )
      }
      strings.push(current)
    },
  })
  return strings
}

/** Lists, by cell style index, which styles display a date or time. */
async function readDateStyles({ archive, stylesPath }: Workbook): Promise<Array<DateKind | null>> {
  const styles: Array<DateKind | null> = []
  if (stylesPath === undefined) return styles
  const custom = new Map<number, DateKind | null>()
  await readXml(archive.read(stylesPath), {
    open(name, attributes, parent) {
      const id = Number(attributes.get('numFmtId') ?? 0)
      if (name === 'numFmt' && parent === 'numFmts') {
        custom.set(id, classifyFormatCode(attributes.get('formatCode') ?? ''))
      } else if (name === 'xf' && parent === 'cellXfs') {
        styles.push(custom.has(id) ? custom.get(id)! : classifyBuiltInFormat(id))
      }
    },
  })
  return styles
}

/** Turns worksheet XML events into records. */
class SheetRecords {
  readonly #workbook: Workbook
  readonly #strings: readonly string[]
  readonly #dateStyles: ReadonlyArray<DateKind | null>
  readonly #countFirstRowAsHeader: boolean
  readonly #headerOnRow: number | undefined
  readonly #preserveEmptyRows: boolean
  #ready: RawTabularRecord[] = []
  #emittedCount = 0
  #expandedCharacters = 0
  /** Formulas that later cells can refer to, by the index the file gives them. */
  #sharedFormulas = new Map<string, SharedFormula>()

  #rowNumber = 0
  #cells: string[] = []
  #cachedValues = new Map<number, string>()
  #sharedText = new Map<number, () => string>()

  #column = -1
  #type = 'n'
  #style = 0
  #value: string | null = null
  #formula: string | null = null
  #sharedIndex: string | undefined
  #startsGroup = false
  #capturing: 'value' | 'text' | 'formula' | null = null
  #piece = ''

  constructor(
    workbook: Workbook,
    strings: readonly string[],
    dateStyles: ReadonlyArray<DateKind | null>,
    countFirstRowAsHeader: boolean,
    headerOnRow?: number,
    preserveEmptyRows = false
  ) {
    this.#workbook = workbook
    this.#strings = strings
    this.#dateStyles = dateStyles
    this.#countFirstRowAsHeader = countFirstRowAsHeader
    this.#headerOnRow = headerOnRow
    this.#preserveEmptyRows = preserveEmptyRows
  }

  /** Returns the records completed since the last call. */
  take(): RawTabularRecord[] {
    const ready = this.#ready
    this.#ready = []
    return ready
  }

  #malformed(detail: string): Error {
    return new E_SPREADSHEET_MALFORMED(`Row ${this.#rowNumber} ${detail}.`, {
      rowNumber: this.#rowNumber,
    })
  }

  #tooLarge(message: string, rowNumber = this.#rowNumber): Error {
    debug('rejecting row %d: %s', rowNumber, message)
    return new E_SPREADSHEET_TOO_LARGE(message, { rowNumber })
  }

  #openRow(reference: string | undefined): void {
    const previous = this.#rowNumber
    this.#rowNumber = reference === undefined ? previous + 1 : Number(reference)
    if (
      !Number.isSafeInteger(this.#rowNumber) ||
      this.#rowNumber <= previous ||
      this.#rowNumber > MAX_SHEET_ROWS
    ) {
      throw new E_SPREADSHEET_MALFORMED(`The row after row ${previous} has an invalid number.`, {
        rowNumber: previous + 1,
      })
    }
    if (this.#preserveEmptyRows && this.#rowNumber > previous + 1) {
      const start =
        this.#headerOnRow !== undefined ? Math.max(previous + 1, this.#headerOnRow) : previous + 1
      for (let gapRow = start; gapRow < this.#rowNumber; gapRow += 1) {
        this.#emitRecord(gapRow, [])
      }
    }
    this.#cells = []
    this.#cachedValues = new Map()
    this.#sharedText = new Map()
    this.#column = -1
  }

  #openCell(attributes: ReadonlyMap<string, string>): void {
    const reference = attributes.get('r')
    const previous = this.#column
    if (reference === undefined) {
      this.#column = previous + 1
    } else {
      const position = parseCellReference(reference)
      if (!position || position.row !== this.#rowNumber || position.column <= previous) {
        throw this.#malformed('has a cell in the wrong position')
      }
      this.#column = position.column
    }
    this.#type = attributes.get('t') ?? 'n'
    this.#style = Number(attributes.get('s') ?? 0)
    this.#value = null
    this.#formula = null
    this.#sharedIndex = undefined
  }

  #readNumber(raw: string): string {
    const number = Number(raw)
    if (!Number.isFinite(number)) throw this.#malformed('has an invalid number')
    const kind = this.#dateStyles[this.#style]
    const date = kind ? formatDateSerial(number, kind, this.#workbook.date1904) : null
    if (date !== null) return date
    // Identifiers can be longer than a JavaScript number keeps exactly.
    return !Number.isSafeInteger(number) && /^-?\d+$/.test(raw) ? raw : String(number)
  }

  #readValue(raw: string): string {
    switch (this.#type) {
      case 'n':
        return this.#readNumber(raw.trim())
      case 's': {
        const text = /^\s*\d+\s*$/.test(raw) ? this.#strings[Number(raw)] : undefined
        if (text === undefined) throw this.#malformed('refers to a missing shared string')
        return text
      }
      case 'b':
        if (raw.trim() === '1') return 'true'
        if (raw.trim() === '0') return 'false'
        throw this.#malformed('has an invalid boolean')
      case 'str':
        return decodeEscapes(raw)
      // Inline text was decoded one <t> at a time; ISO-8601 dates and errors such as #N/A are text.
      case 'inlineStr':
      case 'd':
      case 'e':
        return raw
      default:
        throw this.#malformed('has a cell of an unknown type')
    }
  }

  /**
   * Remembers a formula that was filled down, which only the first cell of its group holds. The
   * cells below build theirs when it is read: most readers want the stored result, and a small file
   * can ask for a lot of text.
   */
  #shareFormula(index: string): void {
    const position = { column: this.#column, row: this.#rowNumber }
    const shared = this.#sharedFormulas.get(index)
    if (this.#startsGroup || !shared?.text) {
      this.#sharedFormulas.set(index, { text: this.#formula ?? '', position })
    } else if (this.#formula === '') {
      this.#sharedText.set(this.#column, () => {
        const formula = `=${moveFormula(shared, position)}`
        this.#countText(formula.length, position.row)
        return formula
      })
    }
  }

  /** Counts text returned from the sheet, because every cell can repeat one long text. */
  #countText(length: number, rowNumber: number): void {
    const { maxUncompressedBytes } = this.#workbook.limits
    this.#expandedCharacters += length
    if (this.#expandedCharacters > maxUncompressedBytes) {
      throw this.#tooLarge(
        `Cell text exceeds the ${maxUncompressedBytes}-character limit.`,
        rowNumber
      )
    }
  }

  #closeCell(): void {
    // Some writers put an empty <v> in cells that have no value, or a formula with no result yet.
    if (this.#type !== 'str' && this.#type !== 'inlineStr' && this.#value?.trim() === '') {
      this.#value = null
    }
    const value = this.#value === null ? '' : this.#readValue(this.#value)
    if (this.#sharedIndex !== undefined) this.#shareFormula(this.#sharedIndex)
    const cell = this.#formula === null ? value : `=${this.#formula}`
    if (cell === '') return

    const { maxColumns } = this.#workbook.limits
    if (this.#column >= maxColumns) {
      throw this.#tooLarge(`Row ${this.#rowNumber} exceeds the ${maxColumns}-column limit.`)
    }
    this.#countText(cell.length + (this.#formula === null ? 0 : value.length), this.#rowNumber)
    if (cell.includes('\0') || value.includes('\0')) throw this.#malformed('contains a NUL byte')

    while (this.#cells.length < this.#column) this.#cells.push('')
    this.#cells.push(cell)
    if (this.#formula !== null && this.#value !== null) {
      this.#cachedValues.set(this.#column, value)
    }
  }

  #emitRecord(
    rowNumber: number,
    cells: string[],
    cachedValues?: Map<number, string>,
    sharedFormulas?: Map<number, () => string>
  ): void {
    this.#emittedCount += 1
    const dataRows = this.#countFirstRowAsHeader ? this.#emittedCount - 1 : this.#emittedCount
    const { maxRows } = this.#workbook.limits
    if (dataRows > maxRows) {
      throw this.#tooLarge(`Spreadsheet exceeds the ${maxRows}-row limit.`, rowNumber)
    }
    this.#ready.push({
      rowNumber,
      cells,
      ...(cachedValues && cachedValues.size > 0 && { cachedValues }),
      ...(sharedFormulas && sharedFormulas.size > 0 && { sharedFormulas }),
    })
  }

  #closeRow(): void {
    // A formula showing nothing, such as one filled down past the data, does not make a row.
    const isBlank = this.#cells.every(
      (cell, index) => (this.#cachedValues.get(index) ?? cell).trim().length === 0
    )
    if (!this.#preserveEmptyRows && isBlank) return
    if (this.#headerOnRow !== undefined && this.#rowNumber < this.#headerOnRow) return
    this.#emitRecord(this.#rowNumber, this.#cells, this.#cachedValues, this.#sharedText)
  }

  open(name: string, attributes: ReadonlyMap<string, string>, parent: string): void {
    this.#capturing = null
    if (name === 'row' && parent === 'sheetData') {
      this.#openRow(attributes.get('r'))
    } else if (name === 'c' && parent === 'row') {
      this.#openCell(attributes)
    } else if (name === 'f' && parent === 'c') {
      this.#capturing = 'formula'
      this.#formula = ''
      if (attributes.get('t') === 'shared') this.#sharedIndex = attributes.get('si')
      this.#startsGroup = attributes.has('ref')
    } else if (name === 'v' && parent === 'c') {
      this.#capturing = 'value'
      this.#value = ''
    } else if (this.#type === 'inlineStr' && isStringText(name, parent, 'is')) {
      this.#capturing = 'text'
      this.#piece = ''
    }
  }

  text(value: string): void {
    if (this.#capturing === 'value') {
      this.#value = appendText(this.#value ?? '', value, this.#rowNumber)
    } else if (this.#capturing === 'text') {
      this.#piece = appendText(this.#piece, value, this.#rowNumber)
    } else if (this.#capturing === 'formula') {
      this.#formula = appendText(this.#formula ?? '', value, this.#rowNumber)
    }
  }

  close(name: string, parent: string): void {
    if (this.#capturing === 'text') {
      // Separate runs can meet in the middle of what only looks like an escape.
      const text = decodeEscapes(this.#piece)
      this.#value = appendText(this.#value ?? '', text, this.#rowNumber)
    }
    this.#capturing = null
    if (name === 'c' && parent === 'row') this.#closeCell()
    if (name === 'row' && parent === 'sheetData') this.#closeRow()
  }
}

function selectSheet({ sheets }: Workbook, selection: number | string) {
  const sheet =
    typeof selection === 'number'
      ? sheets[selection - 1]
      : sheets.find(({ name }) => name === selection)
  if (!sheet) {
    throw new E_SPREADSHEET_MALFORMED(
      typeof selection === 'number'
        ? `The workbook has no sheet number ${selection}.`
        : `The workbook has no sheet named "${selection}".`
    )
  }
  return sheet
}

/** Streams the rows of one worksheet. */
export async function* readWorksheet(
  source: CsvSourceInput,
  options: TabularReadOptions = {}
): AsyncGenerator<RawTabularRecord> {
  const headerOnRow =
    options.headerOnRow !== undefined ? assertValidHeaderOnRow(options.headerOnRow) : undefined
  const workbook = await openWorkbook(source, options.limits)
  if (headerOnRow !== undefined) {
    assertPreambleWithinLimits(headerOnRow, workbook.limits)
  }
  const sheet = selectSheet(workbook, options.sheet ?? 1)
  const strings = await readSharedStrings(workbook)
  const dateStyles = await readDateStyles(workbook)
  const records = new SheetRecords(
    workbook,
    strings,
    dateStyles,
    options.countFirstRowAsHeader ?? true,
    headerOnRow,
    options.preserveEmptyRows ?? false
  )
  for await (const progress of parseXml(workbook.archive.read(sheet.path), records)) {
    yield* progress.take()
  }
}

/** Lists worksheet names in workbook order. */
export async function readSheetNames(
  source: CsvSourceInput,
  limits?: SpreadsheetLimits
): Promise<string[]> {
  const { sheets } = await openWorkbook(source, limits)
  return sheets.map(({ name }) => name)
}
