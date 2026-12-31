import { InvalidArgumentsException } from '@adonisjs/core/exceptions'
import { registerEncoderPreflight } from '../encoder_preflight.ts'
import { E_SPREADSHEET_TOO_LARGE } from '../errors.ts'
import { applyFormulaHandling } from '../formula_protection.ts'
import type {
  CsvCellInput,
  FormulaHandling,
  SpreadsheetCellStyle,
  SpreadsheetSheetOptions,
  TabularEncoder,
  TabularEncoderOptions,
  TabularRowContext,
} from '../types.ts'
import { MAX_SHEET_COLUMNS, MAX_SHEET_ROWS, columnName } from './cell_references.ts'
import { toExcelDateSerial } from './dates.ts'
import { StyleTable, normalizeCellStyle, normalizeColumnWidths } from './styles.ts'
import { MAX_CELL_LENGTH } from './workbook_reader.ts'
import { ZipWriter } from './zip_writer.ts'

const MAX_SHEET_NAME_LENGTH = 31
type PreparedCell =
  | { kind: 'date'; reference: string; serial: number; dateFmt: string }
  | { kind: 'empty'; reference: string }
  | { kind: 'number'; reference: string; value: number }
  | { kind: 'boolean'; reference: string; value: boolean }
  | { kind: 'text'; reference: string; text: string }
/** Rows are compressed together once this much XML is waiting. */
const FLUSH_LENGTH = 64 * 1024

const XML_DECLARATION = '<?xml version="1.0" encoding="UTF-8" standalone="yes"?>\n'
const MAIN_NAMESPACE = 'http://schemas.openxmlformats.org/spreadsheetml/2006/main'
const RELATIONSHIP_NAMESPACE = 'http://schemas.openxmlformats.org/officeDocument/2006/relationships'
const PACKAGE_NAMESPACE = 'http://schemas.openxmlformats.org/package/2006'
const CONTENT_TYPE = 'application/vnd.openxmlformats-officedocument.spreadsheetml'

function escapeXml(value: string): string {
  return value
    .replaceAll('&', '&amp;')
    .replaceAll('<', '&lt;')
    .replaceAll('>', '&gt;')
    .replaceAll('"', '&quot;')
}

/** Escapes cell text, using Excel's `_xHHHH_` form for characters XML cannot hold. */
function escapeCellText(value: string): string {
  const encoded = value
    .toWellFormed()
    // Also before a character that is itself about to become an escape starting with "_".
    // eslint-disable-next-line no-control-regex
    .replace(/_(?=x[0-9a-fA-F]{4}[_\0-\x08\x0B\x0C\x0E-\x1F\uFFFE\uFFFF])/g, '_x005F_')
    .replace(
      // eslint-disable-next-line no-control-regex
      /[\0-\x08\x0B\x0C\x0E-\x1F\uFFFE\uFFFF]/g,
      (character) => `_x${character.charCodeAt(0).toString(16).toUpperCase().padStart(4, '0')}_`
    )
  // XML would read a plain carriage return as a line feed.
  return escapeXml(encoded).replaceAll('\r', '&#13;')
}

/** Applies Excel's sheet name rules: 31 characters, none of `[]:*?/\`, no outer apostrophes. */
export function sanitizeSheetName(raw: string): string {
  const name = raw
    .toWellFormed()
    // eslint-disable-next-line no-control-regex
    .replace(/[[\]:*?/\\\0-\x1F\uFFFE\uFFFF]/g, '_')
    .slice(0, MAX_SHEET_NAME_LENGTH)
    // Drop half a character left by the cut.
    .replace(/[\uD800-\uDBFF]$/, '')
    .replace(/^['\s]+|['\s]+$/g, '')
  if (name.length === 0) {
    throw new InvalidArgumentsException('Invalid sheet name: expected at least one character.')
  }
  // Excel reserves this name for tracked changes.
  return name.toLowerCase() === 'history' ? `${name}_` : name
}

/** Streams one `.xlsx` file. Text is written inline, so no string table is held in memory. */
export class XlsxEncoder implements TabularEncoder {
  readonly supportsStyling = true
  readonly #zip = new ZipWriter()
  readonly #styles = new StyleTable()
  readonly #formulaHandling: FormulaHandling
  readonly #sheetNames: string[] = []
  #rowCount = 0
  #xml = ''
  /** Finished bytes waiting to be returned. */
  #output: Buffer[] = []

  constructor(
    options: Pick<
      TabularEncoderOptions,
      'sheetName' | 'formulaHandling' | 'columnWidths' | 'freezeHeaderRow' | 'headerStyle'
    >
  ) {
    this.#formulaHandling = options.formulaHandling
    const firstSheetName = sanitizeSheetName(options.sheetName)
    const openingXml = this.#buildWorksheetHeader({
      columnWidths: options.columnWidths,
      freezeHeaderRow: options.freezeHeaderRow,
      headerStyle: options.headerStyle,
    })
    // First, so tools that identify a file by its first entry recognise an Office document.
    this.#output.push(
      this.#zip.addEntry(
        '_rels/.rels',
        `${XML_DECLARATION}<Relationships xmlns="${PACKAGE_NAMESPACE}/relationships"><Relationship Id="rId1" Type="${RELATIONSHIP_NAMESPACE}/officeDocument" Target="xl/workbook.xml"/></Relationships>`
      )
    )
    this.#startSheet(firstSheetName, openingXml)
    registerEncoderPreflight(this, (rows) => this.#preflightRows(rows))
  }

  validateStyle(style: SpreadsheetCellStyle): void {
    normalizeCellStyle(style)
  }

  #preflightRows(
    rows: ReadonlyArray<{ cells: readonly CsvCellInput[]; context: TabularRowContext }>
  ): void {
    const neededStyles: Array<{ style?: SpreadsheetCellStyle; defaultDateNumFmt?: string }> = []
    for (const [index, { cells, context }] of rows.entries()) {
      neededStyles.push(
        ...this.#prepareRow(cells, context, this.#rowCount + index + 1).neededStyles
      )
    }
    this.#styles.assertCanRegister(neededStyles)
  }

  #prepareRow(
    cells: readonly CsvCellInput[],
    context: TabularRowContext,
    row: number
  ): {
    prepared: PreparedCell[]
    hasNonDate: boolean
    neededStyles: Array<{ style?: SpreadsheetCellStyle; defaultDateNumFmt?: string }>
  } {
    if (row > MAX_SHEET_ROWS || cells.length > MAX_SHEET_COLUMNS) {
      throw new E_SPREADSHEET_TOO_LARGE(
        `Row ${row} exceeds Excel's limit of ${MAX_SHEET_ROWS} rows and ${MAX_SHEET_COLUMNS} columns.`,
        { rowNumber: context.rowNumber }
      )
    }
    if (context.style !== undefined) normalizeCellStyle(context.style)
    const prepared = cells.map((cell, index) => this.#prepareCell(cell, index, row, context))
    const hasNonDate = prepared.some((cell) => cell.kind !== 'date')
    const neededStyles: Array<{ style?: SpreadsheetCellStyle; defaultDateNumFmt?: string }> = []
    if (context.style !== undefined && hasNonDate) neededStyles.push({ style: context.style })
    for (const cell of prepared) {
      if (cell.kind === 'date') {
        neededStyles.push({ style: context.style, defaultDateNumFmt: cell.dateFmt })
      }
    }
    return { prepared, hasNonDate, neededStyles }
  }

  #buildWorksheetHeader(options?: SpreadsheetSheetOptions): string {
    if (options?.freezeHeaderRow !== undefined && typeof options.freezeHeaderRow !== 'boolean') {
      throw new InvalidArgumentsException('Invalid freezeHeaderRow: expected a boolean.')
    }
    if (options?.headerStyle !== undefined) {
      normalizeCellStyle(options.headerStyle)
    }
    const widths =
      options?.columnWidths === undefined ? [] : normalizeColumnWidths(options.columnWidths)

    // ECMA-376 worksheet element order: <sheetViews> -> <cols> -> <sheetData>.
    const sheetViewsXml = options?.freezeHeaderRow
      ? '<sheetViews><sheetView workbookViewId="0"><pane ySplit="1" topLeftCell="A2" activePane="bottomLeft" state="frozen"/></sheetView></sheetViews>'
      : ''
    const colsXml =
      widths.length > 0
        ? `<cols>${widths
            .map(
              ({ column, width }) =>
                `<col min="${column}" max="${column}" width="${width}" customWidth="1"/>`
            )
            .join('')}</cols>`
        : ''
    return `${XML_DECLARATION}<worksheet xmlns="${MAIN_NAMESPACE}">${sheetViewsXml}${colsXml}<sheetData>`
  }

  #take(): Buffer {
    const bytes = Buffer.concat(this.#output)
    this.#output = []
    return bytes
  }

  #startSheet(name: string, openingXml: string): void {
    this.#sheetNames.push(name)
    this.#rowCount = 0
    this.#output.push(this.#zip.startEntry(`xl/worksheets/sheet${this.#sheetNames.length}.xml`))
    this.#xml = openingXml
  }

  #endSheet(): void {
    this.#output.push(this.#zip.endEntry(`${this.#xml}</sheetData></worksheet>`))
  }

  #prepareCell(
    value: CsvCellInput,
    index: number,
    row: number,
    context: TabularRowContext
  ): PreparedCell {
    const reference = `${columnName(index)}${row}`
    if (value instanceof Date) {
      const { serial, hasTime } = toExcelDateSerial(value)
      return {
        kind: 'date',
        reference,
        serial,
        dateFmt: hasTime ? 'yyyy-mm-dd hh:mm:ss' : 'yyyy-mm-dd',
      }
    }
    if (value === null || value === undefined || value === '') {
      return { kind: 'empty', reference }
    }
    if (typeof value === 'number' && Number.isFinite(value)) {
      return { kind: 'number', reference, value }
    }
    if (typeof value === 'boolean') {
      return { kind: 'boolean', reference, value }
    }

    const text = applyFormulaHandling(String(value), this.#formulaHandling, {
      rowNumber: context.rowNumber,
      column: context.columns?.[index] ?? String(index),
    })
    if (text.includes('\0')) {
      throw new InvalidArgumentsException(`Cell ${reference} contains a NUL byte.`)
    }
    if (text.length > MAX_CELL_LENGTH) {
      throw new E_SPREADSHEET_TOO_LARGE(
        `Cell ${reference} exceeds Excel's ${MAX_CELL_LENGTH}-character limit.`,
        { rowNumber: context.rowNumber }
      )
    }
    return { kind: 'text', reference, text }
  }

  writeRow(cells: readonly CsvCellInput[], context: TabularRowContext): Buffer {
    const row = this.#rowCount + 1
    // Phase 1: validate every cell and preflight style capacity before mutating the stylesheet or XML.
    const { prepared, hasNonDate, neededStyles } = this.#prepareRow(cells, context, row)
    this.#styles.assertCanRegister(neededStyles)

    // Phase 2: register verified styles and serialise XML.
    const baseStyleIndex =
      context.style !== undefined && hasNonDate ? this.#styles.register(context.style) : 0
    const baseStyleAttr = baseStyleIndex > 0 ? ` s="${baseStyleIndex}"` : ''
    const encoded = prepared.map((cell) => {
      if (cell.kind === 'date') {
        const styleIndex = this.#styles.register(context.style, cell.dateFmt)
        return `<c r="${cell.reference}" s="${styleIndex}"><v>${cell.serial}</v></c>`
      }
      if (cell.kind === 'empty') {
        return baseStyleIndex > 0 ? `<c r="${cell.reference}"${baseStyleAttr}/>` : ''
      }
      if (cell.kind === 'number') {
        return `<c r="${cell.reference}"${baseStyleAttr}><v>${cell.value}</v></c>`
      }
      if (cell.kind === 'boolean') {
        return `<c r="${cell.reference}" t="b"${baseStyleAttr}><v>${Number(cell.value)}</v></c>`
      }
      return `<c r="${cell.reference}" t="inlineStr"${baseStyleAttr}><is><t xml:space="preserve">${escapeCellText(cell.text)}</t></is></c>`
    })
    this.#rowCount = row
    this.#xml += `<row r="${row}">${encoded.join('')}</row>`
    if (this.#xml.length >= FLUSH_LENGTH) {
      this.#output.push(this.#zip.write(this.#xml))
      this.#xml = ''
    }
    return this.#take()
  }

  addSheet(rawName: string, options?: SpreadsheetSheetOptions): Buffer {
    const name = sanitizeSheetName(rawName)
    if (this.#sheetNames.some((other) => other.toLowerCase() === name.toLowerCase())) {
      throw new InvalidArgumentsException(`Invalid sheet name: "${name}" is already used.`)
    }
    const openingXml = this.#buildWorksheetHeader(options)
    this.#endSheet()
    this.#startSheet(name, openingXml)
    return this.#take()
  }

  renameCurrentSheet(rawName: string): void {
    const name = sanitizeSheetName(rawName)
    const currentIndex = this.#sheetNames.length - 1
    if (
      this.#sheetNames.some(
        (other, index) => index !== currentIndex && other.toLowerCase() === name.toLowerCase()
      )
    ) {
      throw new InvalidArgumentsException(`Invalid sheet name: "${name}" is already used.`)
    }
    this.#sheetNames[currentIndex] = name
  }

  finish(): Buffer {
    this.#endSheet()
    const sheets = this.#sheetNames.map((name, index) => ({ name: escapeXml(name), id: index + 1 }))
    const workbook = sheets.map(
      ({ name, id }) => `<sheet name="${name}" sheetId="${id}" r:id="rId${id}"/>`
    )
    const relationships = sheets.map(
      ({ id }) =>
        `<Relationship Id="rId${id}" Type="${RELATIONSHIP_NAMESPACE}/worksheet" Target="worksheets/sheet${id}.xml"/>`
    )
    const overrides = sheets.map(
      ({ id }) =>
        `<Override PartName="/xl/worksheets/sheet${id}.xml" ContentType="${CONTENT_TYPE}.worksheet+xml"/>`
    )
    if (this.#styles.hasStyles) {
      this.#output.push(this.#zip.addEntry('xl/styles.xml', this.#styles.toXml()))
      relationships.push(
        `<Relationship Id="rId${sheets.length + 1}" Type="${RELATIONSHIP_NAMESPACE}/styles" Target="styles.xml"/>`
      )
      overrides.push(
        `<Override PartName="/xl/styles.xml" ContentType="${CONTENT_TYPE}.styles+xml"/>`
      )
    }
    this.#output.push(
      this.#zip.addEntry(
        'xl/workbook.xml',
        `${XML_DECLARATION}<workbook xmlns="${MAIN_NAMESPACE}" xmlns:r="${RELATIONSHIP_NAMESPACE}"><sheets>${workbook.join('')}</sheets></workbook>`
      ),
      this.#zip.addEntry(
        'xl/_rels/workbook.xml.rels',
        `${XML_DECLARATION}<Relationships xmlns="${PACKAGE_NAMESPACE}/relationships">${relationships.join('')}</Relationships>`
      ),
      this.#zip.addEntry(
        '[Content_Types].xml',
        `${XML_DECLARATION}<Types xmlns="${PACKAGE_NAMESPACE}/content-types"><Default Extension="rels" ContentType="application/vnd.openxmlformats-package.relationships+xml"/><Default Extension="xml" ContentType="application/xml"/><Override PartName="/xl/workbook.xml" ContentType="${CONTENT_TYPE}.sheet.main+xml"/>${overrides.join('')}</Types>`
      ),
      this.#zip.finish()
    )
    return this.#take()
  }
}
