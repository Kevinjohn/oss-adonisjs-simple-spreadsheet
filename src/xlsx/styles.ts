import { InvalidArgumentsException } from '@adonisjs/core/exceptions'
import { E_SPREADSHEET_TOO_LARGE } from '../errors.ts'
import type { SpreadsheetCellStyle, SpreadsheetSheetOptions } from '../types.ts'
import { MAX_SHEET_COLUMNS } from './cell_references.ts'

/** Maximum distinct cell format (`<xf>`) entries permitted per workbook. */
export const MAX_CELL_STYLES = 1_024

const MIN_COLUMN_WIDTH = 1
const MAX_COLUMN_WIDTH = 255
const MAX_NUM_FMT_LENGTH = 256
const CUSTOM_NUM_FMT_START = 164
const HEX_COLOR = /^#?([0-9A-Fa-f]{6})$/
const POSITIVE_INTEGER_KEY = /^[1-9]\d*$/
const VALID_ALIGNMENTS = new Set(['left', 'center', 'right'])
// eslint-disable-next-line no-control-regex
const FORBIDDEN_NUM_FMT_CHAR = /[\0-\x1F\x7F\uFFFE\uFFFF]/

const XML_DECLARATION = '<?xml version="1.0" encoding="UTF-8" standalone="yes"?>\n'
const MAIN_NAMESPACE = 'http://schemas.openxmlformats.org/spreadsheetml/2006/main'

function escapeXmlAttribute(value: string): string {
  return value
    .replaceAll('&', '&amp;')
    .replaceAll('<', '&lt;')
    .replaceAll('>', '&gt;')
    .replaceAll('"', '&quot;')
}

function parseHexColor(value: unknown, fieldName: string): string {
  if (typeof value !== 'string') {
    throw new InvalidArgumentsException(
      `Invalid ${fieldName}: expected a 6-digit hex RGB color string.`
    )
  }
  const match = HEX_COLOR.exec(value)
  if (!match) {
    throw new InvalidArgumentsException(
      `Invalid ${fieldName} "${value}": expected a 6-digit hex RGB color (for example "#1E293B").`
    )
  }
  return `FF${match[1].toUpperCase()}`
}

function assertOptionalBoolean(value: unknown, fieldName: string): boolean {
  if (value === undefined) return false
  if (typeof value !== 'boolean') {
    throw new InvalidArgumentsException(`Invalid ${fieldName}: expected a boolean.`)
  }
  return value
}

interface NormalizedStyle {
  bold: boolean
  italic: boolean
  fontColor?: string
  backgroundColor?: string
  wrapText: boolean
  align?: 'left' | 'center' | 'right'
  numFmt?: string
}

/** Validates and normalises a declarative `SpreadsheetCellStyle`. */
export function normalizeCellStyle(style: SpreadsheetCellStyle): NormalizedStyle {
  if (typeof style !== 'object' || style === null || Array.isArray(style)) {
    throw new InvalidArgumentsException('Invalid cell style: expected a style object.')
  }

  const bold = assertOptionalBoolean(style.bold, 'style.bold')
  const italic = assertOptionalBoolean(style.italic, 'style.italic')
  const wrapText = assertOptionalBoolean(style.wrapText, 'style.wrapText')
  const fontColor =
    style.fontColor === undefined ? undefined : parseHexColor(style.fontColor, 'style.fontColor')
  const backgroundColor =
    style.backgroundColor === undefined
      ? undefined
      : parseHexColor(style.backgroundColor, 'style.backgroundColor')

  let align: 'left' | 'center' | 'right' | undefined
  if (style.align !== undefined) {
    if (typeof style.align !== 'string' || !VALID_ALIGNMENTS.has(style.align)) {
      throw new InvalidArgumentsException(
        'Invalid style.align: expected "left", "center", or "right".'
      )
    }
    align = style.align
  }

  let numFmt: string | undefined
  if (style.numFmt !== undefined) {
    if (
      typeof style.numFmt !== 'string' ||
      style.numFmt.length === 0 ||
      style.numFmt.length > MAX_NUM_FMT_LENGTH ||
      FORBIDDEN_NUM_FMT_CHAR.test(style.numFmt)
    ) {
      throw new InvalidArgumentsException(
        `Invalid style.numFmt: expected a non-empty format code up to ${MAX_NUM_FMT_LENGTH} characters without control characters.`
      )
    }
    numFmt = style.numFmt
  }

  return { bold, italic, fontColor, backgroundColor, wrapText, align, numFmt }
}

function assertValidWidth(width: unknown, column: number): number {
  if (
    typeof width !== 'number' ||
    !Number.isFinite(width) ||
    width < MIN_COLUMN_WIDTH ||
    width > MAX_COLUMN_WIDTH
  ) {
    throw new InvalidArgumentsException(
      `Invalid column width for column ${column}: expected a finite number between ${MIN_COLUMN_WIDTH} and ${MAX_COLUMN_WIDTH}.`
    )
  }
  return width
}

/** Validates and sorts 1-based column width entries for `<cols>`. */
export function normalizeColumnWidths(
  columnWidths: NonNullable<SpreadsheetSheetOptions['columnWidths']>
): Array<{ column: number; width: number }> {
  const entries: Array<{ column: number; width: number }> = []
  if (Array.isArray(columnWidths)) {
    for (const [index, width] of columnWidths.entries()) {
      if (width === undefined) continue
      const column = index + 1
      if (column > MAX_SHEET_COLUMNS) {
        throw new InvalidArgumentsException(
          `Invalid column width index ${column}: exceeds Excel's ${MAX_SHEET_COLUMNS}-column limit.`
        )
      }
      entries.push({ column, width: assertValidWidth(width, column) })
    }
    return entries
  }

  if (typeof columnWidths !== 'object' || columnWidths === null) {
    throw new InvalidArgumentsException(
      'Invalid columnWidths: expected an array or a 1-based column-index map.'
    )
  }

  for (const [key, width] of Object.entries(columnWidths)) {
    if (width === undefined) continue
    if (!POSITIVE_INTEGER_KEY.test(key)) {
      throw new InvalidArgumentsException(
        `Invalid columnWidths key "${key}": expected a 1-based integer column index.`
      )
    }
    const column = Number(key)
    if (!Number.isSafeInteger(column) || column > MAX_SHEET_COLUMNS) {
      throw new InvalidArgumentsException(
        `Invalid columnWidths key "${key}": exceeds Excel's ${MAX_SHEET_COLUMNS}-column limit.`
      )
    }
    entries.push({ column, width: assertValidWidth(width, column) })
  }
  entries.sort((a, b) => a.column - b.column)
  return entries
}

/** Bounded deduplicating OOXML stylesheet builder (`xl/styles.xml`). */
export class StyleTable {
  readonly #numFmts: Array<{ id: number; code: string }> = []
  readonly #numFmtIndex = new Map<string, number>()

  readonly #fonts: string[] = ['<font><sz val="11"/><name val="Calibri"/></font>']
  readonly #fontIndex = new Map<string, number>()

  // Excel requires index 0 = none and index 1 = gray125; custom solid fills start at index 2.
  readonly #fills: string[] = [
    '<fill><patternFill patternType="none"/></fill>',
    '<fill><patternFill patternType="gray125"/></fill>',
  ]
  readonly #fillIndex = new Map<string, number>()

  readonly #xfs: string[] = ['<xf numFmtId="0" fontId="0" fillId="0" borderId="0" xfId="0"/>']
  readonly #xfIndex = new Map<string, number>()

  /** True once at least one non-default cell style or date format has been registered. */
  get hasStyles(): boolean {
    return this.#xfs.length > 1
  }

  #registerNumFmt(code: string): number {
    const existing = this.#numFmtIndex.get(code)
    if (existing !== undefined) return existing
    const id = CUSTOM_NUM_FMT_START + this.#numFmts.length
    this.#numFmts.push({ id, code })
    this.#numFmtIndex.set(code, id)
    return id
  }

  #registerFont(bold: boolean, italic: boolean, fontColor?: string): number {
    if (!bold && !italic && !fontColor) return 0
    const key = `${bold ? '1' : '0'}|${italic ? '1' : '0'}|${fontColor ?? ''}`
    const existing = this.#fontIndex.get(key)
    if (existing !== undefined) return existing
    const xml = `<font>${bold ? '<b/>' : ''}${italic ? '<i/>' : ''}<sz val="11"/>${
      fontColor ? `<color rgb="${fontColor}"/>` : ''
    }<name val="Calibri"/></font>`
    const id = this.#fonts.length
    this.#fonts.push(xml)
    this.#fontIndex.set(key, id)
    return id
  }

  #registerFill(backgroundColor?: string): number {
    if (!backgroundColor) return 0
    const existing = this.#fillIndex.get(backgroundColor)
    if (existing !== undefined) return existing
    const xml = `<fill><patternFill patternType="solid"><fgColor rgb="${backgroundColor}"/><bgColor indexed="64"/></patternFill></fill>`
    const id = this.#fills.length
    this.#fills.push(xml)
    this.#fillIndex.set(backgroundColor, id)
    return id
  }

  #prepare(
    style?: SpreadsheetCellStyle,
    defaultDateNumFmt?: string
  ): {
    key: string
    effectiveNumFmt?: string
    normalized: NormalizedStyle
  } | null {
    const normalized: NormalizedStyle = style
      ? normalizeCellStyle(style)
      : { bold: false, italic: false, wrapText: false }
    const effectiveNumFmt = normalized.numFmt ?? defaultDateNumFmt
    if (
      !effectiveNumFmt &&
      !normalized.bold &&
      !normalized.italic &&
      !normalized.fontColor &&
      !normalized.backgroundColor &&
      !normalized.wrapText &&
      !normalized.align
    ) {
      return null
    }

    const key = [
      effectiveNumFmt ?? '',
      normalized.bold ? '1' : '0',
      normalized.italic ? '1' : '0',
      normalized.fontColor ?? '',
      normalized.backgroundColor ?? '',
      normalized.align ?? '',
      normalized.wrapText ? '1' : '0',
    ].join('|')
    return { key, effectiveNumFmt, normalized }
  }

  /**
   * Verifies that registering every style in `specs` stays within `MAX_CELL_STYLES` without
   * mutating the stylesheet. Used to keep multi-cell row writes atomic on error.
   */
  assertCanRegister(
    specs: ReadonlyArray<{ style?: SpreadsheetCellStyle; defaultDateNumFmt?: string }>
  ): void {
    const pendingKeys = new Set<string>()
    for (const spec of specs) {
      const prepared = this.#prepare(spec.style, spec.defaultDateNumFmt)
      if (!prepared || this.#xfIndex.has(prepared.key)) continue
      pendingKeys.add(prepared.key)
      if (this.#xfs.length + pendingKeys.size > MAX_CELL_STYLES) {
        throw new E_SPREADSHEET_TOO_LARGE(`Workbook exceeds the ${MAX_CELL_STYLES}-style limit.`)
      }
    }
  }

  /**
   * Resolves a deduplicated `<cellXfs>` index for `style` (optionally composed with a date number
   * format). Returns `0` for the default unstyled format.
   */
  register(style?: SpreadsheetCellStyle, defaultDateNumFmt?: string): number {
    const prepared = this.#prepare(style, defaultDateNumFmt)
    if (!prepared) return 0

    const { key, effectiveNumFmt, normalized } = prepared
    const existing = this.#xfIndex.get(key)
    if (existing !== undefined) return existing

    if (this.#xfs.length >= MAX_CELL_STYLES) {
      throw new E_SPREADSHEET_TOO_LARGE(`Workbook exceeds the ${MAX_CELL_STYLES}-style limit.`)
    }

    const hasAlignment = normalized.align !== undefined || normalized.wrapText
    const numFmtId = effectiveNumFmt ? this.#registerNumFmt(effectiveNumFmt) : 0
    const fontId = this.#registerFont(normalized.bold, normalized.italic, normalized.fontColor)
    const fillId = this.#registerFill(normalized.backgroundColor)

    const attrs = [
      `numFmtId="${numFmtId}"`,
      `fontId="${fontId}"`,
      `fillId="${fillId}"`,
      'borderId="0"',
      'xfId="0"',
      ...(numFmtId !== 0 ? ['applyNumberFormat="1"'] : []),
      ...(fontId !== 0 ? ['applyFont="1"'] : []),
      ...(fillId !== 0 ? ['applyFill="1"'] : []),
      ...(hasAlignment ? ['applyAlignment="1"'] : []),
    ].join(' ')

    const xfXml = hasAlignment
      ? `<xf ${attrs}><alignment${normalized.align ? ` horizontal="${normalized.align}"` : ''}${
          normalized.wrapText ? ' wrapText="1"' : ''
        }/></xf>`
      : `<xf ${attrs}/>`

    const id = this.#xfs.length
    this.#xfs.push(xfXml)
    this.#xfIndex.set(key, id)
    return id
  }

  /** Serialises the complete OOXML `xl/styles.xml` document. */
  toXml(): string {
    const numFmtsXml =
      this.#numFmts.length > 0
        ? `<numFmts count="${this.#numFmts.length}">${this.#numFmts
            .map(
              ({ id, code }) =>
                `<numFmt numFmtId="${id}" formatCode="${escapeXmlAttribute(code)}"/>`
            )
            .join('')}</numFmts>`
        : ''
    return (
      `${XML_DECLARATION}<styleSheet xmlns="${MAIN_NAMESPACE}">` +
      numFmtsXml +
      `<fonts count="${this.#fonts.length}">${this.#fonts.join('')}</fonts>` +
      `<fills count="${this.#fills.length}">${this.#fills.join('')}</fills>` +
      '<borders count="1"><border><left/><right/><top/><bottom/><diagonal/></border></borders>' +
      '<cellStyleXfs count="1"><xf numFmtId="0" fontId="0" fillId="0" borderId="0"/></cellStyleXfs>' +
      `<cellXfs count="${this.#xfs.length}">${this.#xfs.join('')}</cellXfs>` +
      '<cellStyles count="1"><cellStyle name="Normal" xfId="0" builtinId="0"/></cellStyles>' +
      '</styleSheet>'
    )
  }
}
