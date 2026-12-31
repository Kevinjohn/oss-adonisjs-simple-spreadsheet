import { InvalidArgumentsException } from '@adonisjs/core/exceptions'
import { registerEncoderPreflight } from './encoder_preflight.ts'
import { assertValidDelimiter, parseCsvChunks } from './csv_parser.ts'
import { applyFormulaHandling, assertValidFormulaHandling } from './formula_protection.ts'
import { normalizeCsvSource, openCsvSourceChunks } from './source.ts'
import type {
  CsvCellInput,
  CsvWriterOptions,
  TabularFormatDriver,
  TabularRowContext,
} from './types.ts'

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

  let raw: string
  if (value === null || value === undefined) {
    raw = ''
  } else if (value instanceof Date) {
    if (Number.isNaN(value.getTime())) {
      throw new InvalidArgumentsException('Invalid Date cell value: expected a valid Date.')
    }
    raw = value.toISOString()
  } else {
    raw = String(value)
  }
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

/** Built-in CSV format, used when no `driver` is configured. */
export const csvDriver: TabularFormatDriver = {
  extension: '.csv',
  contentType: 'text/csv; charset=utf-8',
  read(source, options) {
    return parseCsvChunks(openCsvSourceChunks(normalizeCsvSource(source)), options)
  },
  createEncoder({ delimiter, bom, lineEnding, formulaHandling }) {
    let prefix = bom ? '\uFEFF' : ''
    const encoder = {
      writeRow(cells: readonly CsvCellInput[], context: TabularRowContext) {
        const row = formatCsvRow(cells, { delimiter, formulaHandling, ...context })
        const line = `${prefix}${row}${lineEnding}`
        prefix = ''
        return line
      },
    }
    registerEncoderPreflight(encoder, (rows) => {
      for (const { cells, context } of rows) {
        formatCsvRow(cells, { delimiter, formulaHandling, ...context })
      }
    })
    return encoder
  },
}
