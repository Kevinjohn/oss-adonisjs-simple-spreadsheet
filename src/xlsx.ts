/**
 * Optional `.xlsx` support, available from `@kevinjohn/adonisjs-simple-spreadsheet/xlsx`.
 *
 * @module simple-spreadsheet/xlsx
 */
import type {
  CsvSourceInput,
  CsvWriterOptions,
  SpreadsheetLimits,
  TabularFormatDriver,
  TabularReadOptions,
} from './types.ts'
import { readSheetNames, readWorksheet } from './xlsx/workbook_reader.ts'
import { XlsxEncoder } from './xlsx/workbook_writer.ts'

class XlsxDriver implements TabularFormatDriver {
  readonly extension = '.xlsx'
  readonly contentType = 'application/vnd.openxmlformats-officedocument.spreadsheetml.sheet'

  read(source: CsvSourceInput, options?: TabularReadOptions) {
    return readWorksheet(source, options)
  }

  getSheetNames(source: CsvSourceInput, limits?: SpreadsheetLimits) {
    return readSheetNames(source, limits)
  }

  createEncoder(options: Required<Omit<CsvWriterOptions, 'driver'>>) {
    return new XlsxEncoder(options)
  }
}

/**
 * Creates the `.xlsx` format driver for `SimpleSpreadsheetReader`, `SimpleSpreadsheetWriter` and
 * `defineImporter`. Files are recognised by their content, never by their extension.
 *
 * @example
 * ```ts
 * import { SimpleSpreadsheetReader } from '@kevinjohn/adonisjs-simple-spreadsheet'
 * import { xlsxDriver } from '@kevinjohn/adonisjs-simple-spreadsheet/xlsx'
 *
 * const reader = SimpleSpreadsheetReader.fromFile('/path/to/clients.xlsx', { driver: xlsxDriver() })
 * for await (const row of reader.rows()) {
 *   console.log(row.rowNumber, row.data)
 * }
 * ```
 */
export function xlsxDriver(): TabularFormatDriver {
  return new XlsxDriver()
}
