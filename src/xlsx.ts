/**
 * Optional `.xlsx` support, available from `@kevinjohn/adonisjs-simple-spreadsheet/xlsx`.
 *
 * @module simple-spreadsheet/xlsx
 */
import type { TabularFormatDriver } from './types.ts'
import { readSheetNames, readWorksheet } from './xlsx/workbook_reader.ts'
import { XlsxEncoder } from './xlsx/workbook_writer.ts'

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
  return {
    extension: '.xlsx',
    contentType: 'application/vnd.openxmlformats-officedocument.spreadsheetml.sheet',
    read: readWorksheet,
    getSheetNames: readSheetNames,
    createEncoder: (options) => new XlsxEncoder(options),
  }
}
