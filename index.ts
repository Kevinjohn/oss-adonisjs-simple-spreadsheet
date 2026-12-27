/**
 * Public exports available from `@kevinjohn/adonisjs-simple-spreadsheet`.
 *
 * @module simple-spreadsheet
 */
export { SimpleSpreadsheetReader, normalizeHeader } from './src/reader.ts'
export { SimpleSpreadsheetWriter } from './src/csv_writer.ts'
export { formatCsvCell, formatCsvRow } from './src/csv_driver.ts'
export {
  DEFAULT_MAX_BYTES,
  DEFAULT_MAX_COLUMNS,
  DEFAULT_MAX_ROWS,
  parseCsvText,
} from './src/csv_parser.ts'
export {
  applyFormulaHandling,
  escapeFormulaCell,
  hasFormulaPrefix,
} from './src/formula_protection.ts'
export {
  CsvImporter,
  buildCsvTemplate,
  buildXlsxTemplate,
  defineImporter,
  mapHeaders,
} from './src/importer.ts'
export {
  E_SPREADSHEET_FORMULA,
  E_SPREADSHEET_HEADERS,
  E_SPREADSHEET_MALFORMED,
  E_SPREADSHEET_ROW_VALIDATION,
  E_SPREADSHEET_TOO_LARGE,
  E_SPREADSHEET_VALIDATION,
  E_SPREADSHEET_WRITER_STATE,
  SpreadsheetFormulaException,
  SpreadsheetHeaderException,
  SpreadsheetImportValidationException,
  SpreadsheetMalformedException,
  SpreadsheetRowValidationException,
  SpreadsheetTooLargeException,
  SpreadsheetWriterStateException,
} from './src/errors.ts'
export * as errors from './src/errors.ts'
export type {
  ClassifyDecision,
  ColumnDefinition,
  CsvCellInput,
  CsvParserOptions,
  CsvReaderOptions,
  CsvRowRecord,
  CsvSourceInput,
  CsvStreamOptions,
  CsvTemplateFile,
  CsvWriterOptions,
  FormulaHandling,
  HttpResponseLike,
  ImporterApplyResult,
  ImporterBaseOptions,
  ImporterDefinition,
  ImporterFormat,
  ImporterPreview,
  ImporterPreviewRow,
  ImporterRowOutcome,
  MappedHeaders,
  MultipartFileLike,
  RawCsvRecord,
  RawTabularRecord,
  SpreadsheetCellStyle,
  SpreadsheetLimits,
  SpreadsheetRowWriteOptions,
  SpreadsheetSheetOptions,
  TabularEncoder,
  TabularEncoderOptions,
  TabularFormatDriver,
  TabularReadOptions,
  TabularRowContext,
  VineValidatorLike,
  XlsxTemplateFile,
} from './src/types.ts'
