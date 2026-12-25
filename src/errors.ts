import { Exception } from '@adonisjs/core/exceptions'
import type { ImporterPreview } from './types.ts'

/**
 * Raised when a spreadsheet exceeds configured byte, row or column bounds.
 *
 * @example
 * ```ts
 * import { errors } from '@kevinjohn/adonisjs-simple-spreadsheet'
 *
 * if (error instanceof errors.E_SPREADSHEET_TOO_LARGE) {
 *   // respond with 413 Payload Too Large
 * }
 * ```
 */
export class SpreadsheetTooLargeException extends Exception {
  static code = 'E_SPREADSHEET_TOO_LARGE'
  static status = 413
  static message = 'Spreadsheet exceeds configured size limits.'

  readonly rowNumber?: number

  constructor(message?: string, options?: { cause?: unknown; rowNumber?: number }) {
    super(message, { cause: options?.cause })
    this.rowNumber = options?.rowNumber
  }
}

/**
 * Raised when CSV syntax is malformed (for example unclosed or misplaced quotes, invalid UTF-8
 * or ragged rows with unexpected extra cells).
 *
 * @example
 * ```ts
 * import { errors } from '@kevinjohn/adonisjs-simple-spreadsheet'
 *
 * if (error instanceof errors.E_SPREADSHEET_MALFORMED) {
 *   // respond with 400 Bad Request
 * }
 * ```
 */
export class SpreadsheetMalformedException extends Exception {
  static code = 'E_SPREADSHEET_MALFORMED'
  static status = 400
  static message = 'Spreadsheet syntax is malformed.'

  readonly rowNumber?: number

  constructor(message?: string, options?: { cause?: unknown; rowNumber?: number }) {
    super(message, { cause: options?.cause })
    this.rowNumber = options?.rowNumber
  }
}

/**
 * Raised when a header row is missing, contains duplicate columns, fails to match any declared
 * column, or omits a required column.
 *
 * @example
 * ```ts
 * import { errors } from '@kevinjohn/adonisjs-simple-spreadsheet'
 *
 * if (error instanceof errors.E_SPREADSHEET_HEADERS) {
 *   // show header mismatch message to the uploader
 * }
 * ```
 */
export class SpreadsheetHeaderException extends Exception {
  static code = 'E_SPREADSHEET_HEADERS'
  static status = 400
  static message = 'Spreadsheet header row is invalid.'

  constructor(message?: string, options?: { cause?: unknown }) {
    super(message, { cause: options?.cause })
  }
}

/**
 * Raised when a cell begins with a disallowed spreadsheet formula trigger under `'reject'` mode.
 *
 * @example
 * ```ts
 * import { errors } from '@kevinjohn/adonisjs-simple-spreadsheet'
 *
 * if (error instanceof errors.E_SPREADSHEET_FORMULA) {
 *   console.log(error.rowNumber, error.column)
 * }
 * ```
 */
export class SpreadsheetFormulaException extends Exception {
  static code = 'E_SPREADSHEET_FORMULA'
  static status = 400
  static message = 'Cell begins with a disallowed spreadsheet formula prefix.'

  readonly rowNumber: number
  readonly column: string

  constructor(message: string, options: { cause?: unknown; rowNumber: number; column: string }) {
    super(message, { cause: options.cause })
    this.rowNumber = options.rowNumber
    this.column = options.column
  }
}

/**
 * Raised inside a custom `validateRow` callback to report a user-facing row validation error
 * without aborting the dry-run preview.
 *
 * @example
 * ```ts
 * import { errors } from '@kevinjohn/adonisjs-simple-spreadsheet'
 *
 * throw new errors.E_SPREADSHEET_ROW_VALIDATION('Email address is required.')
 * ```
 */
export class SpreadsheetRowValidationException extends Exception {
  static code = 'E_SPREADSHEET_ROW_VALIDATION'
  static status = 400
  static message = 'Row validation failed.'

  constructor(message?: string, options?: { cause?: unknown }) {
    super(message, { cause: options?.cause })
  }
}

/**
 * Raised when `importer.apply()` is called on a file that still has row-level errors.
 * Carries the full dry-run `preview` so callers can render row-by-row feedback.
 *
 * @example
 * ```ts
 * import { errors } from '@kevinjohn/adonisjs-simple-spreadsheet'
 *
 * if (error instanceof errors.E_SPREADSHEET_VALIDATION) {
 *   return response.badRequest({ errorCount: error.errorCount, preview: error.preview })
 * }
 * ```
 */
export class SpreadsheetImportValidationException extends Exception {
  static code = 'E_SPREADSHEET_VALIDATION'
  static status = 400
  static message = 'Fix the validation errors in this spreadsheet before importing.'

  readonly errorCount: number
  readonly preview?: ImporterPreview

  constructor(
    errorCount: number,
    options?: { message?: string; preview?: ImporterPreview; cause?: unknown }
  ) {
    super(options?.message, { cause: options?.cause })
    this.errorCount = errorCount
    this.preview = options?.preview
  }
}

/**
 * Raised when a writer method is invoked in an invalid lifecycle state (for example calling
 * `addHeader()` after writing rows, writing concurrently, or writing after `close()`).
 *
 * @example
 * ```ts
 * import { errors } from '@kevinjohn/adonisjs-simple-spreadsheet'
 *
 * if (error instanceof errors.E_SPREADSHEET_WRITER_STATE) {
 *   // inspect writer lifecycle misuse
 * }
 * ```
 */
export class SpreadsheetWriterStateException extends Exception {
  static code = 'E_SPREADSHEET_WRITER_STATE'
  static status = 500
  static message = 'Spreadsheet writer is not in a valid state for this operation.'

  constructor(message?: string, options?: { cause?: unknown }) {
    super(message, { cause: options?.cause })
  }
}

/** Alias of `SpreadsheetTooLargeException` matching AdonisJS exception code naming. */
export const E_SPREADSHEET_TOO_LARGE = SpreadsheetTooLargeException
/** Alias of `SpreadsheetMalformedException` matching AdonisJS exception code naming. */
export const E_SPREADSHEET_MALFORMED = SpreadsheetMalformedException
/** Alias of `SpreadsheetHeaderException` matching AdonisJS exception code naming. */
export const E_SPREADSHEET_HEADERS = SpreadsheetHeaderException
/** Alias of `SpreadsheetFormulaException` matching AdonisJS exception code naming. */
export const E_SPREADSHEET_FORMULA = SpreadsheetFormulaException
/** Alias of `SpreadsheetRowValidationException` matching AdonisJS exception code naming. */
export const E_SPREADSHEET_ROW_VALIDATION = SpreadsheetRowValidationException
/** Alias of `SpreadsheetImportValidationException` matching AdonisJS exception code naming. */
export const E_SPREADSHEET_VALIDATION = SpreadsheetImportValidationException
/** Alias of `SpreadsheetWriterStateException` matching AdonisJS exception code naming. */
export const E_SPREADSHEET_WRITER_STATE = SpreadsheetWriterStateException
