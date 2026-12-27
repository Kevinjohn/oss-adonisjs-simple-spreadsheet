import { InvalidArgumentsException } from '@adonisjs/core/exceptions'
import { E_SPREADSHEET_FORMULA } from './errors.ts'
import type { FormulaHandling, RawTabularRecord } from './types.ts'

// OWASP CSV Injection triggers:
// - raw leading tab, carriage return, line feed, or other control characters
// - ASCII (=, +, -, @) or full-width (＝, ＋, －, ＠) triggers even after whitespace or format/control chars
const FORMULA_TRIGGER = /^(?:[\t\r\n]|[\s\p{Cc}\p{Cf}]*[=+\-@＝＋－＠])/u

const VALID_FORMULA_HANDLING = new Set<FormulaHandling>(['reject', 'escape', 'allow'])

/** Validates that `handling` is one of `'reject'`, `'escape'` or `'allow'`. */
export function assertValidFormulaHandling(
  handling: unknown,
  optionName = 'formulaHandling'
): asserts handling is FormulaHandling {
  if (typeof handling !== 'string' || !VALID_FORMULA_HANDLING.has(handling as FormulaHandling)) {
    throw new InvalidArgumentsException(
      `Invalid ${optionName}: expected "reject", "escape", or "allow".`
    )
  }
}

/**
 * Reports whether `value` begins with a spreadsheet formula trigger. Pure.
 *
 * @example
 * ```ts
 * import { hasFormulaPrefix } from '@kevinjohn/adonisjs-simple-spreadsheet'
 *
 * hasFormulaPrefix('=SUM(A1:A2)') // true
 * hasFormulaPrefix('Acme Corp') // false
 * ```
 */
export function hasFormulaPrefix(value: string): boolean {
  return FORMULA_TRIGGER.test(value)
}

/**
 * Neutralises a spreadsheet formula trigger by prepending a single quote (`'`) when needed.
 * Leaves already-safe strings unchanged. Pure.
 *
 * @example
 * ```ts
 * import { escapeFormulaCell } from '@kevinjohn/adonisjs-simple-spreadsheet'
 *
 * escapeFormulaCell('=HYPERLINK("https://evil.example")')
 * // '\'=HYPERLINK("https://evil.example")'
 * ```
 */
export function escapeFormulaCell(value: string): string {
  return hasFormulaPrefix(value) ? `'${value}` : value
}

/**
 * Applies `handling` to a cell value, throwing `E_SPREADSHEET_FORMULA` when `handling` is
 * `'reject'` and the value triggers formula detection. Pure.
 *
 * @example
 * ```ts
 * import { applyFormulaHandling } from '@kevinjohn/adonisjs-simple-spreadsheet'
 *
 * applyFormulaHandling('=1+1', 'escape', { rowNumber: 2, column: 'name' }) // "'=1+1"
 * ```
 */
export function applyFormulaHandling(
  value: string,
  handling: FormulaHandling,
  context: { rowNumber: number; column: string }
): string {
  assertValidFormulaHandling(handling)
  if (handling === 'allow' || !hasFormulaPrefix(value)) return value
  if (handling === 'escape') return escapeFormulaCell(value)
  throw new E_SPREADSHEET_FORMULA(
    `Column "${context.column}" on row ${context.rowNumber} looks like a spreadsheet formula (starts with =, +, -, @, tab, newline or control prefix).`,
    context
  )
}

/** Reads one cell of `record` under `handling`, using a formula's stored result only for `'allow'`. */
export function readCell(
  record: RawTabularRecord,
  index: number,
  handling: FormulaHandling,
  column: string
): string {
  const cached = handling === 'allow' ? record.cachedValues?.get(index) : undefined
  if (cached !== undefined) return cached
  // The full text can be long and is not needed to refuse it.
  const formula = handling === 'reject' ? undefined : record.sharedFormulas?.get(index)?.()
  return applyFormulaHandling(formula ?? record.cells[index] ?? '', handling, {
    rowNumber: record.rowNumber,
    column,
  })
}
