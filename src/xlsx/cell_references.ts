/** Row and column counts of an Excel sheet. */
export const MAX_SHEET_ROWS = 1_048_576
export const MAX_SHEET_COLUMNS = 16_384

/** A 0-based column and 1-based row. */
export interface CellPosition {
  column: number
  row: number
}

export function columnName(index: number): string {
  let name = ''
  for (let rest = index + 1; rest > 0; rest = Math.floor((rest - 1) / 26)) {
    name = String.fromCharCode(65 + ((rest - 1) % 26)) + name
  }
  return name
}

function columnIndex(letters: string): number {
  let column = 0
  for (const letter of letters) column = column * 26 + letter.charCodeAt(0) - 64
  return column - 1
}

/** Reads a reference such as `B7`, or returns null for text that names no cell of a sheet. */
export function parseCellReference(reference: string): CellPosition | null {
  const match = /^([A-Z]{1,3})([1-9]\d{0,6})$/.exec(reference)
  if (!match) return null
  const position = { column: columnIndex(match[1]), row: Number(match[2]) }
  return position.column < MAX_SHEET_COLUMNS && position.row <= MAX_SHEET_ROWS ? position : null
}

/**
 * Splits a formula into the references that can move and the parts that only look like them. Each
 * alternative also accepts an unfinished part, so a damaged formula is not scanned repeatedly.
 */
const FORMULA_PARTS = new RegExp(
  [
    // Quoted text and sheet names. A doubled quote reads as two parts side by side.
    String.raw`"[^"]*"?|'[^']*'?`,
    // Table columns and external workbooks, where an apostrophe escapes the next character.
    String.raw`\[(?:'[^]?|[^'\[\]]|\[(?:'[^]?|[^'\]])*\]?)*\]?`,
    // Sheet names without quotes.
    String.raw`[\p{L}\p{M}\p{N}_.\\?]+!`,
    // Whole columns (A:C) and whole rows (1:3).
    String.raw`(?<range>\$?[A-Z]{1,3}:\$?[A-Z]{1,3}|\$?[1-9]\d{0,6}:\$?[1-9]\d{0,6})(?![\p{L}\p{M}\p{N}_.\\?$(!])`,
    // Cells, along with the names and numbers that contain something like one.
    String.raw`(?<word>[\p{L}\p{M}\p{N}_.\\?$]+)(?![\p{L}\p{M}\p{N}_.\\?$(])`,
    // Function names.
    String.raw`[\p{L}\p{M}\p{N}_.\\?$]+`,
  ].join('|'),
  'gu'
)

/** Moves the relative parts of a cell, column or row reference. */
function moveReference(reference: string, columns: number, rows: number): string {
  const [, column = '', row = ''] = /^(\$?[A-Z]+)?(\$?\d+)?$/.exec(reference) ?? []
  let movedColumn = column
  let movedRow = row
  if (column && !column.startsWith('$')) {
    const index = columnIndex(column) + columns
    if (index < 0 || index >= MAX_SHEET_COLUMNS) return '#REF!'
    movedColumn = columnName(index)
  }
  if (row && !row.startsWith('$')) {
    const number = Number(row) + rows
    if (number < 1 || number > MAX_SHEET_ROWS) return '#REF!'
    movedRow = String(number)
  }
  return movedColumn + movedRow
}

/** Rewrites a formula as Excel does when it is filled from one cell to another. */
export function moveFormula(formula: string, from: CellPosition, to: CellPosition): string {
  const columns = to.column - from.column
  const rows = to.row - from.row
  return formula.replace(FORMULA_PARTS, (part: string, ...rest) => {
    const { range, word } = rest.at(-1) as { range?: string; word?: string }
    if (range) {
      const ends = range.split(':').map((end) => moveReference(end, columns, rows))
      return ends.includes('#REF!') ? '#REF!' : ends.join(':')
    }
    const isCell =
      word && /^\$?[A-Z]+\$?\d+$/.test(word) && parseCellReference(word.replaceAll('$', ''))
    return isCell ? moveReference(word, columns, rows) : part
  })
}
