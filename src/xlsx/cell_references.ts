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
  // The low five bits of a letter are its place in the alphabet, in either case.
  for (let at = 0; at < letters.length; at++) column = column * 26 + (letters.charCodeAt(at) & 31)
  return column - 1
}

/** Reads a reference such as `B7`, or returns null for text that names no cell of a sheet. */
export function parseCellReference(reference: string): CellPosition | null {
  const match = /^([A-Z]{1,3})([1-9]\d{0,6})$/.exec(reference)
  if (!match) return null
  const position = { column: columnIndex(match[1]), row: Number(match[2]) }
  return position.column < MAX_SHEET_COLUMNS && position.row <= MAX_SHEET_ROWS ? position : null
}

/** A character of a name: anything but an operator, a separator or a quote. */
const NAME = String.raw`[^\s"'()[\]{}+\-*/^&=<>%,;:!#@$]`
/** Ends a reference that is not the start of a longer name, a function or a sheet name. */
const END = String.raw`(?!${NAME}|[$(!])`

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
    // Sheet names without quotes: Jan! or Jan:Mar!, but not the A1:Jan! in Jan!A1:Jan!B2.
    String.raw`(?:(?<!!)${NAME}+:)?${NAME}+!`,
    // Whole columns (A:C), whole rows (1:3) and cells.
    String.raw`(\$?[A-Za-z]{1,3}):(\$?[A-Za-z]{1,3})${END}`,
    String.raw`(\$?[1-9]\d{0,6}):(\$?[1-9]\d{0,6})${END}`,
    String.raw`(\$?[A-Za-z]{1,3})(\$?[1-9]\d{0,6})${END}`,
    // Other names, functions and numbers.
    String.raw`(?:${NAME}|\$)+`,
  ].join('|'),
  'g'
)

/** A formula that was filled down, and the first cell it belongs to. */
export interface SharedFormula {
  text: string
  position: CellPosition
  /** Start, end of the column part and end of each reference, found when first needed. */
  references?: Int32Array
}

/** Text beyond the edge of a sheet, such as YTD or TAX9999999, is a name. */
const isColumn = (part: string) => columnIndex(part.replace('$', '')) < MAX_SHEET_COLUMNS
const isRow = (part: string) => Number(part.replace('$', '')) <= MAX_SHEET_ROWS

function findReferences(text: string): Int32Array {
  const found: number[] = []
  for (const match of text.matchAll(FORMULA_PARTS)) {
    const [part, firstColumn, lastColumn, firstRow, lastRow, column, row] = match
    const start = match.index
    const end = start + part.length
    if (column) {
      if (isColumn(column) && isRow(row)) found.push(start, start + column.length, end)
    } else if (firstColumn) {
      if (isColumn(firstColumn) && isColumn(lastColumn)) {
        const firstEnd = start + firstColumn.length
        found.push(start, firstEnd, firstEnd, firstEnd + 1, end, end)
      }
    } else if (firstRow && isRow(firstRow) && isRow(lastRow)) {
      const firstEnd = start + firstRow.length
      found.push(start, start, firstEnd, firstEnd + 1, firstEnd + 1, end)
    }
  }
  return Int32Array.from(found)
}

/** Moves one reference, given as its column and row parts. Either can be empty or fixed by `$`. */
function moveReference(column: string, row: string, columns: number, rows: number): string {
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

/** Rewrites a formula as Excel does when it is filled into another cell. */
export function moveFormula(formula: SharedFormula, to: CellPosition): string {
  const { text, position } = formula
  // Splitting is most of the work, and thousands of cells can share one formula.
  const references = (formula.references ??= findReferences(text))
  const columns = to.column - position.column
  const rows = to.row - position.row
  // Joined at the end: adding to a string piece by piece would keep every piece in memory.
  const moved: string[] = []
  let copied = 0
  for (let at = 0; at < references.length; at += 3) {
    const [start, columnEnd, end] = [references[at], references[at + 1], references[at + 2]]
    moved.push(
      text.slice(copied, start),
      moveReference(text.slice(start, columnEnd), text.slice(columnEnd, end), columns, rows)
    )
    copied = end
  }
  moved.push(text.slice(copied))
  return moved.join('')
}
