import type {
  CsvCellInput,
  SpreadsheetCellStyle,
  TabularEncoder,
  TabularRowContext,
} from './types.ts'

type Rows = ReadonlyArray<{ cells: readonly CsvCellInput[]; context: TabularRowContext }>
type PreflightRows = (rows: Rows) => void

// Keep built-in validation private so third-party encoders retain their existing contract.
const preflightByEncoder = new WeakMap<TabularEncoder, PreflightRows>()

export function registerEncoderPreflight(encoder: TabularEncoder, preflight: PreflightRows): void {
  preflightByEncoder.set(encoder, preflight)
}

export function preflightInferredHeader(
  encoder: TabularEncoder,
  headers: readonly string[],
  cells: readonly CsvCellInput[],
  headerRow: number,
  headerStyle?: SpreadsheetCellStyle,
  style?: SpreadsheetCellStyle
): void {
  preflightByEncoder.get(encoder)?.([
    { cells: headers, context: { rowNumber: headerRow, columns: headers, style: headerStyle } },
    { cells, context: { rowNumber: headerRow + 1, columns: headers, style } },
  ])
}
