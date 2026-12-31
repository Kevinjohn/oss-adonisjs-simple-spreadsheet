import type { CsvCellInput, TabularEncoder, TabularRowContext } from './types.ts'

type Rows = ReadonlyArray<{ cells: readonly CsvCellInput[]; context: TabularRowContext }>
type PreflightRows = (rows: Rows) => void

// Keep built-in validation private so third-party encoders retain their existing contract.
const preflightByEncoder = new WeakMap<TabularEncoder, PreflightRows>()

export function registerEncoderPreflight(encoder: TabularEncoder, preflight: PreflightRows): void {
  preflightByEncoder.set(encoder, preflight)
}

export function preflightEncoderRows(encoder: TabularEncoder, rows: Rows): void {
  preflightByEncoder.get(encoder)?.(rows)
}
