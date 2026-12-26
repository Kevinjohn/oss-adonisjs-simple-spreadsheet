import { InvalidArgumentsException } from '@adonisjs/core/exceptions'
import { csvDriver } from './csv_driver.ts'
import { debug } from './debug.ts'
import { E_SPREADSHEET_MALFORMED } from './errors.ts'
import {
  NOT_A_WORKBOOK,
  SIGNATURE_LENGTH,
  hasWorkbookSignature,
  normalizeCsvSource,
  openCsvSourceChunks,
} from './source.ts'
import type { CsvSourceInput, ImporterFormat, TabularFormatDriver } from './types.ts'

const IMPORTER_FORMATS: readonly ImporterFormat[] = ['csv', 'xlsx']

/** Validates an importer's `formats` option, defaulting to every built-in format. */
export function resolveImporterFormats(
  formats: readonly ImporterFormat[] = IMPORTER_FORMATS
): readonly ImporterFormat[] {
  if (
    !Array.isArray(formats) ||
    formats.length === 0 ||
    !formats.every((format) => IMPORTER_FORMATS.includes(format))
  ) {
    throw new InvalidArgumentsException(
      "Invalid formats: expected a list containing 'csv', 'xlsx' or both."
    )
  }
  return [...formats]
}

async function selectDriver(
  isWorkbook: boolean,
  formats: readonly ImporterFormat[]
): Promise<TabularFormatDriver> {
  // Without CSV, the .xlsx driver gets every file and explains what is wrong with it.
  if (formats.includes('xlsx') && (isWorkbook || !formats.includes('csv'))) {
    // Loaded on demand, so applications that only receive CSV never load it.
    const { xlsxDriver } = await import('./xlsx.ts')
    return xlsxDriver()
  }
  if (isWorkbook) {
    throw new E_SPREADSHEET_MALFORMED(
      'This file is not a CSV file. Save it as CSV UTF-8 from your spreadsheet application.'
    )
  }
  return csvDriver
}

async function* replay(
  held: ReadonlyArray<string | Uint8Array>,
  rest: AsyncIterable<string | Uint8Array>
): AsyncGenerator<string | Uint8Array> {
  yield* held
  yield* rest
}

/**
 * Recognises the format of `source` by its first bytes and passes its driver and complete content
 * to `use`. The source is opened once, so single-pass streams work, and is always released.
 */
export async function withDetectedFormat<T>(
  source: CsvSourceInput,
  formats: readonly ImporterFormat[],
  use: (driver: TabularFormatDriver, content: AsyncIterable<string | Uint8Array>) => Promise<T>
): Promise<T> {
  const chunks = openCsvSourceChunks(normalizeCsvSource(source))
  try {
    const held: Array<string | Uint8Array> = []
    let start = Buffer.alloc(0)
    while (start.length < SIGNATURE_LENGTH) {
      const next = await chunks.next()
      if (next.done) break
      if (typeof next.value === 'string') {
        // Text is never a workbook.
        if (!formats.includes('csv')) throw new E_SPREADSHEET_MALFORMED(NOT_A_WORKBOOK)
        held.push(next.value)
        break
      }
      start = Buffer.concat([start, next.value.subarray(0, SIGNATURE_LENGTH)])
      // A short chunk is copied: its producer may reuse the buffer for the next one.
      held.push(next.value.length < SIGNATURE_LENGTH ? Uint8Array.from(next.value) : next.value)
    }
    const driver = await selectDriver(hasWorkbookSignature(start), formats)
    debug('importing as %s', driver.extension)
    return await use(driver, replay(held, chunks))
  } finally {
    await chunks.return(undefined)
  }
}
