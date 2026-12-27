import { InvalidArgumentsException } from '@adonisjs/core/exceptions'

/** How a cell's number format presents its number. */
export type DateKind = 'date' | 'time'

const MS_PER_DAY = 86_400_000
/** 1900-01-01T00:00:00.000Z, the first day Excel's 1900 calendar supports. */
const FIRST_TIME = Date.UTC(1900, 0, 1)
/** 1900-03-01T00:00:00.000Z, where Excel's phantom 1900-02-29 shifts serials by +1. */
const LEAP_BUG_CUTOFF = Date.UTC(1900, 2, 1)
/** 9999-12-31, the last day Excel supports. */
const LAST_TIME = Date.UTC(9999, 11, 31) + MS_PER_DAY - 1

// Built-in formats that files refer to by id without including the format code.
const BUILT_IN_DATES = [14, 15, 16, 17, 22, 27, 28, 29, 30, 31, 34, 35, 36]
const BUILT_IN_TIMES = [18, 19, 20, 21, 32, 33, 45, 47]
const BUILT_IN_KINDS = new Map<number, DateKind>([
  ...BUILT_IN_DATES.map((id) => [id, 'date'] as const),
  ...Array.from({ length: 9 }, (_, index) => [50 + index, 'date'] as const),
  ...BUILT_IN_TIMES.map((id) => [id, 'time'] as const),
])

/** Classifies a built-in number format id. */
export function classifyBuiltInFormat(id: number): DateKind | null {
  return BUILT_IN_KINDS.get(id) ?? null
}

/**
 * Classifies a custom format code by its first section, the one for positive numbers. Elapsed-time
 * formats (`[h]:mm`) are durations, not dates, and a format that depends on a condition
 * (`[>=100]yyyy;0`) is left alone because it does not always show a date.
 */
export function classifyFormatCode(code: string): DateKind | null {
  const [pattern] = code
    // Quoted text, escaped and padding characters, and bracketed colours, locales or conditions.
    .replace(/"[^"]*"?|\\.|_.|\*.|\[[^\]]*\]?/g, (part) =>
      /^\[(?:h+\]|m+\]|s+\]|[<>=])/i.test(part) ? '[' : ''
    )
    .split(';', 1)
  if (pattern.includes('[')) return null
  if (/[yd]/i.test(pattern)) return 'date'
  if (/[hs]/i.test(pattern)) return 'time'
  return /m/i.test(pattern) ? 'date' : null
}

/**
 * Converts an Excel date serial to ISO-8601: `2024-02-29`, `2024-02-29T13:45:00`, or `13:45:00` for
 * a time of day. Returns `null` for a serial that is not a real date.
 */
export function formatDateSerial(serial: number, kind: DateKind, date1904: boolean): string | null {
  if (serial < 0) return null
  const total = Math.round(serial * MS_PER_DAY)
  if (serial < 1 && (kind === 'time' || !date1904)) {
    return new Date(total)
      .toISOString()
      .slice(11)
      .replace(/(?:\.000)?Z$/, '')
  }

  let epoch = Date.UTC(1904, 0, 1)
  if (!date1904) {
    // Excel's 1900 calendar has a 29 February that never existed, as day 60.
    const day = Math.floor(total / MS_PER_DAY)
    if (day === 60) return null
    epoch = Date.UTC(1899, 11, day < 60 ? 31 : 30)
  }
  const time = epoch + total
  if (time > LAST_TIME) return null
  const iso = new Date(time).toISOString()
  return total % MS_PER_DAY === 0 ? iso.slice(0, 10) : iso.replace(/(?:\.000)?Z$/, '')
}

/**
 * Converts a valid JavaScript `Date` (within Excel's 1900-01-01..9999-12-31 UTC range) into an
 * Excel 1900-calendar date serial number and reports whether it has a non-midnight UTC time part.
 */
export function toExcelDateSerial(date: Date): { serial: number; hasTime: boolean } {
  const time = date.getTime()
  if (Number.isNaN(time)) {
    throw new InvalidArgumentsException('Invalid Date cell value: expected a valid Date.')
  }
  if (time < FIRST_TIME || time > LAST_TIME) {
    throw new InvalidArgumentsException(
      'Invalid Date cell value: Excel only supports dates between 1900-01-01 and 9999-12-31.'
    )
  }
  // Dates before 1900-03-01 sit before Excel's phantom 29 February 1900 (day 60).
  const epoch = time < LEAP_BUG_CUTOFF ? Date.UTC(1899, 11, 31) : Date.UTC(1899, 11, 30)
  const serial = (time - epoch) / MS_PER_DAY
  const hasTime = ((time % MS_PER_DAY) + MS_PER_DAY) % MS_PER_DAY !== 0
  return { serial, hasTime }
}
