import { InvalidArgumentsException } from '@adonisjs/core/exceptions'
import { csvDriver, formatCsvRow } from './csv_driver.ts'
import {
  assertValidDelimiter,
  assertValidEncoding,
  assertValidHeaderOnRow,
  assertPreambleWithinLimits,
  parseCsvChunks,
  resolveSpreadsheetLimits,
} from './csv_parser.ts'
import { SimpleSpreadsheetWriter } from './csv_writer.ts'
import {
  E_SPREADSHEET_FORMULA,
  E_SPREADSHEET_HEADERS,
  E_SPREADSHEET_MALFORMED,
  E_SPREADSHEET_ROW_VALIDATION,
  E_SPREADSHEET_TOO_LARGE,
  E_SPREADSHEET_VALIDATION,
} from './errors.ts'
import { assertValidFormulaHandling, readCell } from './formula_protection.ts'
import { resolveImporterFormats, withDetectedFormat } from './import_formats.ts'
import { assertValidSheet, normalizeHeader } from './reader.ts'
import type {
  ClassifyDecision,
  ColumnDefinition,
  CsvSourceInput,
  CsvTemplateFile,
  FormulaHandling,
  ImporterApplyResult,
  ImporterBaseOptions,
  ImporterDefinition,
  ImporterFormat,
  ImporterPreview,
  ImporterPreviewRow,
  MappedHeaders,
  RawTabularRecord,
  SpreadsheetLimits,
  XlsxTemplateFile,
} from './types.ts'

function buildAliasIndex<TColumns extends Record<string, ColumnDefinition>>(
  schema: TColumns
): Map<string, Extract<keyof TColumns, string>> {
  type ColumnKey = Extract<keyof TColumns, string>
  const entries = Object.entries(schema) as Array<[ColumnKey, ColumnDefinition]>
  if (entries.length === 0) {
    throw new InvalidArgumentsException(
      'Invalid columns: importer must declare at least one column.'
    )
  }

  const aliasToCanonical = new Map<string, ColumnKey>()
  const register = (raw: string, canonical: ColumnKey) => {
    const normalized = normalizeHeader(raw)
    if (!normalized) {
      throw new InvalidArgumentsException(
        `Invalid column alias "${raw}" for column "${canonical}": header name cannot be blank.`
      )
    }
    const existing = aliasToCanonical.get(normalized)
    if (existing !== undefined && existing !== canonical) {
      throw new InvalidArgumentsException(
        `Header alias "${raw}" (normalised to "${normalized}") collides between columns "${existing}" and "${canonical}".`
      )
    }
    aliasToCanonical.set(normalized, canonical)
  }

  for (const [key, def] of entries) {
    if (def.formulaHandling !== undefined) {
      assertValidFormulaHandling(def.formulaHandling, `columns.${key}.formulaHandling`)
    }
    register(key, key)
    for (const alias of def.aliases ?? []) {
      register(alias, key)
    }
  }
  return aliasToCanonical
}

/**
 * Resolves raw CSV headers against declarative column definitions and aliases.
 * Throws `E_SPREADSHEET_HEADERS` on duplicate mapped columns, missing required columns, or when
 * none of the declared columns appear in the header row. When `options.delimiter` is `','`
 * (the default) and a single unmatched header splits on `';'` into recognized aliases, throws
 * `E_SPREADSHEET_HEADERS` with a semicolon-delimiter hint. Pure.
 *
 * @example
 * ```ts
 * import { mapHeaders } from '@kevinjohn/adonisjs-simple-spreadsheet'
 *
 * const mapped = mapHeaders(
 *   { name: { required: true, aliases: ['Company Name'] } },
 *   ['Company Name', 'Notes']
 * )
 * // { columns: { name: 0 }, ignoredHeaders: ['Notes'] }
 * ```
 */
export function mapHeaders<TColumns extends Record<string, ColumnDefinition>>(
  schema: TColumns,
  headers: readonly string[],
  options: { delimiter?: string } = {}
): MappedHeaders<Extract<keyof TColumns, string>> {
  type ColumnKey = Extract<keyof TColumns, string>
  const delimiter = options.delimiter ?? ','
  assertValidDelimiter(delimiter)
  const aliasToCanonical = buildAliasIndex(schema)
  const columns = Object.create(null) as Partial<Record<ColumnKey, number>>
  const ignoredHeaders: string[] = []
  let matchedCount = 0

  for (const [index, rawHeader] of headers.entries()) {
    const trimmed = rawHeader.trim()
    if (!trimmed) continue
    const canonical = aliasToCanonical.get(normalizeHeader(trimmed))
    if (!canonical) {
      ignoredHeaders.push(trimmed)
      continue
    }
    if (Object.hasOwn(columns, canonical)) {
      throw new E_SPREADSHEET_HEADERS(
        `Column "${canonical}" appears more than once in the header row.`
      )
    }
    columns[canonical] = index
    matchedCount += 1
  }

  if (matchedCount === 0 && delimiter === ',' && headers.length === 1) {
    const singleHeader = headers[0]
    if (
      singleHeader.includes(';') &&
      singleHeader.split(';').some((part) => aliasToCanonical.has(normalizeHeader(part)))
    ) {
      throw new E_SPREADSHEET_HEADERS(
        'This file appears to use semicolons (;) instead of commas (,). Re-save it as comma-separated CSV UTF-8, or configure the importer delimiter as ";".'
      )
    }
  }

  const missing = (Object.entries(schema) as Array<[ColumnKey, ColumnDefinition]>)
    .filter(([key, def]) => def.required === true && !Object.hasOwn(columns, key))
    .map(([key]) => key)
  if (missing.length > 0) {
    throw new E_SPREADSHEET_HEADERS(
      `Missing required column${missing.length === 1 ? '' : 's'}: ${missing.join(', ')}.`
    )
  }

  if (matchedCount === 0) {
    throw new E_SPREADSHEET_HEADERS(
      'The header row did not match any expected column in this importer.'
    )
  }

  return { columns, ignoredHeaders }
}

/**
 * Generates a safe UTF-8 starter CSV template directly from a column schema. Pure.
 *
 * @example
 * ```ts
 * import { buildCsvTemplate } from '@kevinjohn/adonisjs-simple-spreadsheet'
 *
 * const template = buildCsvTemplate({
 *   name: { required: true, example: 'Acme Corp' },
 *   email: { example: 'ops@acme.example' },
 * })
 * ```
 */
export function buildCsvTemplate<TColumns extends Record<string, ColumnDefinition>>(
  schema: TColumns,
  options: { filename?: string; delimiter?: string } = {}
): CsvTemplateFile {
  const delimiter = options.delimiter ?? ','
  assertValidDelimiter(delimiter)
  buildAliasIndex(schema)

  const keys = Object.keys(schema)
  const examples = keys.map((key) => schema[key]?.example ?? '')
  const lines = [formatCsvRow(keys, { delimiter, formulaHandling: 'escape' })]
  if (examples.some((example) => example.length > 0)) {
    lines.push(formatCsvRow(examples, { delimiter, formulaHandling: 'escape' }))
  }
  return {
    filename: options.filename ?? 'import-template.csv',
    content: `${lines.join('\n')}\n`,
  }
}

/**
 * Generates a formula-safe `.xlsx` starter template directly from a column schema. Lazily loads
 * the `./xlsx` driver so CSV-only applications never load `.xlsx` code.
 *
 * @example
 * ```ts
 * import { buildXlsxTemplate } from '@kevinjohn/adonisjs-simple-spreadsheet'
 *
 * const template = await buildXlsxTemplate({
 *   name: { required: true, example: 'Acme Corp' },
 *   email: { example: 'ops@acme.example' },
 * })
 * ```
 */
export async function buildXlsxTemplate<TColumns extends Record<string, ColumnDefinition>>(
  schema: TColumns,
  options: { filename?: string; sheetName?: string } = {}
): Promise<XlsxTemplateFile> {
  return buildXlsxTemplateFile(schema, options)
}

async function buildXlsxTemplateFile<TColumns extends Record<string, ColumnDefinition>>(
  schema: TColumns,
  options: {
    filename?: string
    sheetName?: string
    headerOnRow?: number
    sheetNumber?: number
    limits?: SpreadsheetLimits
  } = {}
): Promise<XlsxTemplateFile> {
  buildAliasIndex(schema)
  const limits = resolveSpreadsheetLimits(options.limits)
  const headerOnRow = options.headerOnRow ?? 1
  assertPreambleWithinLimits(headerOnRow, limits)
  const sheetNumber = options.sheetNumber ?? 1
  // A plain template has four ZIP entries for metadata, plus one per worksheet.
  if (sheetNumber + 4 > limits.maxEntries) {
    throw new E_SPREADSHEET_TOO_LARGE(
      `The selected sheet number ${sheetNumber} exceeds the ${limits.maxEntries}-entry workbook limit.`
    )
  }
  // Loaded on demand, so applications that only handle CSV never load .xlsx code.
  const { xlsxDriver } = await import('./xlsx.js')
  const keys = Object.keys(schema)
  const examples = keys.map((key) => schema[key]?.example ?? '')
  const { sanitizeSheetName } = await import('./xlsx/workbook_writer.js')
  const targetName = options.sheetName ?? `Sheet${sheetNumber}`
  const reserved = sanitizeSheetName(targetName).toLowerCase()
  function nameForSheet(sheet: number): string {
    if (sheet === sheetNumber) return targetName
    // Reuse the selected sheet's default name when the caller chose a placeholder's name.
    return reserved === `sheet${sheet}` ? `Sheet${sheetNumber}` : `Sheet${sheet}`
  }
  const writer = SimpleSpreadsheetWriter.toMemory({
    driver: xlsxDriver(),
    sheetName: nameForSheet(1),
    formulaHandling: 'escape',
  })
  for (let sheet = 2; sheet <= sheetNumber; sheet += 1) {
    await writer.addNewSheet(nameForSheet(sheet))
  }
  for (let row = 1; row < headerOnRow; row += 1) await writer.addRow([])
  await writer.addRow(keys)
  if (examples.some((example) => example.length > 0)) {
    await writer.addRow(examples)
  }
  await writer.close()
  return {
    filename: options.filename ?? 'import-template.xlsx',
    content: writer.toBuffer(),
  }
}

function isVineValidationError(error: unknown): error is { code: string; messages: unknown[] } {
  return (
    typeof error === 'object' &&
    error !== null &&
    'code' in error &&
    (error as { code: unknown }).code === 'E_VALIDATION_ERROR' &&
    'messages' in error &&
    Array.isArray((error as { messages: unknown }).messages)
  )
}

function extractKnownValidationMessage(error: unknown): string | null {
  if (error instanceof E_SPREADSHEET_ROW_VALIDATION) {
    return error.message
  }
  if (isVineValidationError(error)) {
    const messages = error.messages
      .map((entry: unknown) =>
        typeof entry === 'object' &&
        entry !== null &&
        'message' in entry &&
        typeof (entry as { message: unknown }).message === 'string'
          ? (entry as { message: string }).message
          : null
      )
      .filter((message): message is string => message !== null)
    return messages.length > 0 ? messages.join(' ') : 'Row validation failed.'
  }
  return null
}

/**
 * Reusable declarative importer for CSV and `.xlsx` files, supporting dry-run `preview()`, validated `apply()` and
 * starter template generation.
 *
 * @example
 * ```ts
 * import { defineImporter } from '@kevinjohn/adonisjs-simple-spreadsheet'
 *
 * const importer = defineImporter({
 *   columns: {
 *     name: { required: true, aliases: ['Company Name'], example: 'Acme' },
 *   },
 * })
 * const preview = await importer.preview(csvString, undefined)
 * ```
 */
export class CsvImporter<
  TColumns extends Record<string, ColumnDefinition>,
  TValidated = Record<Extract<keyof TColumns, string>, string>,
  TCreated = TValidated,
  TContext = undefined,
> {
  readonly #definition: ImporterDefinition<TColumns, TValidated, TCreated, TContext>
  readonly #columnKeys: Array<Extract<keyof TColumns, string>>
  readonly #formulaHandling: FormulaHandling
  readonly #formats: readonly ImporterFormat[]

  constructor(definition: ImporterDefinition<TColumns, TValidated, TCreated, TContext>) {
    if (definition.rowValidator && definition.validateRow) {
      throw new InvalidArgumentsException(
        'Invalid importer definition: provide either rowValidator or validateRow, not both.'
      )
    }
    if (definition.delimiter !== undefined) {
      assertValidDelimiter(definition.delimiter)
    }
    if (definition.encoding !== undefined) {
      assertValidEncoding(definition.encoding)
    }
    if (definition.headerOnRow !== undefined) {
      assertValidHeaderOnRow(definition.headerOnRow)
    }
    if (definition.driver && definition.formats) {
      throw new InvalidArgumentsException(
        'Invalid importer definition: provide either driver or formats, not both.'
      )
    }
    const formats = resolveImporterFormats(definition.formats)
    resolveSpreadsheetLimits(definition.limits)
    if (definition.sheet !== undefined) {
      const hasSheets = definition.driver
        ? definition.driver.getSheetNames !== undefined
        : formats.includes('xlsx')
      assertValidSheet(hasSheets, definition.sheet)
    }
    const formulaHandling = definition.formulaHandling ?? 'reject'
    assertValidFormulaHandling(formulaHandling)
    buildAliasIndex(definition.columns)

    this.#definition = definition
    this.#columnKeys = Object.keys(definition.columns) as Array<Extract<keyof TColumns, string>>
    this.#formulaHandling = formulaHandling
    this.#formats = formats
  }

  async #evaluate(source: CsvSourceInput, context: TContext) {
    const { driver, sheet, headerOnRow, delimiter, encoding, limits, skipQuotedBlankRows } =
      this.#definition
    const options = {
      sheet,
      headerOnRow,
      delimiter,
      encoding,
      limits: resolveSpreadsheetLimits(limits),
      countFirstRowAsHeader: true,
    }
    if (driver) return this.#evaluateRecords(driver.read(source, options), context, false)
    return withDetectedFormat(source, this.#formats, (detected, content) =>
      detected === csvDriver
        ? this.#evaluateRecords(
            parseCsvChunks(content, { ...options, skipQuotedBlankRows }),
            context,
            true
          )
        : this.#evaluateRecords(detected.read(content, options), context, false)
    )
  }

  async #evaluateRecords(
    stream: AsyncIterable<RawTabularRecord>,
    context: TContext,
    isCsv: boolean
  ) {
    type ColumnKey = Extract<keyof TColumns, string>
    const headerOnRow = this.#definition.headerOnRow
    let mapped: MappedHeaders<ColumnKey> | null = null
    let headerCount = 0
    const previewRows: ImporterPreviewRow[] = []
    const toCreate: TCreated[] = []
    let createCount = 0
    let skipCount = 0
    let errorCount = 0

    for await (const record of stream) {
      if (!mapped) {
        if (headerOnRow !== undefined) {
          if (record.rowNumber < headerOnRow) continue
          if (record.rowNumber !== headerOnRow) {
            throw new E_SPREADSHEET_HEADERS(
              `Expected header row on row ${headerOnRow}, but row ${headerOnRow} is missing or blank.`
            )
          }
        }
        // A formula used as a header maps by its stored result only where formulas are allowed.
        const headers =
          this.#formulaHandling === 'allow'
            ? record.cells.map((cell, index) => record.cachedValues?.get(index) ?? cell)
            : record.cells
        mapped = mapHeaders(this.#definition.columns, headers, {
          // Any delimiter but the default turns off the advice about semicolons, which is for CSV.
          delimiter: isCsv ? this.#definition.delimiter : '\t',
        })
        headerCount = record.cells.length
        continue
      }

      if (record.cells.length > headerCount) {
        if (isCsv && this.#definition.rejectExtraCells) {
          const delimiter = JSON.stringify(this.#definition.delimiter ?? ',')
          throw new E_SPREADSHEET_MALFORMED(
            `Row ${record.rowNumber} has more columns than the header row. Put double quotes around any value that contains ${delimiter}, and remove any extra ${delimiter} at the end of the row.`,
            { rowNumber: record.rowNumber }
          )
        }
        const extraHasValue = record.cells.slice(headerCount).some((cell) => cell.trim().length > 0)
        if (extraHasValue) {
          throw new E_SPREADSHEET_MALFORMED(
            `Row ${record.rowNumber} has ${record.cells.length} columns, exceeding the ${headerCount} declared headers.`,
            { rowNumber: record.rowNumber }
          )
        }
      }

      const raw = Object.create(null) as Record<ColumnKey, string>
      const formulaErrors: string[] = []
      for (const key of this.#columnKeys) {
        const index = Object.hasOwn(mapped.columns, key) ? mapped.columns[key] : undefined
        const columnHandling =
          this.#definition.columns[key]?.formulaHandling ?? this.#formulaHandling
        try {
          raw[key] = index === undefined ? '' : readCell(record, index, columnHandling, key)
        } catch (error) {
          if (error instanceof E_SPREADSHEET_FORMULA) {
            raw[key] = record.cells[index!] ?? ''
            formulaErrors.push(error.message)
          } else {
            throw error
          }
        }
      }

      const defaultLabel =
        this.#definition.labelFor?.(raw) ??
        (this.#columnKeys[0]
          ? raw[this.#columnKeys[0]].trim() || '(blank)'
          : `Row ${record.rowNumber}`)

      if (formulaErrors.length > 0) {
        errorCount += 1
        previewRows.push({
          rowNumber: record.rowNumber,
          label: defaultLabel,
          outcome: 'error',
          reason: formulaErrors.join(' '),
        })
        continue
      }

      let validated: TValidated
      try {
        if (this.#definition.rowValidator) {
          validated = await this.#definition.rowValidator.validate(raw)
        } else if (this.#definition.validateRow) {
          validated = await this.#definition.validateRow(raw, record.rowNumber)
        } else {
          // Safe: `defineImporter` overloads constrain TValidated to Record<ColumnKey, string>
          // whenever neither rowValidator nor validateRow is supplied.
          validated = raw as unknown as TValidated
        }
      } catch (error) {
        const reason = extractKnownValidationMessage(error)
        if (reason === null) {
          throw error
        }
        errorCount += 1
        previewRows.push({
          rowNumber: record.rowNumber,
          label: defaultLabel,
          outcome: 'error',
          reason,
        })
        continue
      }

      let decision: ClassifyDecision<TCreated>
      if (this.#definition.classify) {
        decision = await this.#definition.classify(validated, context, record.rowNumber)
      } else {
        // Safe: `defineImporter` overloads constrain TCreated to TValidated when classify is omitted.
        decision = { kind: 'create', value: validated as unknown as TCreated }
      }

      const label = decision.label ?? defaultLabel
      if (decision.kind === 'create') {
        createCount += 1
        toCreate.push(decision.value)
        previewRows.push({ rowNumber: record.rowNumber, label, outcome: 'create', reason: null })
      } else if (decision.kind === 'skip') {
        skipCount += 1
        previewRows.push({
          rowNumber: record.rowNumber,
          label,
          outcome: 'skip',
          reason: decision.reason,
        })
      } else {
        errorCount += 1
        previewRows.push({
          rowNumber: record.rowNumber,
          label,
          outcome: 'error',
          reason: decision.reason,
        })
      }
    }

    if (!mapped) {
      throw new E_SPREADSHEET_HEADERS(
        headerOnRow !== undefined
          ? `Expected header row on row ${headerOnRow}, but the spreadsheet ended before row ${headerOnRow}.`
          : 'The spreadsheet is empty or missing a header row.'
      )
    }

    return {
      preview: {
        totalRows: previewRows.length,
        counts: { create: createCount, skip: skipCount, error: errorCount },
        ignoredHeaders: mapped.ignoredHeaders,
        rows: previewRows,
      } satisfies ImporterPreview,
      toCreate,
    }
  }

  /**
   * Validates every row without mutating storage and returns create/skip/error outcomes.
   *
   * @example
   * ```ts
   * const preview = await importer.preview(csv, context)
   * ```
   */
  async preview(source: CsvSourceInput, context: TContext): Promise<ImporterPreview> {
    const { preview } = await this.#evaluate(source, context)
    return preview
  }

  /**
   * Validates every row before invoking `commit`. Refuses with `E_SPREADSHEET_VALIDATION`
   * (carrying `error.preview`) if any row has an error, skips rows classified as `'skip'`, and
   * invokes `commit(rows)` only when at least one row will be created. Wrap your persistence
   * writes inside a database transaction inside `commit` for atomic storage commits.
   *
   * @example
   * ```ts
   * const result = await importer.apply(csv, context, async (rows) => {
   *   await db.transaction(async (trx) => {
   *     await Client.createMany(rows, { client: trx })
   *   })
   * })
   * ```
   */
  async apply(
    source: CsvSourceInput,
    context: TContext,
    commit: (rows: readonly TCreated[]) => Promise<void>
  ): Promise<ImporterApplyResult> {
    const { preview, toCreate } = await this.#evaluate(source, context)
    if (preview.counts.error > 0) {
      throw new E_SPREADSHEET_VALIDATION(preview.counts.error, { preview })
    }
    if (toCreate.length === 0) {
      return { created: 0, skipped: preview.counts.skip, changed: false }
    }
    await commit(toCreate)
    return { created: toCreate.length, skipped: preview.counts.skip, changed: true }
  }

  /**
   * Generates a starter CSV template from this importer's column schema. Throws when the importer
   * does not accept CSV, because it could not read the template back.
   *
   * @example
   * ```ts
   * const template = importer.buildTemplate({ filename: 'clients-template.csv' })
   * ```
   */
  buildTemplate(options?: { filename?: string }): CsvTemplateFile {
    if (this.#definition.driver || !this.#formats.includes('csv')) {
      throw new InvalidArgumentsException(
        'Cannot build a CSV template for an importer that does not accept CSV.'
      )
    }
    const template = buildCsvTemplate(this.#definition.columns, {
      filename: options?.filename,
      delimiter: this.#definition.delimiter,
    })
    const headerOnRow = this.#definition.headerOnRow ?? 1
    assertPreambleWithinLimits(headerOnRow, resolveSpreadsheetLimits(this.#definition.limits))
    if (headerOnRow > 1) template.content = `${'\n'.repeat(headerOnRow - 1)}${template.content}`
    return template
  }

  /**
   * Generates a formula-safe starter `.xlsx` template from this importer's column schema. Lazily
   * loads the `./xlsx` driver so CSV-only applications never load `.xlsx` code. Throws when the
   * importer does not accept `.xlsx`, because it could not read the template back.
   *
   * @example
   * ```ts
   * const template = await importer.buildXlsxTemplate({ filename: 'clients-template.xlsx' })
   * ```
   */
  async buildXlsxTemplate(options?: {
    filename?: string
    sheetName?: string
  }): Promise<XlsxTemplateFile> {
    if (this.#definition.driver || !this.#formats.includes('xlsx')) {
      throw new InvalidArgumentsException(
        'Cannot build an .xlsx template for an importer that does not accept .xlsx.'
      )
    }
    const { columns, sheet, headerOnRow, limits } = this.#definition
    const configuredName = typeof sheet === 'string' ? sheet : undefined
    if (configuredName !== undefined && options?.sheetName === undefined) {
      const { sanitizeSheetName } = await import('./xlsx/workbook_writer.js')
      const sanitized = sanitizeSheetName(configuredName)
      if (sanitized !== configuredName) {
        throw new InvalidArgumentsException(
          `Cannot build a template for sheet "${configuredName}": Excel sanitizes the configured sheet name to "${sanitized}".`
        )
      }
    }
    return buildXlsxTemplateFile(columns, {
      filename: options?.filename,
      sheetName: options?.sheetName ?? configuredName,
      sheetNumber: typeof sheet === 'number' ? sheet : 1,
      headerOnRow,
      limits,
    })
  }
}

/**
 * Defines a reusable `CsvImporter` with declarative column aliases, formula-injection protection,
 * optional VineJS row validation, custom duplicate/reference classification, dry-run preview and
 * pre-validated apply.
 *
 * @example
 * ```ts
 * import { defineImporter } from '@kevinjohn/adonisjs-simple-spreadsheet'
 *
 * const clientsImporter = defineImporter({
 *   columns: {
 *     name: { required: true, aliases: ['Client Name'], example: 'Acme Ltd' },
 *   },
 * })
 * ```
 */
export function defineImporter<
  TColumns extends Record<string, ColumnDefinition>,
  TValidated,
  TCreated,
  TContext = undefined,
>(
  definition: ImporterBaseOptions<TColumns> & {
    rowValidator: NonNullable<
      ImporterDefinition<TColumns, TValidated, TCreated, TContext>['rowValidator']
    >
    validateRow?: undefined
    classify: (
      validated: NoInfer<TValidated>,
      context: TContext,
      rowNumber: number
    ) => Promise<ClassifyDecision<TCreated>> | ClassifyDecision<TCreated>
  }
): CsvImporter<TColumns, TValidated, TCreated, TContext>
export function defineImporter<
  TColumns extends Record<string, ColumnDefinition>,
  TValidated,
  TCreated,
  TContext = undefined,
>(
  definition: ImporterBaseOptions<TColumns> & {
    rowValidator?: undefined
    validateRow: (
      row: Record<Extract<keyof TColumns, string>, string>,
      rowNumber: number
    ) => Promise<TValidated> | TValidated
    classify: (
      validated: NoInfer<TValidated>,
      context: TContext,
      rowNumber: number
    ) => Promise<ClassifyDecision<TCreated>> | ClassifyDecision<TCreated>
  }
): CsvImporter<TColumns, TValidated, TCreated, TContext>
export function defineImporter<
  TColumns extends Record<string, ColumnDefinition>,
  TValidated,
  TContext = undefined,
>(
  definition: ImporterBaseOptions<TColumns> & {
    rowValidator: NonNullable<
      ImporterDefinition<TColumns, TValidated, TValidated, TContext>['rowValidator']
    >
    validateRow?: undefined
    classify?: undefined
  }
): CsvImporter<TColumns, TValidated, TValidated, TContext>
export function defineImporter<
  TColumns extends Record<string, ColumnDefinition>,
  TValidated,
  TContext = undefined,
>(
  definition: ImporterBaseOptions<TColumns> & {
    rowValidator?: undefined
    validateRow: (
      row: Record<Extract<keyof TColumns, string>, string>,
      rowNumber: number
    ) => Promise<TValidated> | TValidated
    classify?: undefined
  }
): CsvImporter<TColumns, TValidated, TValidated, TContext>
export function defineImporter<
  TColumns extends Record<string, ColumnDefinition>,
  TCreated,
  TContext = undefined,
>(
  definition: ImporterBaseOptions<TColumns> & {
    rowValidator?: undefined
    validateRow?: undefined
    classify: (
      validated: Record<Extract<keyof TColumns, string>, string>,
      context: TContext,
      rowNumber: number
    ) => Promise<ClassifyDecision<TCreated>> | ClassifyDecision<TCreated>
  }
): CsvImporter<TColumns, Record<Extract<keyof TColumns, string>, string>, TCreated, TContext>
export function defineImporter<
  TColumns extends Record<string, ColumnDefinition>,
  TContext = undefined,
>(
  definition: ImporterBaseOptions<TColumns> & {
    rowValidator?: undefined
    validateRow?: undefined
    classify?: undefined
  }
): CsvImporter<
  TColumns,
  Record<Extract<keyof TColumns, string>, string>,
  Record<Extract<keyof TColumns, string>, string>,
  TContext
>
export function defineImporter<
  TColumns extends Record<string, ColumnDefinition>,
  TValidated = Record<Extract<keyof TColumns, string>, string>,
  TCreated = TValidated,
  TContext = undefined,
>(
  definition: ImporterDefinition<TColumns, TValidated, TCreated, TContext>
): CsvImporter<TColumns, TValidated, TCreated, TContext> {
  return new CsvImporter(definition)
}

export { normalizeHeader }
