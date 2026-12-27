import { test } from '@japa/runner'
import {
  SimpleSpreadsheetReader,
  SimpleSpreadsheetWriter,
  buildXlsxTemplate,
  defineImporter,
  type ClassifyDecision,
  type CsvImporter,
  type CsvRowRecord,
  type FormulaHandling,
  type ImporterPreview,
  type MappedHeaders,
  type SpreadsheetCellStyle,
  type SpreadsheetRowWriteOptions,
  type SpreadsheetSheetOptions,
  type TabularEncoderOptions,
  type XlsxTemplateFile,
} from '../index.ts'
import type {
  FormulaHandling as SubpathFormulaHandling,
  MappedHeaders as SubpathMappedHeaders,
  SpreadsheetCellStyle as SubpathSpreadsheetCellStyle,
  SpreadsheetRowWriteOptions as SubpathSpreadsheetRowWriteOptions,
  SpreadsheetSheetOptions as SubpathSpreadsheetSheetOptions,
  TabularEncoderOptions as SubpathTabularEncoderOptions,
  XlsxTemplateFile as SubpathXlsxTemplateFile,
} from '../src/types.ts'

test.group('public types', () => {
  test('root and subpath type exports stay structurally aligned', ({ expectTypeOf }) => {
    expectTypeOf<FormulaHandling>().toEqualTypeOf<SubpathFormulaHandling>()
    expectTypeOf<MappedHeaders<'name'>>().toEqualTypeOf<SubpathMappedHeaders<'name'>>()
    expectTypeOf<XlsxTemplateFile>().toEqualTypeOf<SubpathXlsxTemplateFile>()
    expectTypeOf<SpreadsheetCellStyle>().toEqualTypeOf<SubpathSpreadsheetCellStyle>()
    expectTypeOf<SpreadsheetSheetOptions>().toEqualTypeOf<SubpathSpreadsheetSheetOptions>()
    expectTypeOf<SpreadsheetRowWriteOptions>().toEqualTypeOf<SubpathSpreadsheetRowWriteOptions>()
    expectTypeOf<TabularEncoderOptions>().toEqualTypeOf<SubpathTabularEncoderOptions>()
    const reader = SimpleSpreadsheetReader.fromString('a\n1\n', {
      encoding: 'utf-8',
      preserveEmptyRows: true,
    })
      .encoding('utf-8')
      .preserveEmptyRows()
      .headerOnRow(1)
      .formatHeadersUsing((header) => header.toLowerCase())
    expectTypeOf(reader.toArray).returns.toEqualTypeOf<Promise<CsvRowRecord[]>>()
    expectTypeOf(reader.chunks).returns.toEqualTypeOf<AsyncGenerator<CsvRowRecord[]>>()
    expectTypeOf(reader.getOriginalHeaders).returns.toEqualTypeOf<Promise<string[]>>()
    expectTypeOf(reader.hasSheet).returns.toEqualTypeOf<Promise<boolean>>()
    expectTypeOf<ClassifyDecision<string>>().toEqualTypeOf<
      | { kind: 'create'; value: string; label?: string }
      | { kind: 'skip'; reason: string; label?: string }
      | { kind: 'error'; reason: string; label?: string }
    >()

    const importer = defineImporter({
      headerOnRow: 1,
      encoding: 'utf-8',
      columns: { name: { required: true } },
    })
    expectTypeOf(importer).toMatchTypeOf<
      CsvImporter<
        { name: { required: true } },
        Record<'name', string>,
        Record<'name', string>,
        undefined
      >
    >()
    expectTypeOf(importer.preview).returns.toEqualTypeOf<Promise<ImporterPreview>>()
    expectTypeOf(importer.buildXlsxTemplate).returns.toEqualTypeOf<Promise<XlsxTemplateFile>>()
    expectTypeOf(buildXlsxTemplate).returns.toEqualTypeOf<Promise<XlsxTemplateFile>>()
    const writer = SimpleSpreadsheetWriter.toMemory().noHeaderRow()
    expectTypeOf(writer.toBuffer).returns.toEqualTypeOf<Buffer>()
    expectTypeOf(writer[Symbol.asyncDispose]).returns.toEqualTypeOf<Promise<void>>()
    expectTypeOf(writer.setHeaderStyle).returns.toEqualTypeOf<SimpleSpreadsheetWriter>()
    expectTypeOf(writer.addRow).parameters.toEqualTypeOf<
      [
        (
          | readonly (string | number | boolean | Date | null | undefined)[]
          | Record<string, string | number | boolean | Date | null | undefined>
        ),
        SpreadsheetRowWriteOptions?,
      ]
    >()
    expectTypeOf(writer.addNewSheet).parameters.toEqualTypeOf<[string, SpreadsheetSheetOptions?]>()
    expectTypeOf(
      SimpleSpreadsheetWriter.toReadable([], { noHeaderRow: true })
    ).toMatchTypeOf<NodeJS.ReadableStream>()
  })
})
