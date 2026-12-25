import { test } from '@japa/runner'
import {
  SimpleSpreadsheetReader,
  SimpleSpreadsheetWriter,
  defineImporter,
  type ClassifyDecision,
  type CsvImporter,
  type CsvRowRecord,
  type FormulaHandling,
  type ImporterPreview,
  type MappedHeaders,
} from '../index.ts'
import type {
  FormulaHandling as SubpathFormulaHandling,
  MappedHeaders as SubpathMappedHeaders,
} from '../src/types.ts'

test.group('public types', () => {
  test('root and subpath type exports stay structurally aligned', ({ expectTypeOf }) => {
    expectTypeOf<FormulaHandling>().toEqualTypeOf<SubpathFormulaHandling>()
    expectTypeOf<MappedHeaders<'name'>>().toEqualTypeOf<SubpathMappedHeaders<'name'>>()
    expectTypeOf(SimpleSpreadsheetReader.fromString('a\n1\n').toArray()).toEqualTypeOf<
      Promise<CsvRowRecord[]>
    >()
    expectTypeOf<ClassifyDecision<string>>().toEqualTypeOf<
      | { kind: 'create'; value: string; label?: string }
      | { kind: 'skip'; reason: string; label?: string }
      | { kind: 'error'; reason: string; label?: string }
    >()

    const importer = defineImporter({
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
    expectTypeOf(importer.preview('name\nAda\n', undefined)).toEqualTypeOf<
      Promise<ImporterPreview>
    >()
    expectTypeOf(SimpleSpreadsheetWriter.toMemory().toBuffer()).toEqualTypeOf<Buffer>()
  })
})
