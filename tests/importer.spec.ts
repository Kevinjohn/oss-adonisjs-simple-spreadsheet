import { test } from '@japa/runner'
import { InvalidArgumentsException } from '@adonisjs/core/exceptions'
import vine from '@vinejs/vine'
import {
  CsvImporter,
  E_SPREADSHEET_HEADERS,
  E_SPREADSHEET_ROW_VALIDATION,
  E_SPREADSHEET_VALIDATION,
  buildCsvTemplate,
  defineImporter,
  mapHeaders,
} from '../index.ts'

test.group('CsvImporter & defineImporter', () => {
  test('previews and applies rows with VineJS validation, aliases, per-column formulaHandling and classify', async ({
    assert,
  }) => {
    const rowValidator = vine.create(
      vine.object({
        name: vine.string().trim().minLength(1),
        phone: vine.string().trim().optional(),
        email: vine.string().trim().email(),
      })
    )

    const importer = defineImporter({
      columns: {
        name: { required: true, aliases: ['Company Name'], example: 'Acme Ltd' },
        phone: { formulaHandling: 'allow', example: '+44 20 7946 0000' },
        email: { required: true, aliases: ['Contact Email'], example: 'ops@acme.example' },
      },
      rowValidator,
      classify(validated, existingEmails: Set<string>) {
        if (existingEmails.has(validated.email.toLowerCase())) {
          return { kind: 'skip', reason: 'Already exists.' }
        }
        if (validated.name === 'Blocked') {
          return { kind: 'error', reason: 'Blocked domain.' }
        }
        return { kind: 'create', value: validated }
      },
    })

    assert.instanceOf(importer, CsvImporter)

    const csv = [
      'Company Name,Phone,Contact Email,Extra Notes',
      'Acme,+44 20 7946 0000,ops@acme.example,ignored',
      'Existing,+44 20 7946 0001,dup@acme.example,ignored',
      '=EVIL,+44 20 7946 0002,bad@acme.example,ignored',
      'Bad Email,,not-an-email,ignored',
      'Blocked,,blocked@acme.example,ignored',
    ].join('\n')

    const existing = new Set(['dup@acme.example'])
    const preview = await importer.preview(csv, existing)
    assert.equal(preview.totalRows, 5)
    assert.deepEqual(preview.counts, { create: 1, skip: 1, error: 3 })
    assert.deepEqual(preview.ignoredHeaders, ['Extra Notes'])
    assert.equal(preview.rows[0].outcome, 'create')
    assert.equal(preview.rows[1].outcome, 'skip')
    assert.equal(preview.rows[2].outcome, 'error')
    assert.include(preview.rows[2].reason ?? '', 'formula')
    assert.equal(preview.rows[3].outcome, 'error')
    assert.equal(preview.rows[4].outcome, 'error')
    assert.equal(preview.rows[4].reason, 'Blocked domain.')

    // apply() refuses with E_SPREADSHEET_VALIDATION carrying preview when errors exist.
    let commitCalled = false
    try {
      await importer.apply(csv, existing, async () => {
        commitCalled = true
      })
      assert.fail('Expected E_SPREADSHEET_VALIDATION')
    } catch (error) {
      assert.instanceOf(error, E_SPREADSHEET_VALIDATION)
      const typed = error as InstanceType<typeof E_SPREADSHEET_VALIDATION>
      assert.equal(typed.errorCount, 3)
      assert.deepEqual(typed.preview?.counts, { create: 1, skip: 1, error: 3 })
      assert.isFalse(commitCalled)
    }

    // apply() with only skips does not invoke commit and returns changed: false.
    const skipOnly = await importer.apply(
      'Company Name,Contact Email\nExisting,dup@acme.example\n',
      existing,
      async () => {
        commitCalled = true
      }
    )
    assert.deepEqual(skipOnly, { created: 0, skipped: 1, changed: false })
    assert.isFalse(commitCalled)

    // Clean apply invokes commit with created rows.
    const committed: unknown[] = []
    const applied = await importer.apply(
      'Company Name,Phone,Contact Email\nFresh,+44 1234,fresh@acme.example\n',
      existing,
      async (rows) => {
        committed.push(...rows)
      }
    )
    assert.deepEqual(applied, { created: 1, skipped: 0, changed: true })
    assert.equal(committed.length, 1)

    const template = importer.buildTemplate({ filename: 'agencies.csv' })
    assert.equal(template.filename, 'agencies.csv')
    assert.include(template.content, "Acme Ltd,'+44 20 7946 0000,ops@acme.example")
  })

  test('rethrows unexpected programming or infrastructure errors from validators instead of swallowing them', async ({
    assert,
  }) => {
    const brokenValidator = defineImporter({
      columns: { name: { required: true } },
      validateRow(row) {
        if (row.name === 'bad-user') {
          throw new E_SPREADSHEET_ROW_VALIDATION('Invalid name supplied.')
        }
        throw new TypeError('Database client is undefined')
      },
    })

    // Known row validation exception is recorded on the row.
    const okPreview = await brokenValidator.preview('name\nbad-user\n', undefined)
    assert.equal(okPreview.counts.error, 1)
    assert.equal(okPreview.rows[0].reason, 'Invalid name supplied.')

    // Unexpected TypeError aborts immediately.
    await assert.rejects(
      () => brokenValidator.preview('name\nboom\n', undefined),
      'Database client is undefined'
    )
  })

  test('mapHeaders handles prototype keys safely, rejects duplicate/missing/zero-match headers', async ({
    assert,
  }) => {
    const protoKey = '__proto__'
    const mapped = mapHeaders(
      {
        [protoKey]: { required: true },
        constructor: { required: false },
        toString: { required: false },
      },
      [protoKey, 'constructor', 'toString', '']
    )
    assert.equal(Object.getPrototypeOf(mapped.columns), null)
    assert.equal(mapped.columns[protoKey], 0)
    assert.equal(mapped.columns['constructor'], 1)
    assert.equal(mapped.columns['toString'], 2)

    assert.throws(
      () => mapHeaders({ name: { required: true } }, ['name', 'Name']),
      E_SPREADSHEET_HEADERS
    )
    assert.throws(
      () => mapHeaders({ name: { required: true }, email: { required: true } }, ['name']),
      E_SPREADSHEET_HEADERS
    )
    // All-optional schema with zero recognized headers throws E_SPREADSHEET_HEADERS.
    assert.throws(
      () => mapHeaders({ name: { required: false } }, ['unrelated_a', 'unrelated_b']),
      E_SPREADSHEET_HEADERS
    )

    // Empty CSV throws E_SPREADSHEET_HEADERS.
    const simple = defineImporter({
      columns: { name: { required: false } },
    })
    await assert.rejects(() => simple.preview('', undefined), E_SPREADSHEET_HEADERS)
    const defaultResult = await simple.preview('name\n\n', undefined)
    assert.equal(defaultResult.rows.length, 0)
    const withBlankLabel = await simple.preview('name\n""\n', undefined)
    assert.equal(withBlankLabel.rows[0].label, '(blank)')
  })

  test('eagerly rejects invalid importer definitions and buildCsvTemplate configs with InvalidArgumentsException', ({
    assert,
  }) => {
    assert.throws(() => defineImporter({ columns: {} }), InvalidArgumentsException)
    assert.throws(
      () =>
        defineImporter({
          columns: {
            first: { aliases: ['Shared'] },
            second: { aliases: ['shared'] },
          },
        }),
      InvalidArgumentsException
    )
    assert.throws(
      () =>
        defineImporter({
          columns: { name: { aliases: ['   '] } },
        }),
      InvalidArgumentsException
    )
    assert.throws(
      () =>
        defineImporter({
          columns: { name: { required: true } },
          rowValidator: {
            async validate(d: unknown) {
              return d
            },
          },
          validateRow: (row: Record<'name', string>) => row,
        } as never),
      InvalidArgumentsException
    )
    assert.throws(
      () =>
        defineImporter({
          columns: { name: { required: true } },
          delimiter: '::',
        }),
      InvalidArgumentsException
    )
    assert.throws(
      () => buildCsvTemplate({ name: { required: true } }, { delimiter: '"' }),
      InvalidArgumentsException
    )
    const noExampleTemplate = buildCsvTemplate({ name: { required: true } })
    assert.equal(noExampleTemplate.content, 'name\n')
  })
})
