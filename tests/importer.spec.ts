import { Readable } from 'node:stream'
import { test } from '@japa/runner'
import { InvalidArgumentsException } from '@adonisjs/core/exceptions'
import vine from '@vinejs/vine'
import {
  CsvImporter,
  E_SPREADSHEET_HEADERS,
  E_SPREADSHEET_MALFORMED,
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
    const rowValidator = vine.compile(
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

  test('rejects shifted ragged rows in preview and apply across strings and streams while keeping trailing blanks and quoted commas valid', async ({
    assert,
  }) => {
    const importer = defineImporter({
      columns: {
        name: { required: true },
        role: { required: true },
      },
    })

    const shiftedCsv = ['name,role', 'Ada,owner', 'Doe,Jane,admin'].join('\n')

    // String input: preview rejects with rowNumber 3
    try {
      await importer.preview(shiftedCsv, undefined)
      assert.fail('Expected E_SPREADSHEET_MALFORMED on shifted preview')
    } catch (error) {
      assert.instanceOf(error, E_SPREADSHEET_MALFORMED)
      assert.equal((error as InstanceType<typeof E_SPREADSHEET_MALFORMED>).status, 400)
      assert.equal((error as InstanceType<typeof E_SPREADSHEET_MALFORMED>).rowNumber, 3)
    }

    // String input: apply rejects and never invokes commit even after a valid preceding row
    let commitCalled = false
    try {
      await importer.apply(shiftedCsv, undefined, async () => {
        commitCalled = true
      })
      assert.fail('Expected E_SPREADSHEET_MALFORMED on shifted apply')
    } catch (error) {
      assert.instanceOf(error, E_SPREADSHEET_MALFORMED)
      assert.equal((error as InstanceType<typeof E_SPREADSHEET_MALFORMED>).rowNumber, 3)
      assert.isFalse(commitCalled)
    }

    // Stream input: preview and apply reject with rowNumber 2 and never commit
    const makeShiftedStream = async function* () {
      yield Buffer.from('name,role\nDoe,', 'utf8')
      yield Buffer.from('Jane,admin\n', 'utf8')
    }
    try {
      await importer.preview(makeShiftedStream(), undefined)
      assert.fail('Expected E_SPREADSHEET_MALFORMED on shifted stream preview')
    } catch (error) {
      assert.instanceOf(error, E_SPREADSHEET_MALFORMED)
      assert.equal((error as InstanceType<typeof E_SPREADSHEET_MALFORMED>).rowNumber, 2)
    }

    try {
      await importer.apply(makeShiftedStream(), undefined, async () => {
        commitCalled = true
      })
      assert.fail('Expected E_SPREADSHEET_MALFORMED on shifted stream apply')
    } catch (error) {
      assert.instanceOf(error, E_SPREADSHEET_MALFORMED)
      assert.equal((error as InstanceType<typeof E_SPREADSHEET_MALFORMED>).rowNumber, 2)
      assert.isFalse(commitCalled)
    }

    // Trailing blank cells and properly quoted commas remain accepted
    const validCsv = ['name,role', '"Doe, Jane",admin', 'Ada,owner,,  '].join('\n')
    const preview = await importer.preview(validCsv, undefined)
    assert.deepEqual(preview.counts, { create: 2, skip: 0, error: 0 })

    const committed: Array<{ name: string; role: string }> = []
    const applied = await importer.apply(validCsv, undefined, async (rows) => {
      committed.push(...rows)
    })
    assert.deepEqual(applied, { created: 2, skipped: 0, changed: true })
    assert.deepEqual(committed, [
      Object.assign(Object.create(null), { name: 'Doe, Jane', role: 'admin' }),
      Object.assign(Object.create(null), { name: 'Ada', role: 'owner' }),
    ])

    // Embedded NUL byte is also rejected before commit in CsvImporter
    let nulCommitted = false
    await assert.rejects(
      () =>
        importer.apply('name,role\nAda,owner\0\n', undefined, async () => {
          nulCommitted = true
        }),
      E_SPREADSHEET_MALFORMED
    )
    assert.isFalse(nulCommitted)
  })

  test('rejectExtraCells refuses empty extra cells in preview and apply', async ({ assert }) => {
    const columns = { name: { required: true }, role: {} }
    const csv = 'name,role\nDoe, Jane,\n'
    const sources = [() => csv, () => Readable.from([Buffer.from(csv)])]
    const importer = defineImporter({ columns, rejectExtraCells: true })

    for (const source of sources) {
      const lenient = await defineImporter({ columns }).preview(source(), undefined)
      assert.equal(lenient.counts.create, 1)

      let committed = false
      const commit = async () => {
        committed = true
      }
      for (const run of [
        () => importer.preview(source(), undefined),
        () => importer.apply(source(), undefined, commit),
      ]) {
        const error = await run().then(
          () => null,
          (reason: unknown) => reason
        )
        assert.instanceOf(error, E_SPREADSHEET_MALFORMED)
        assert.equal((error as InstanceType<typeof E_SPREADSHEET_MALFORMED>).rowNumber, 2)
        assert.equal(
          (error as Error).message,
          'Row 2 has more columns than the header row. Put double quotes around any value that contains ",", and remove any extra "," at the end of the row.'
        )
      }
      assert.isFalse(committed)
    }

    await assert.rejects(
      () =>
        defineImporter({ columns, delimiter: ';', rejectExtraCells: true }).preview(
          'name;role\nAda;Editor;\n',
          undefined
        ),
      /contains ";", and remove any extra ";"/
    )
  })

  test('skipQuotedBlankRows skips quoted blank rows and keeps row numbers and limits', async ({
    assert,
  }) => {
    const options = {
      columns: { name: { required: true }, role: {} },
      rejectExtraCells: true,
      skipQuotedBlankRows: true,
      limits: { maxRows: 2 },
    }
    const importer = defineImporter(options)
    // The blank rows are wider than the header, and the first holds a line break.
    const csv = '"","\n",""\n"name","role"\n"Ada","Editor"\n""," ",""\n"Bo","Viewer"\n'

    for (const source of [() => csv, () => Readable.from([Buffer.from(csv)])]) {
      const preview = await importer.preview(source(), undefined)
      assert.deepEqual(
        preview.rows.map(({ rowNumber, label }) => [rowNumber, label]),
        [
          [4, 'Ada'],
          [6, 'Bo'],
        ]
      )
      const names: string[] = []
      await importer.apply(source(), undefined, async (rows) => {
        names.push(...rows.map(({ name }) => name))
      })
      assert.deepEqual(names, ['Ada', 'Bo'])
    }

    const withoutSetting = defineImporter({ columns: options.columns })
    const { totalRows } = await withoutSetting.preview('name,role\n"",""\n', undefined)
    assert.equal(totalRows, 1)
    await assert.rejects(
      () => defineImporter({ ...options, headerOnRow: 1 }).preview(csv, undefined),
      E_SPREADSHEET_HEADERS
    )
  })

  test('emits delimiter-aware semicolon hint in mapHeaders and CsvImporter only when delimiter is comma', async ({
    assert,
  }) => {
    const schema = {
      name: { required: true, aliases: ['Company Name'] },
      email: { required: false },
    }

    // Default comma delimiter with single semicolon-delimited header matching an alias
    assert.throws(() => mapHeaders(schema, ['Company Name;Email']), /semicolons \(;\)/)

    // All-optional schema also receives the semicolon hint
    assert.throws(
      () => mapHeaders({ name: { required: false } }, ['name;extra']),
      /semicolons \(;\)/
    )

    // Unrecognized names separated by semicolons fall back to normal missing-column error
    assert.throws(() => mapHeaders(schema, ['foo;bar']), /Missing required column: name/)

    // Non-comma delimiters never emit the semicolon hint
    assert.throws(
      () => mapHeaders(schema, ['Company Name;Email'], { delimiter: ';' }),
      /Missing required column: name/
    )
    assert.throws(
      () => mapHeaders(schema, ['Company Name;Email'], { delimiter: '\t' }),
      /Missing required column: name/
    )
    assert.throws(
      () => mapHeaders(schema, ['Company Name'], { delimiter: '::' }),
      InvalidArgumentsException
    )

    // End-to-end via CsvImporter: default comma delimiter hints on semicolon CSV
    const commaImporter = defineImporter({ columns: schema })
    await assert.rejects(
      () => commaImporter.preview('Company Name;Email\nAcme;ops@acme.example\n', undefined),
      /semicolons \(;\)/
    )

    // Explicit semicolon delimiter parses semicolon CSV cleanly, and quoted single header gets standard error
    const semiImporter = defineImporter({ columns: schema, delimiter: ';' })
    const semiPreview = await semiImporter.preview(
      'Company Name;Email\nAcme;ops@acme.example\n',
      undefined
    )
    assert.deepEqual(semiPreview.counts, { create: 1, skip: 0, error: 0 })
    await assert.rejects(
      () => semiImporter.preview('"Company Name;Email"\nAcme\n', undefined),
      /Missing required column: name/
    )
  })
})
