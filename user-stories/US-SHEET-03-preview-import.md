# US-SHEET-03 — Preview an import

As an application developer, I want to explain which rows are usable so that the uploader can correct errors before saving.

**Status:** Current
**Access:** A host-defined schema and permitted source
**Entry:** `defineImporter(definition).preview(source, context)`
**Documentation:** [Guide](../docs/guide/importer.md)
**Source:** [importer.ts](../src/importer.ts)
**Coverage:** [importer.spec.ts](../tests/importer.spec.ts), [import_formats.spec.ts](../tests/import_formats.spec.ts)

## Acceptance criteria

- Define `columns` with optional `aliases`, `required`, `example` and `formulaHandling`. Required means a header must be present. `mapHeaders` normalizes aliases, ignores unknown names and rejects duplicate mappings, missing required names or no matches.
- `formats` defaults to CSV and XLSX. Byte input is detected by content. Strings are CSV. A custom `driver` excludes `formats`. Optional `sheet` is a name or one-based position for workbook input. Apply [source limits](REFERENCE.md#sources-and-bounds) and optional `headerOnRow`.
- For built-in CSV, `rejectExtraCells` refuses rows wider than the header even when the extra cells are empty, and `skipQuotedBlankRows` skips blank rows whose cells are quoted. Both default to off.
- `labelFor(raw)` can replace the default first-column label. Missing optional columns supply empty strings. Formula rejection and recognized validation errors mark the row as an error. Use either `rowValidator.validate(raw)` or `validateRow(raw, rowNumber)`. Without either, raw values continue. Unexpected exceptions abort.
- Optional `classify(validated, context, rowNumber)` returns create, skip or error with the corresponding value or reason. Default is create. A thrown classification error aborts the preview. The preview returns totals, counts, ignored headers and row numbers, labels, outcomes and reasons. It does not call the persistence callback.

## User flow

```mermaid
flowchart TD
    A["Upload a file for preview"] --> B{"Format and headers accepted?"}
    B -->|No| C["Correct the file and try again"]
    B -->|Yes| D["Review create, skip and error counts"]
    B -->|Processing failure| F["Report the failure before retrying"]
    D -->|Errors| C
    D -->|Ready| E["Choose whether to apply the import"]
```

## Code flow

```mermaid
flowchart TD
    A["defineImporter checks definition"] --> B["CsvImporter.preview calls #evaluate"]
    B --> C["Use explicit driver or withDetectedFormat"]
    C --> D["#evaluateRecords calls mapHeaders"]
    D -->|Invalid input| E["Reject preview"]
    D --> F["Read cells and choose row label"]
    F -->|Formula rejection| G["Record row error"]
    F -->|Allowed| H["Run optional validator"]
    H -->|Known error| G
    H -->|Unexpected failure| E
    H -->|Valid| I["classify or default to create"]
    I -->|Throws| E
    I -->|Decision| J["Accumulate decisions and return preview"]
    G --> J
```

**Code references:** [importer.ts](../src/importer.ts), [import_formats.ts](../src/import_formats.ts), [reader.ts](../src/reader.ts), [types.ts](../src/types.ts)
