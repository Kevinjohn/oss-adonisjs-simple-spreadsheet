# US-SHEET-06 — Generate an import template

As an application developer, I want to provide a starter file that matches the importer so that users can fill in the correct columns.

**Status:** Current
**Access:** Importer accepts the requested built-in format
**Entry:** `importer.buildTemplate(options?)` or `await importer.buildXlsxTemplate(options?)`
**Documentation:** [Guide](../docs/guide/importer.md#preamble-rows-encoding-and-starter-templates)
**Source:** [importer.ts](../src/importer.ts)
**Coverage:** [import_formats.spec.ts](../tests/import_formats.spec.ts)

## Acceptance criteria

- Headers use schema keys and an example row appears if any example is nonempty. Both escape formula triggers. `filename` defaults to `import-template.csv` or `import-template.xlsx`. The result contains `filename` and `content`. CSV returns text for the host to encode. XLSX returns a buffer.
- Importer templates use `headerOnRow` (first row by default). CSV follows the delimiter. A numeric worksheet choice inserts preceding blank sheets and reserves the selected `sheetName` even when it collides with a placeholder.
- A configured sheet name that Excel would change fails without an explicit override. Keep an override aligned with the reader. A disallowed format, custom importer driver, excessive preamble or sheet count can prevent generation.
- Standalone `buildCsvTemplate(schema, options?)` and `buildXlsxTemplate(schema, options?)` use the schema without importer positioning. CSV accepts `delimiter` and XLSX accepts `sheetName`.

## User flow

```mermaid
flowchart TD
    A["Choose an accepted template format"] --> B{"Layout supported?"}
    B -->|No| C["Adjust the header position, sheet or format"]
    C --> A
    B -->|Yes| D["Download the file with headers and optional example"]
    D --> E["Fill it in and preview the result"]
```

## Code flow

```mermaid
flowchart TD
    A["CsvImporter checks format and driver"] -->|CSV| B["buildCsvTemplate formats keys and examples"]
    B --> C["Check preamble and prepend blank lines"]
    A -->|XLSX| D["Check configured name with sanitizeSheetName"]
    D --> E["buildXlsxTemplateFile validates limits"]
    E --> F["nameForSheet reserves target and addNewSheet creates sheets"]
    F --> G["addRow writes preamble, keys and optional examples"]
    G --> H["close then toBuffer"]
    A -->|Unsupported| I["InvalidArgumentsException"]
```

**Code references:** [importer.ts](../src/importer.ts), [csv_driver.ts](../src/csv_driver.ts), [workbook_writer.ts](../src/xlsx/workbook_writer.ts)
