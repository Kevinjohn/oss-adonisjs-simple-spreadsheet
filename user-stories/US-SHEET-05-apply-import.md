# US-SHEET-05 — Apply a validated import

As an application developer, I want to save accepted rows together so that invalid data cannot trigger a partial batch.

**Status:** Current
**Access:** Host authorizes the operation and owns the persistence transaction
**Entry:** `importer.apply(source, context, commit)`
**Documentation:** [Guide](../docs/guide/importer.md)
**Source:** [importer.ts](../src/importer.ts)
**Coverage:** [importer.spec.ts](../tests/importer.spec.ts), [import_formats.spec.ts](../tests/import_formats.spec.ts)

## Acceptance criteria

- Reopen the source and pass the current context. Apply repeats the [preview evaluation](US-SHEET-03-preview-import.md#code-flow). It does not reuse an earlier preview as authorization.
- Any error row raises `E_SPREADSHEET_VALIDATION` with preview details before writing. No creates returns `created: 0`, the skipped count and `changed: false` without calling `commit`.
- Otherwise `commit(rows)` receives only create values once. A successful result includes created and skipped counts and `changed: true`. A callback failure propagates. Wrap writes in a host transaction for atomicity and check storage before retrying uncertain writes.

## User flow

```mermaid
flowchart TD
    A["Confirm the selected file"] --> B["Validate again"]
    B -->|Errors| C["Review the preview and correct rows"]
    B -->|Nothing to create| D["See unchanged result"]
    B -->|Ready| E["Save the accepted batch"]
    E -->|Success| F["Review created and skipped counts"]
    E -->|Failure| G["Check the transaction before retrying"]
```

## Code flow

```mermaid
flowchart TD
    A["CsvImporter.apply calls #evaluate"] --> B{"preview.counts.error positive?"}
    B -->|Yes| C["Throw E_SPREADSHEET_VALIDATION with preview"]
    B -->|No| D{"toCreate empty?"}
    D -->|Yes| E["Return changed false"]
    D -->|No| F["Await host commit with create values"]
    F -->|Rejected| G["Propagate host error"]
    F -->|Resolved| H["Return counts and changed true"]
```

**Code references:** [importer.ts](../src/importer.ts), [types.ts](../src/types.ts), [import_formats.ts](../src/import_formats.ts)
