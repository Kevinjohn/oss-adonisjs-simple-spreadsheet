# US-SHEET-01 — Read bounded CSV rows

As an application developer, I want to map incoming records to headers so that I can process large inputs in batches.

**Status:** Current
**Access:** Readable input within host limits
**Entry:** `SimpleSpreadsheetReader.from(source, options)` or a source-specific factory
**Documentation:** [Guide](../docs/guide/getting-started.md#streaming-reads)
**Source:** [reader.ts](../src/reader.ts)
**Coverage:** [reader.spec.ts](../tests/reader.spec.ts)

## Acceptance criteria

- Select [source and limits](REFERENCE.md#sources-and-bounds). By default the first nonblank record supplies names. `headerOnRow(n)` selects a one-based physical header. A missing or blank selected row fails. Do not combine with `noHeaderRow()`.
- `useHeaders(names)` replaces names but still skips a file header unless headerless. `skipHeaderRow()` discards it. Headerless rows without custom names have zero-based string keys. `normalizeHeaders()` or `formatHeadersUsing(formatter)` changes names. Duplicate custom names fail.
- Inspect effective names with `getHeaders()` or file names with `getOriginalHeaders()`. Avoid a second pass on streams. Use `preserveEmptyRows()` to include blanks.
- `skip(count)` and `take(count)` select data rows. `rows()` yields `rowNumber` and `data`. [Formula handling](REFERENCE.md#formula-policy) precedes optional `trimValues()` and `mapValues((value, header) => ...)`. `chunks(size)` groups rows and `toArray()` collects them. Malformed input, extra nonempty cells or exceeded limits stop iteration.

## User flow

```mermaid
flowchart TD
    A["Choose the file and column rules"] --> B["Read headers or use positional columns"]
    B -->|Missing required header row| C["Correct the layout and reopen the source"]
    B -->|Ready| D["Read records or batches"]
    D -->|Invalid data or limit reached| C
    D -->|Complete| E["Use the mapped rows"]
```

## Code flow

```mermaid
flowchart TD
    A["SimpleSpreadsheetReader.rows prepares #read and resolves custom headers"] --> B["csvDriver.read streams parseCsvChunks"]
    B -->|Malformed or over limit| C["Stop iteration with error"]
    B -->|Header expected| D["Read or skip the selected header"]
    B -->|noHeaderRow| E
    D -->|Invalid| C
    D --> E["Apply skip and take, then check row width"]
    E -->|Extra populated columns| C
    E --> F["Use names or positional keys, then readCell, optional trim and mapper"]
    F -->|Rejected| C
    F -->|Accepted| G["Yield rowNumber and data"]
```

**Code references:** [reader.ts](../src/reader.ts), [source.ts](../src/source.ts), [csv_driver.ts](../src/csv_driver.ts), [csv_parser.ts](../src/csv_parser.ts), [formula_protection.ts](../src/formula_protection.ts)
