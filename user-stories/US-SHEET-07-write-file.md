# US-SHEET-07 — Write a CSV or styled workbook

As an application developer, I want to finish a file in memory or on a writable destination so that downstream users receive a complete export.

**Status:** Current
**Access:** Host owns the output location or stream
**Entry:** `SimpleSpreadsheetWriter.toMemory(options?)`, `toFile(path, options?)` or `toWritable(writable, options?)`
**Documentation:** [Guide](../docs/guide/xlsx.md#send-a-download)
**Source:** [csv_writer.ts](../src/csv_writer.ts)
**Coverage:** [writer.spec.ts](../tests/writer.spec.ts), [xlsx_writer.spec.ts](../tests/xlsx_writer.spec.ts)

## Acceptance criteria

- Choose [writer settings](REFERENCE.md#writer-settings). Call `addHeader(names)` or infer from a keyed record. Await each `addRow` or `addRows`. A rejected first keyed record leaves the built-in writer free to infer new keys. `getNumberOfRows()` counts data rows.
- For `xlsxDriver()`, `sheetName` defaults to `Sheet1`. `nameCurrentSheet` renames it. `addNewSheet(name, options?)` resets inferred columns and header style. Names are sanitized to Excel rules and must remain unique ignoring case. Headerless mode carries over.
- `columnWidths` takes a zero-based array or one-based map of widths from 1 to 255. `freezeHeaderRow` freezes row one. Set `headerStyle` or call `setHeaderStyle` before writing a header. It conflicts with headerless mode. Per-row `style` supports bold, italic, wrapping, left/center/right alignment, hex RGB colors and number formats. Styles are deduplicated and bounded to 1,024 entries.
- Valid dates write UTC ISO text in CSV or Excel serials for 1900 through 9999 in XLSX. Invalid values or styles reject. Await `close()` or use `await using`. For memory output use `toString()` for CSV or `toBuffer()` after workbook finalization. A sink failure can leave partial output.

## User flow

```mermaid
flowchart TD
    A["Choose file type and destination"] --> B["Set columns and optional workbook layout"]
    B --> C["Append rows in order"]
    C -->|Rejected first record| D["Correct the record and retry"]
    D --> C
    C -->|Another worksheet| B
    C -->|Complete| E["Close the writer and collect the output"]
    E -->|Write failed| F["Check the destination before retrying"]
```

## Code flow

```mermaid
flowchart TD
    A["toMemory, toFile or toWritable calls createEncoder for the selected driver"] --> B["addRow enters #emit"]
    B -->|First record with inferred header| C["preflightInferredHeader checks both rows"]
    C -->|Invalid| D["Reject before fixing header keys"]
    C -->|Valid| E["#encodeHeader then #encodeLine"]
    B -->|Positional or existing keys| F["#encodeLine"]
    B -->|First headerless record| N["encoder.writeRow before saving key order"]
    N --> G
    E --> G["Buffer or write to sink"]
    F --> G
    G -->|Another XLSX sheet| K["addNewSheet validates options and calls XlsxEncoder.addSheet"]
    K -->|Duplicate name or invalid options| L["Reject before closing the current sheet"]
    K -->|Valid| M["End sheet, open next and reset headers, row position and header style"]
    M --> B
    G -->|Finished| H["close waits for #finishSink"]
    H -->|Failed| I["Surface write error"]
    H -->|Complete| J["Return completed output to host"]
```

**Code references:** [csv_writer.ts](../src/csv_writer.ts), [csv_driver.ts](../src/csv_driver.ts), [workbook_writer.ts](../src/xlsx/workbook_writer.ts), [styles.ts](../src/xlsx/styles.ts), [types.ts](../src/types.ts)
