# US-SHEET-02 — Stream a spreadsheet download

As an application developer, I want to send rows as the response is consumed so that clients can download an export without buffering it all.

**Status:** Current
**Access:** Host provides authorized rows and an HTTP response or stream consumer
**Entry:** `SimpleSpreadsheetWriter.streamDownload(response, filename, rows, options?)` or `toReadable(rows, options?)`
**Documentation:** [Guide](../docs/guide/getting-started.md#pull-driven-http-downloads)
**Source:** [csv_writer.ts](../src/csv_writer.ts)
**Coverage:** [writer.spec.ts](../tests/writer.spec.ts), [xlsx_writer.spec.ts](../tests/xlsx_writer.spec.ts)

## Acceptance criteria

- Pass a synchronous or asynchronous iterable. CSV is the default. Choose `xlsxDriver()` for Excel. Optional `headers` sets order. `noHeaderRow` suppresses names and conflicts with `headerStyle`. See [settings](REFERENCE.md#writer-settings).
- Downloads set content type, a sanitized attachment filename, no-sniff and no-store headers. The host response receives the readable, which is also returned.
- Built-in drivers validate the first keyed row before sending its inferred header. A rejected first record emits no bytes. Explicit headers may already have been sent. Later failures can leave a partial download. A disconnect stops generation.

## User flow

```mermaid
flowchart TD
    A["Request the export"] --> B["Choose format and columns"]
    B --> C{"First record accepted?"}
    C -->|No| D["Correct the source and request again"]
    C -->|Yes| E["Download as rows become available"]
    E -->|Cancelled| F["Stop producing rows"]
    E -->|Later failure| D
```

## Code flow

```mermaid
flowchart TD
    A["streamDownload calls toReadable"] --> B["createEncoder and Readable.from"]
    B --> C["Set headers and call response.stream"]
    C --> D["generateChunks pulls rows"]
    D -->|Destroyed| E["End iteration"]
    D -->|Infer header| F["projectRecord then preflightInferredHeader"]
    F -->|Rejected| G["Stream error before inferred header"]
    F -->|Valid| H["Encode header then data"]
    D -->|Explicit or positional| I["Encode without inference"]
    H --> J["Yield nonempty chunks then finish"]
    I --> J
```

**Code references:** [csv_writer.ts](../src/csv_writer.ts), [encoder_preflight.ts](../src/encoder_preflight.ts), [csv_driver.ts](../src/csv_driver.ts), [workbook_writer.ts](../src/xlsx/workbook_writer.ts)
