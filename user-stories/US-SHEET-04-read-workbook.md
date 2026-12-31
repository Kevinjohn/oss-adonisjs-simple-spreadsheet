# US-SHEET-04 — Select and read a worksheet

As an application developer, I want to choose a worksheet so that the intended table is read from a workbook.

**Status:** Current
**Access:** Readable XLSX bytes and the workbook driver
**Entry:** Pass `driver: xlsxDriver()` from the `/xlsx` entry to `SimpleSpreadsheetReader`
**Documentation:** [Guide](../docs/guide/xlsx.md#read-rows)
**Source:** [reader.ts](../src/reader.ts)
**Coverage:** [xlsx_reader.spec.ts](../tests/xlsx_reader.spec.ts)

## Acceptance criteria

- Use `getSheetNames()` for workbook order and `hasSheet(name)` for an exact name. Reopen single-pass sources before reading again. `fromSheet(position)` is one-based and defaults to the first sheet. `fromSheetName(name)` selects by exact name.
- Missing sheets, unsupported workbooks and [limit violations](REFERENCE.md#sources-and-bounds) reject. Empty and sparse rows are skipped unless preserved.
- Apply the [reader column rules](US-SHEET-01-read-rows.md). Dates become ISO strings. Elapsed times and impossible dates remain numeric text. [Formula policy](REFERENCE.md#formula-policy) decides whether to use cached results, escape or reject.

For other workbook actions, see [write a workbook](US-SHEET-07-write-file.md), [generate a template](US-SHEET-06-generate-template.md), [preview an import](US-SHEET-03-preview-import.md) and [apply an import](US-SHEET-05-apply-import.md).

## User flow

```mermaid
flowchart TD
    A["Inspect worksheet names"] --> B["Choose by name or position"]
    B -->|Missing| A
    B -->|Found| C["Read the selected table"]
    C -->|Invalid or oversized| D["Supply a supported smaller workbook"]
    C -->|Accepted| E["Use the mapped records"]
```

## Code flow

```mermaid
flowchart TD
    A["getSheetNames calls readSheetNames"] --> B["openWorkbook reads directory and metadata"]
    B --> C["Return ordered names"]
    D["rows calls XlsxDriver.read"] --> E["readWorksheet opens workbook and checks preamble"]
    E --> F["selectSheet"]
    F -->|Missing| G["E_SPREADSHEET_MALFORMED"]
    F -->|Found| H["readSharedStrings then readDateStyles"]
    H --> I["parseXml feeds SheetRecords and yields rows"]
```

**Code references:** [reader.ts](../src/reader.ts), [xlsx.ts](../src/xlsx.ts), [workbook_reader.ts](../src/xlsx/workbook_reader.ts), [zip_reader.ts](../src/xlsx/zip_reader.ts)
